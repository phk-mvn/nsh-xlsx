use crate::error::XlsxError;

/// Maximum zero-based row index supported by XLSX (1,048,576 rows).
pub const MAX_ROW: u32 = 1_048_575;
/// Maximum zero-based column index supported by XLSX (16,384 columns, XFD).
pub const MAX_COL: u32 = 16_383;

/// Zero-based cell coordinates (`row`, `col`).
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub struct CellAddress {
    /// Zero-based row index.
    pub row: u32,
    /// Zero-based column index.
    pub col: u32,
}

impl CellAddress {
    /// Creates a new cell address after bounds validation.
    pub fn new(row: u32, col: u32) -> Result<Self, XlsxError> {
        if row > MAX_ROW {
            return Err(XlsxError::InvalidArgument(format!(
                "row index {row} exceeds Excel maximum ({MAX_ROW})"
            )));
        }
        if col > MAX_COL {
            return Err(XlsxError::InvalidArgument(format!(
                "column index {col} exceeds Excel maximum ({MAX_COL})"
            )));
        }
        Ok(Self { row, col })
    }

    /// Parses an A1-style reference (e.g. `"B4"`, `"$AA$10"`).
    pub fn parse(reference: &str) -> Result<Self, XlsxError> {
        let trimmed = reference.trim();
        if trimmed.is_empty() {
            return Err(XlsxError::InvalidArgument(
                "cell reference cannot be empty".into(),
            ));
        }

        let stripped = trimmed.replace('$', "");
        let split_idx = stripped
            .find(|c: char| c.is_ascii_digit())
            .ok_or_else(|| {
                XlsxError::InvalidArgument(format!("invalid cell reference: '{reference}'"))
            })?;

        let (col_part, row_part) = stripped.split_at(split_idx);
        if col_part.is_empty() || row_part.is_empty() {
            return Err(XlsxError::InvalidArgument(format!(
                "invalid cell reference: '{reference}'"
            )));
        }

        let col = name_to_col(col_part)?;
        let row_one_based: u32 = row_part.parse().map_err(|_| {
            XlsxError::InvalidArgument(format!("invalid row number in '{reference}'"))
        })?;
        if row_one_based == 0 {
            return Err(XlsxError::InvalidArgument(format!(
                "row number must be >= 1 in '{reference}'"
            )));
        }

        Self::new(row_one_based - 1, col)
    }

    /// Formats the address as an A1 reference string (e.g. `"B4"`).
    pub fn to_a1(self) -> String {
        format!("{}{}", col_to_name(self.col), self.row + 1)
    }
}

/// Inclusive rectangular cell range (`start..=end`).
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub struct RangeRef {
    /// Top-left cell of the range.
    pub start: CellAddress,
    /// Bottom-right cell of the range.
    pub end: CellAddress,
}

impl RangeRef {
    /// Creates a normalized range where `start <= end` on both axes.
    pub fn from_coords(a: CellAddress, b: CellAddress) -> Self {
        let start = CellAddress {
            row: a.row.min(b.row),
            col: a.col.min(b.col),
        };
        let end = CellAddress {
            row: a.row.max(b.row),
            col: a.col.max(b.col),
        };
        Self { start, end }
    }

    /// Parses an A1 range (e.g. `"A1:D20"`) or single cell reference (`"B2"`).
    pub fn parse(reference: &str) -> Result<Self, XlsxError> {
        let trimmed = reference.trim();
        if let Some((left, right)) = trimmed.split_once(':') {
            let a = CellAddress::parse(left)?;
            let b = CellAddress::parse(right)?;
            Ok(Self::from_coords(a, b))
        } else {
            let cell = CellAddress::parse(trimmed)?;
            Ok(Self {
                start: cell,
                end: cell,
            })
        }
    }

    /// Formats the range as `"A1:D20"`.
    pub fn to_a1(self) -> String {
        format!("{}:{}", self.start.to_a1(), self.end.to_a1())
    }

    /// Returns the number of rows covered by the range.
    pub fn row_count(self) -> u32 {
        self.end.row - self.start.row + 1
    }

    /// Returns the number of columns covered by the range.
    pub fn col_count(self) -> u32 {
        self.end.col - self.start.col + 1
    }

    /// Returns `true` if `(row, col)` falls inside the range.
    pub fn contains(self, row: u32, col: u32) -> bool {
        row >= self.start.row
            && row <= self.end.row
            && col >= self.start.col
            && col <= self.end.col
    }
}

/// Converts a zero-based column index to Excel column letters (`0 -> "A"`, `26 -> "AA"`).
pub fn col_to_name(mut col: u32) -> String {
    let mut chars = Vec::with_capacity(3);
    loop {
        let rem = (col % 26) as u8;
        chars.push((b'A' + rem) as char);
        if col < 26 {
            break;
        }
        col = col / 26 - 1;
    }
    chars.into_iter().rev().collect()
}

/// Converts Excel column letters to a zero-based column index (`"A" -> 0`, `"AA" -> 26`).
pub fn name_to_col(name: &str) -> Result<u32, XlsxError> {
    let s = name.trim();
    if s.is_empty() || !s.bytes().all(|b| b.is_ascii_alphabetic()) {
        return Err(XlsxError::InvalidArgument(format!(
            "invalid column name: '{name}'"
        )));
    }

    let mut col: u32 = 0;
    for byte in s.bytes() {
        let val = u32::from(byte.to_ascii_uppercase() - b'A') + 1;
        col = col
            .checked_mul(26)
            .and_then(|v| v.checked_add(val))
            .ok_or_else(|| {
                XlsxError::InvalidArgument(format!("column name overflow: '{name}'"))
            })?;
    }

    let zero_based = col - 1;
    if zero_based > MAX_COL {
        return Err(XlsxError::InvalidArgument(format!(
            "column '{name}' exceeds Excel maximum (XFD)"
        )));
    }
    Ok(zero_based)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn column_conversions() {
        assert_eq!(col_to_name(0), "A");
        assert_eq!(col_to_name(25), "Z");
        assert_eq!(col_to_name(26), "AA");
        assert_eq!(col_to_name(701), "ZZ");
        assert_eq!(col_to_name(702), "AAA");
        assert_eq!(col_to_name(MAX_COL), "XFD");

        assert_eq!(name_to_col("a").unwrap(), 0);
        assert_eq!(name_to_col("AA").unwrap(), 26);
        assert_eq!(name_to_col("XFD").unwrap(), MAX_COL);
        assert!(name_to_col("XFE").is_err());
        assert!(name_to_col("").is_err());
    }

    #[test]
    fn parse_and_format_cells() {
        let addr = CellAddress::parse(" $b$4 ").unwrap();
        assert_eq!(addr.row, 3);
        assert_eq!(addr.col, 1);
        assert_eq!(addr.to_a1(), "B4");

        assert!(CellAddress::parse("A0").is_err());
        assert!(CellAddress::parse("12").is_err());
        assert!(CellAddress::parse("AA").is_err());
    }

    #[test]
    fn parse_and_normalize_ranges() {
        let range = RangeRef::parse("C10:A2").unwrap();
        assert_eq!(range.to_a1(), "A2:C10");
        assert_eq!(range.row_count(), 9);
        assert_eq!(range.col_count(), 3);
        assert!(range.contains(5, 1));
        assert!(!range.contains(0, 0));
    }
}