use std::fmt;

#[cfg(feature = "nsh")]
use nsh_core::prelude::*;
use serde::{Deserialize, Serialize};

/// Logical type of a spreadsheet cell value.
#[cfg_attr(feature = "nsh", derive(PropEnum))]
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum CellType {
    /// Blank or unpopulated cell.
    Empty,
    /// UTF-8 text string.
    String,
    /// IEEE-754 numeric value.
    Number,
    /// Boolean value (`true` / `false`).
    Bool,
    /// ISO-8601 date/time string.
    DateTime,
    /// Excel formula error token (e.g. `#DIV/0!`).
    Error,
}

/// Worksheet visibility state inside a workbook.
#[cfg_attr(feature = "nsh", derive(PropEnum))]
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash, Default, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum SheetVisibility {
    /// Normal visible worksheet.
    #[default]
    Visible,
    /// Hidden via UI (user can unhide).
    Hidden,
    /// Very hidden (only modifiable via code/VBA).
    VeryHidden,
}

/// Merged cell region descriptor.
#[cfg_attr(feature = "nsh", derive(JsObject))]
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
pub struct MergedRange {
    /// Zero-based start row index.
    pub start_row: u32,
    /// Zero-based start column index.
    pub start_col: u32,
    /// Zero-based inclusive end row index.
    pub end_row: u32,
    /// Zero-based inclusive end column index.
    pub end_col: u32,
    /// A1 range notation (e.g. `"A1:C3"`).
    pub a1: String,
}

/// Structural metadata for a single worksheet.
#[cfg_attr(feature = "nsh", derive(JsObject))]
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
pub struct SheetMeta {
    /// Worksheet tab name.
    pub name: String,
    /// Zero-based tab index.
    pub index: u32,
    /// Worksheet visibility state.
    pub visibility: SheetVisibility,
    /// Used row count.
    pub row_count: u32,
    /// Used column count.
    pub col_count: u32,
}

/// Structural metadata for a workbook.
#[cfg_attr(feature = "nsh", derive(JsObject))]
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
pub struct WorkbookMeta {
    /// Detected spreadsheet format (`"xlsx"`, `"xlsm"`, `"xls"`, `"xlsb"`, `"ods"`).
    pub format: String,
    /// Total number of worksheets.
    pub sheet_count: u32,
    /// Metadata for each worksheet in tab order.
    pub sheets: Vec<SheetMeta>,
}

/// Engine-agnostic cell value representation.
#[derive(Debug, Clone, PartialEq, Default, Serialize, Deserialize)]
#[serde(untagged)]
pub enum CellValue {
    /// Empty cell.
    #[default]
    Empty,
    /// Text string.
    String(String),
    /// Numeric value.
    Number(f64),
    /// Boolean value.
    Bool(bool),
    /// ISO-8601 date/time string.
    DateTime(String),
    /// Excel error string (e.g. `"#N/A"`).
    Error(String),
}

impl CellValue {
    /// Returns the logical [`CellType`] of this value.
    pub fn cell_type(&self) -> CellType {
        match self {
            Self::Empty => CellType::Empty,
            Self::String(_) => CellType::String,
            Self::Number(_) => CellType::Number,
            Self::Bool(_) => CellType::Bool,
            Self::DateTime(_) => CellType::DateTime,
            Self::Error(_) => CellType::Error,
        }
    }

    /// Returns `true` if the cell is empty.
    pub fn is_empty(&self) -> bool {
        matches!(self, Self::Empty)
    }

    /// Returns string content if this cell holds text, a date/time, or an error token.
    pub fn as_str(&self) -> Option<&str> {
        match self {
            Self::String(s) | Self::DateTime(s) | Self::Error(s) => Some(s.as_str()),
            _ => None,
        }
    }

    /// Returns numeric value if this cell holds a number.
    pub fn as_f64(&self) -> Option<f64> {
        match self {
            Self::Number(n) => Some(*n),
            _ => None,
        }
    }

    /// Returns boolean value if this cell holds a bool.
    pub fn as_bool(&self) -> Option<bool> {
        match self {
            Self::Bool(b) => Some(*b),
            _ => None,
        }
    }

    /// Converts the cell value into a plain `serde_json::Value`.
    pub fn to_json(&self) -> serde_json::Value {
        match self {
            Self::Empty => serde_json::Value::Null,
            Self::String(s) | Self::DateTime(s) | Self::Error(s) => {
                serde_json::Value::String(s.clone())
            }
            Self::Number(n) => serde_json::Number::from_f64(*n)
                .map(serde_json::Value::Number)
                .unwrap_or(serde_json::Value::Null),
            Self::Bool(b) => serde_json::Value::Bool(*b),
        }
    }

    /// Converts a `serde_json::Value` into a [`CellValue`].
    pub fn from_json(value: serde_json::Value) -> Self {
        match value {
            serde_json::Value::Null => Self::Empty,
            serde_json::Value::Bool(b) => Self::Bool(b),
            serde_json::Value::Number(n) => n.as_f64().map(Self::Number).unwrap_or(Self::Empty),
            serde_json::Value::String(s) => Self::String(s),
            other => Self::String(other.to_string()),
        }
    }
}

impl fmt::Display for CellValue {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        match self {
            Self::Empty => Ok(()),
            Self::String(s) | Self::DateTime(s) | Self::Error(s) => f.write_str(s),
            Self::Number(n) => {
                if n.fract() == 0.0 && n.abs() < 1e15 {
                    write!(f, "{}", *n as i64)
                } else {
                    write!(f, "{n}")
                }
            }
            Self::Bool(b) => write!(f, "{b}"),
        }
    }
}

impl From<&str> for CellValue {
    fn from(value: &str) -> Self {
        Self::String(value.to_string())
    }
}

impl From<String> for CellValue {
    fn from(value: String) -> Self {
        Self::String(value)
    }
}

impl From<f64> for CellValue {
    fn from(value: f64) -> Self {
        if value.is_nan() {
            Self::Empty
        } else {
            Self::Number(value)
        }
    }
}

impl From<i64> for CellValue {
    fn from(value: i64) -> Self {
        Self::Number(value as f64)
    }
}

impl From<i32> for CellValue {
    fn from(value: i32) -> Self {
        Self::Number(f64::from(value))
    }
}

impl From<bool> for CellValue {
    fn from(value: bool) -> Self {
        Self::Bool(value)
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn cell_value_conversions_and_display() {
        assert!(CellValue::Empty.is_empty());
        assert_eq!(CellValue::from("hello").cell_type(), CellType::String);
        assert_eq!(CellValue::from(42).to_string(), "42");
        assert_eq!(CellValue::from(3.5).as_f64(), Some(3.5));
        assert_eq!(CellValue::from(true).as_bool(), Some(true));
        assert_eq!(CellValue::from(f64::NAN), CellValue::Empty);
    }

    #[test]
    fn json_roundtrip() {
        assert_eq!(CellValue::Empty.to_json(), serde_json::Value::Null);
        assert_eq!(
            CellValue::from_json(serde_json::json!(12.5)),
            CellValue::Number(12.5)
        );
        assert_eq!(
            CellValue::from_json(serde_json::json!("ok")),
            CellValue::String("ok".into())
        );
    }
}