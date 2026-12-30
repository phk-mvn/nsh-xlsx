#[cfg(feature = "nsh")]
pub mod nsh;
pub mod template;

use std::io::Cursor;
use std::path::Path;

use umya_spreadsheet::structs::{
    Color as UmyaColor, HorizontalAlignmentValues, PatternValues, VerticalAlignmentValues,
};
use umya_spreadsheet::{Workbook, reader, writer};

use crate::address::{CellAddress, col_to_name};
use crate::error::XlsxError;
use crate::types::CellValue;
use crate::style::{CellStyle, HorizontalAlign, VerticalAlign};

/// Existing-workbook editor backed by `umya-spreadsheet` that preserves styles, charts, and drawings.
pub struct WorkbookEditor {
    book: Workbook,
}

impl WorkbookEditor {
    /// Opens an existing `.xlsx` / `.xlsm` file from disk.
    pub fn open_path(path: &Path) -> Result<Self, XlsxError> {
        let book = reader::xlsx::read(path).map_err(|e| XlsxError::Format(e.to_string()))?;
        Ok(Self { book })
    }

    /// Opens an existing `.xlsx` / `.xlsm` workbook from an in-memory byte buffer.
    pub fn open_bytes(bytes: Vec<u8>) -> Result<Self, XlsxError> {
        let book = reader::xlsx::read_reader(Cursor::new(bytes), true)
            .map_err(|e| XlsxError::Format(e.to_string()))?;
        Ok(Self { book })
    }

    /// Provides read access to the underlying `Workbook` model.
    pub(crate) fn book(&self) -> &Workbook {
        &self.book
    }

    /// Provides mutable access to the underlying `Workbook` model.
    pub(crate) fn book_mut(&mut self) -> &mut Workbook {
        &mut self.book
    }

    /// Returns worksheet tab names in workbook order.
    pub fn sheet_names(&self) -> Vec<String> {
        self.book
            .sheet_collection()
            .iter()
            .map(|ws| ws.name().to_string())
            .collect()
    }

    /// Adds a new empty worksheet with the given name.
    pub fn add_sheet(&mut self, name: &str) -> Result<(), XlsxError> {
        self.book
            .new_sheet(name)
            .map_err(|e| XlsxError::Format(e.to_string()))?;
        Ok(())
    }

    /// Clones an existing worksheet under a new tab name.
    pub fn clone_sheet(&mut self, source_name: &str, new_name: &str) -> Result<(), XlsxError> {
        let mut cloned = self
            .book
            .sheet_by_name(source_name)
            .map_err(|_| XlsxError::InvalidArgument(format!("worksheet '{source_name}' not found")))?
            .clone();
        cloned.set_name(new_name);
        self.book
            .add_sheet(cloned)
            .map_err(|e| XlsxError::Format(e.to_string()))?;
        Ok(())
    }

    /// Renames an existing worksheet tab.
    pub fn rename_sheet(&mut self, old_name: &str, new_name: &str) -> Result<(), XlsxError> {
        let ws = self
            .book
            .sheet_by_name_mut(old_name)
            .map_err(|_| XlsxError::InvalidArgument(format!("worksheet '{old_name}' not found")))?;
        ws.set_name(new_name);
        Ok(())
    }

    /// Removes a worksheet by name.
    pub fn remove_sheet(&mut self, name: &str) -> Result<(), XlsxError> {
        self.book
            .remove_sheet_by_name(name)
            .map_err(|e| XlsxError::Format(e.to_string()))?;
        Ok(())
    }

    /// Reads the raw cell value at `addr` on `sheet_name`.
    pub fn get_cell(&self, sheet_name: &str, addr: CellAddress) -> Result<CellValue, XlsxError> {
        let ws = self
            .book
            .sheet_by_name(sheet_name)
            .map_err(|_| XlsxError::InvalidArgument(format!("worksheet '{sheet_name}' not found")))?;
        let a1 = addr.to_a1();
        let Some(cell) = ws.cell(a1.as_str()) else {
            return Ok(CellValue::Empty);
        };
        Ok(umya_cell_to_value(cell))
    }

    /// Reads the formula expression at `addr` if the cell contains a formula.
    pub fn get_formula(&self, sheet_name: &str, addr: CellAddress) -> Result<Option<String>, XlsxError> {
        let ws = self
            .book
            .sheet_by_name(sheet_name)
            .map_err(|_| XlsxError::InvalidArgument(format!("worksheet '{sheet_name}' not found")))?;
        let a1 = addr.to_a1();
        let Some(cell) = ws.cell(a1.as_str()) else {
            return Ok(None);
        };
        if cell.is_formula() {
            Ok(Some(cell.formula().to_string()))
        } else {
            Ok(None)
        }
    }

    /// Sets a typed cell value at `addr` while preserving existing formatting unless overridden.
    pub fn set_cell(
        &mut self,
        sheet_name: &str,
        addr: CellAddress,
        value: &CellValue,
    ) -> Result<(), XlsxError> {
        let ws = self
            .book
            .sheet_by_name_mut(sheet_name)
            .map_err(|_| XlsxError::InvalidArgument(format!("worksheet '{sheet_name}' not found")))?;
        let a1 = addr.to_a1();
        let cell = ws.cell_mut(a1.as_str());
        apply_value_to_umya_cell(cell, value);
        Ok(())
    }

    /// Sets a formula expression at `addr` while preserving existing cell formatting.
    pub fn set_formula(
        &mut self,
        sheet_name: &str,
        addr: CellAddress,
        formula: &str,
    ) -> Result<(), XlsxError> {
        let ws = self
            .book
            .sheet_by_name_mut(sheet_name)
            .map_err(|_| XlsxError::InvalidArgument(format!("worksheet '{sheet_name}' not found")))?;
        let a1 = addr.to_a1();
        let cleaned = formula.strip_prefix('=').unwrap_or(formula);
        ws.cell_mut(a1.as_str()).set_formula(cleaned);
        Ok(())
    }

    /// Clears value and formula in `addr` (keeps formatting intact).
    pub fn clear_cell(&mut self, sheet_name: &str, addr: CellAddress) -> Result<(), XlsxError> {
        let ws = self
            .book
            .sheet_by_name_mut(sheet_name)
            .map_err(|_| XlsxError::InvalidArgument(format!("worksheet '{sheet_name}' not found")))?;
        let a1 = addr.to_a1();
        if ws.cell(a1.as_str()).is_some() {
            ws.cell_mut(a1.as_str()).set_value("");
        }
        Ok(())
    }

    /// Patches cell styling at `addr` without discarding unspecified style attributes.
    pub fn patch_style(
        &mut self,
        sheet_name: &str,
        addr: CellAddress,
        patch: &CellStyle,
    ) -> Result<(), XlsxError> {
        let ws = self
            .book
            .sheet_by_name_mut(sheet_name)
            .map_err(|_| XlsxError::InvalidArgument(format!("worksheet '{sheet_name}' not found")))?;
        let a1 = addr.to_a1();
        let style = ws.style_mut(a1.as_str());

        if let Some(bold) = patch.bold {
            style.font_mut().set_bold(bold);
        }
        if let Some(italic) = patch.italic {
            style.font_mut().set_italic(italic);
        }
        if let Some(strike) = patch.strike {
            style.font_mut().set_strikethrough(strike);
        }
        if let Some(ref name) = patch.font_name {
            style.font_mut().set_name(name);
        }
        if let Some(size) = patch.font_size {
            style.font_mut().set_size(size);
        }
        if let Some(ref hex) = patch.font_color {
            let argb = to_argb_tuple(hex)?;
            style.font_mut().color_mut().set_argb(argb);
        }
        if let Some(ref hex) = patch.bg_color {
            let argb = to_argb_tuple(hex)?;
            let pattern = style.fill_mut().pattern_fill_mut();
            pattern.set_pattern_type(PatternValues::Solid);
            let mut color = UmyaColor::default();
            color.set_argb(argb);
            pattern.set_foreground_color(color);
        }
        if let Some(ref nf) = patch.num_format {
            style.number_format_mut().set_format_code(nf);
        }
        if let Some(wrap) = patch.wrap_text {
            style.alignment_mut().set_wrap_text(wrap);
        }
        if let Some(h) = patch.align {
            style.alignment_mut().set_horizontal(map_umya_h_align(h));
        }
        if let Some(v) = patch.vertical_align {
            style.alignment_mut().set_vertical(map_umya_v_align(v));
        }
        Ok(())
    }

    /// Inserts `count` blank rows at zero-based `row_index`, shifting rows below downward.
    pub fn insert_rows(
        &mut self,
        sheet_name: &str,
        row_index: u32,
        count: u32,
    ) -> Result<(), XlsxError> {
        if count == 0 {
            return Ok(());
        }
        self.ensure_sheet_exists(sheet_name)?;
        self.book.insert_new_row(sheet_name, row_index + 1, count);
        Ok(())
    }

    /// Removes `count` rows starting at zero-based `row_index`.
    pub fn remove_rows(
        &mut self,
        sheet_name: &str,
        row_index: u32,
        count: u32,
    ) -> Result<(), XlsxError> {
        if count == 0 {
            return Ok(());
        }
        self.ensure_sheet_exists(sheet_name)?;
        self.book.remove_row(sheet_name, row_index + 1, count);
        Ok(())
    }

    /// Inserts `count` blank columns at zero-based `col_index`.
    pub fn insert_columns(
        &mut self,
        sheet_name: &str,
        col_index: u32,
        count: u32,
    ) -> Result<(), XlsxError> {
        if count == 0 {
            return Ok(());
        }
        self.ensure_sheet_exists(sheet_name)?;
        let col_name = col_to_name(col_index);
        self.book.insert_new_column(sheet_name, &col_name, count);
        Ok(())
    }

    /// Removes `count` columns starting at zero-based `col_index`.
    pub fn remove_columns(
        &mut self,
        sheet_name: &str,
        col_index: u32,
        count: u32,
    ) -> Result<(), XlsxError> {
        if count == 0 {
            return Ok(());
        }
        self.ensure_sheet_exists(sheet_name)?;
        let col_name = col_to_name(col_index);
        self.book.remove_column(sheet_name, &col_name, count);
        Ok(())
    }

    /// Copies values, formulas, styles, and row height from `from_row` to `to_row` (0-based).
    pub fn copy_row(
        &mut self,
        sheet_name: &str,
        from_row: u32,
        to_row: u32,
    ) -> Result<(), XlsxError> {
        let ws = self
            .book
            .sheet_by_name_mut(sheet_name)
            .map_err(|_| XlsxError::InvalidArgument(format!("worksheet '{sheet_name}' not found")))?;

        let src_row_1 = from_row + 1;
        let dst_row_1 = to_row + 1;
        let (max_col, _) = ws.highest_column_and_row();
        let col_limit = max_col.max(1);

        let mut snapshots = Vec::new();
        for col_1 in 1..=col_limit {
            if let Some(cell) = ws.cell((col_1, src_row_1)) {
                snapshots.push((col_1, cell.clone()));
            }
        }

        let src_height = ws
            .row_dimension(src_row_1)
            .map(|dim| dim.height());

        for (_, mut cloned_cell) in snapshots {
            let coord = cloned_cell.coordinate_mut();
            coord.set_row_num(dst_row_1);
            ws.set_cell(cloned_cell);
        }

        if let Some(height) = src_height
            && height > 0.0
        {
            ws.row_dimension_mut(dst_row_1).set_height(height);
        }

        Ok(())
    }

    /// Sets column width (0-based index) on an existing worksheet.
    pub fn set_column_width(
        &mut self,
        sheet_name: &str,
        col: u32,
        width: f64,
    ) -> Result<(), XlsxError> {
        let ws = self
            .book
            .sheet_by_name_mut(sheet_name)
            .map_err(|_| XlsxError::InvalidArgument(format!("worksheet '{sheet_name}' not found")))?;
        let col_name = col_to_name(col);
        ws.column_dimension_mut(&col_name).set_width(width);
        Ok(())
    }

    /// Sets row height (0-based index) on an existing worksheet.
    pub fn set_row_height(
        &mut self,
        sheet_name: &str,
        row: u32,
        height: f64,
    ) -> Result<(), XlsxError> {
        let ws = self
            .book
            .sheet_by_name_mut(sheet_name)
            .map_err(|_| XlsxError::InvalidArgument(format!("worksheet '{sheet_name}' not found")))?;
        ws.row_dimension_mut(row + 1).set_height(height);
        Ok(())
    }

    /// Serializes the modified workbook into an in-memory `.xlsx` byte buffer.
    pub fn to_bytes(&self) -> Result<Vec<u8>, XlsxError> {
        let mut cursor = Cursor::new(Vec::new());
        writer::xlsx::write_writer(&self.book, &mut cursor)
            .map_err(|e| XlsxError::Format(e.to_string()))?;
        Ok(cursor.into_inner())
    }

    /// Saves the modified workbook to `path` (optionally encrypted with `password`).
    pub fn save_path(&self, path: &Path, password: Option<&str>) -> Result<(), XlsxError> {
        match password {
            Some(pw) => writer::xlsx::write_with_password(&self.book, path, pw),
            None => writer::xlsx::write(&self.book, path),
        }
        .map_err(|e| XlsxError::Format(e.to_string()))?;
        Ok(())
    }

    fn ensure_sheet_exists(&self, sheet_name: &str) -> Result<(), XlsxError> {
        if self.book.sheet_by_name(sheet_name).is_err() {
            return Err(XlsxError::InvalidArgument(format!(
                "worksheet '{sheet_name}' not found"
            )));
        }
        Ok(())
    }
}

pub(crate) fn apply_value_to_umya_cell(cell: &mut umya_spreadsheet::Cell, value: &CellValue) {
    match value {
        CellValue::Empty => {
            cell.set_value("");
        }
        CellValue::String(s) | CellValue::DateTime(s) | CellValue::Error(s) => {
            cell.set_value(s.as_str());
        }
        CellValue::Number(n) => {
            cell.set_value_number(*n);
        }
        CellValue::Bool(b) => {
            cell.set_value_bool(*b);
        }
    }
}

pub(crate) fn umya_cell_to_value(cell: &umya_spreadsheet::Cell) -> CellValue {
    let raw = cell.value();
    if raw.is_empty() && !cell.is_formula() {
        return CellValue::Empty;
    }
    match cell.data_type() {
        "b" => match raw.as_ref() {
            "1" | "true" | "TRUE" => CellValue::Bool(true),
            _ => CellValue::Bool(false),
        },
        "n" => raw
            .parse::<f64>()
            .map(CellValue::Number)
            .unwrap_or_else(|_| CellValue::String(raw.to_string())),
        "e" => CellValue::Error(raw.to_string()),
        _ => CellValue::String(raw.to_string()),
    }
}

fn to_argb_tuple(input: &str) -> Result<(u8, u8, u8, u8), XlsxError> {
    let raw = input.trim();
    let hex = raw
        .strip_prefix('#')
        .or_else(|| raw.strip_prefix("0x"))
        .or_else(|| raw.strip_prefix("0X"))
        .unwrap_or(raw);

    let expanded = match hex.len() {
        3 => {
            let b = hex.as_bytes();
            format!(
                "FF{}{}{}{}{}{}",
                b[0] as char, b[0] as char, b[1] as char, b[1] as char, b[2] as char, b[2] as char
            )
        }
        6 => format!("FF{hex}"),
        8 => hex.to_string(),
        _ => {
            return Err(XlsxError::InvalidArgument(format!(
                "invalid hex color '{input}': expected #RGB, #RRGGBB, or AARRGGBB"
            )));
        }
    };

    let parse_byte = |slice: &str| -> Result<u8, XlsxError> {
        u8::from_str_radix(slice, 16)
            .map_err(|_| XlsxError::InvalidArgument(format!("invalid hex color: '{input}'")))
    };

    Ok((
        parse_byte(&expanded[0..2])?,
        parse_byte(&expanded[2..4])?,
        parse_byte(&expanded[4..6])?,
        parse_byte(&expanded[6..8])?,
    ))
}

fn map_umya_h_align(v: HorizontalAlign) -> HorizontalAlignmentValues {
    match v {
        HorizontalAlign::General => HorizontalAlignmentValues::General,
        HorizontalAlign::Left => HorizontalAlignmentValues::Left,
        HorizontalAlign::Center => HorizontalAlignmentValues::Center,
        HorizontalAlign::Right => HorizontalAlignmentValues::Right,
        HorizontalAlign::Fill => HorizontalAlignmentValues::Fill,
        HorizontalAlign::Justify => HorizontalAlignmentValues::Justify,
        HorizontalAlign::CenterAcross => HorizontalAlignmentValues::CenterContinuous,
        HorizontalAlign::Distributed => HorizontalAlignmentValues::Distributed,
    }
}

fn map_umya_v_align(v: VerticalAlign) -> VerticalAlignmentValues {
    match v {
        VerticalAlign::Top => VerticalAlignmentValues::Top,
        VerticalAlign::Center => VerticalAlignmentValues::Center,
        VerticalAlign::Bottom => VerticalAlignmentValues::Bottom,
        VerticalAlign::Justify => VerticalAlignmentValues::Justify,
        VerticalAlign::Distributed => VerticalAlignmentValues::Distributed,
    }
}

/// Merges multiple `.xlsx` / `.xlsm` byte buffers into a single workbook,
/// preserving styles and deduplicating conflicting worksheet names within Excel's 31-char limit.
pub fn merge_workbooks_bytes(workbooks: &[Vec<u8>]) -> Result<Vec<u8>, XlsxError> {
    let Some((first, rest)) = workbooks.split_first() else {
        return Err(XlsxError::InvalidArgument(
            "at least one workbook is required for merging".into(),
        ));
    };

    let mut base = WorkbookEditor::open_bytes(first.clone())?;
    let mut existing_names = base.sheet_names();

    for raw in rest {
        let other = WorkbookEditor::open_bytes(raw.clone())?;
        for sheet in other.book().sheet_collection() {
            let mut cloned = sheet.clone();
            let target_name = deduplicate_sheet_name(cloned.name(), &existing_names);
            cloned.set_name(&target_name);
            base.book_mut()
                .add_sheet(cloned)
                .map_err(|e| XlsxError::Format(e.to_string()))?;
            existing_names.push(target_name);
        }
    }

    base.to_bytes()
}

fn deduplicate_sheet_name(desired: &str, existing: &[String]) -> String {
    if !existing.iter().any(|n| n.eq_ignore_ascii_case(desired)) {
        return desired.to_string();
    }

    let mut counter = 2usize;
    loop {
        let suffix = format!(" ({counter})");
        let max_prefix_len = 31usize.saturating_sub(suffix.len());
        let mut prefix = String::new();
        for ch in desired.chars() {
            if prefix.chars().count() >= max_prefix_len {
                break;
            }
            prefix.push(ch);
        }
        let candidate = format!("{prefix}{suffix}");
        if !existing.iter().any(|n| n.eq_ignore_ascii_case(&candidate)) {
            return candidate;
        }
        counter += 1;
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[cfg(all(feature = "write", feature = "read"))]
    #[test]
    fn edits_existing_xlsx_preserving_sheets_and_inserting_rows() {
        let wb = crate::writer::WorkbookWriter::new();
        let ws = wb.add_sheet(Some("Invoice")).unwrap();
        ws.write_cell(
            CellAddress::parse("A1").unwrap(),
            &CellValue::from("Template Title"),
            Some(&CellStyle {
                bold: Some(true),
                bg_color: Some("#E2E8F0".into()),
                ..Default::default()
            }),
        )
        .unwrap();
        ws.write_cell(CellAddress::parse("A3").unwrap(), &CellValue::from("Footer"), None)
            .unwrap();
        let original_bytes = wb.to_bytes().unwrap();

        let mut editor = WorkbookEditor::open_bytes(original_bytes).unwrap();
        editor
            .set_cell("Invoice", CellAddress::parse("A1").unwrap(), &CellValue::from("Updated Title"))
            .unwrap();
        editor.insert_rows("Invoice", 1, 2).unwrap();
        editor
            .set_cell("Invoice", CellAddress::parse("B2").unwrap(), &CellValue::from(500.0))
            .unwrap();
        editor
            .patch_style(
                "Invoice",
                CellAddress::parse("B2").unwrap(),
                &CellStyle {
                    bold: Some(true),
                    num_format: Some("#,##0.00".into()),
                    ..Default::default()
                },
            )
            .unwrap();

        let saved = editor.to_bytes().unwrap();
        let mut reader = crate::reader::WorkbookReader::open_bytes(saved).unwrap();
        assert_eq!(
            reader.read_cell("Invoice", CellAddress::parse("A1").unwrap()).unwrap(),
            CellValue::String("Updated Title".into())
        );
        assert_eq!(
            reader.read_cell("Invoice", CellAddress::parse("B2").unwrap()).unwrap(),
            CellValue::Number(500.0)
        );
        assert_eq!(
            reader.read_cell("Invoice", CellAddress::parse("A5").unwrap()).unwrap(),
            CellValue::String("Footer".into())
        );
    }

    #[cfg(all(feature = "write", feature = "read"))]
    #[test]
    fn merges_multiple_workbooks_with_deduplicated_sheet_names() {
        let wb1 = crate::writer::WorkbookWriter::new();
        let s1 = wb1.add_sheet(Some("Report")).unwrap();
        s1.write_cell(CellAddress::parse("A1").unwrap(), &CellValue::from("First"), None)
            .unwrap();

        let wb2 = crate::writer::WorkbookWriter::new();
        let s2 = wb2.add_sheet(Some("Report")).unwrap();
        s2.write_cell(CellAddress::parse("A1").unwrap(), &CellValue::from("Second"), None)
            .unwrap();

        let merged = merge_workbooks_bytes(&[wb1.to_bytes().unwrap(), wb2.to_bytes().unwrap()]).unwrap();
        let mut reader = crate::reader::WorkbookReader::open_bytes(merged).unwrap();
        assert_eq!(reader.sheet_names(), vec!["Report", "Report (2)"]);
        assert_eq!(
            reader.read_cell("Report", CellAddress::parse("A1").unwrap()).unwrap(),
            CellValue::String("First".into())
        );
        assert_eq!(
            reader.read_cell("Report (2)", CellAddress::parse("A1").unwrap()).unwrap(),
            CellValue::String("Second".into())
        );
    }
}