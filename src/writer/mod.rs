pub mod advanced;
#[cfg(feature = "nsh")]
pub mod nsh;

use std::path::Path;
use std::sync::{Arc, Mutex, MutexGuard};

#[cfg(feature = "nsh")]
use nsh_core::prelude::*;
use rust_xlsxwriter::{DocProperties, ExcelDateTime, Format, Note, Url, Workbook, Worksheet};
use serde::{Deserialize, Serialize};

use crate::address::{CellAddress, MAX_COL, RangeRef};
use crate::error::XlsxError;
use crate::types::{CellValue, SheetVisibility};
use crate::style::{CellStyle, parse_color};

/// Workbook-level document metadata properties.
#[cfg_attr(feature = "nsh", derive(JsObject))]
#[derive(Debug, Clone, Default, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct WorkbookProperties {
    /// Document title.
    pub title: Option<String>,
    /// Document subject.
    pub subject: Option<String>,
    /// Document author.
    pub author: Option<String>,
    /// Organization or company name.
    pub company: Option<String>,
    /// Document comments/description.
    pub comments: Option<String>,
}

/// Options for generating a styled worksheet from JSON row objects.
#[cfg_attr(feature = "nsh", derive(JsObject))]
#[derive(Debug, Clone, Default, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct FromJsonOptions {
    /// Target worksheet name (defaults to `"Sheet1"`).
    pub sheet_name: Option<String>,
    /// Explicit ordered column keys (inferred from rows when omitted).
    pub columns: Option<Vec<String>>,
    /// Style applied to the header row.
    pub header_style: Option<CellStyle>,
    /// Enables worksheet autofilter over the generated table.
    pub auto_filter: Option<bool>,
    /// Freezes the header row (`row 1`).
    pub freeze_header: Option<bool>,
    /// Automatically fits column widths after writing data.
    pub auto_fit: Option<bool>,
}

/// Thread-safe workbook builder backed by `rust_xlsxwriter`.
#[derive(Clone)]
pub struct WorkbookWriter {
    inner: Arc<Mutex<Workbook>>,
}

impl Default for WorkbookWriter {
    fn default() -> Self {
        Self::new()
    }
}

impl WorkbookWriter {
    /// Creates an empty workbook with no worksheets.
    pub fn new() -> Self {
        Self {
            inner: Arc::new(Mutex::new(Workbook::new())),
        }
    }

    /// Adds a new worksheet with an optional tab name and returns its handle.
    pub fn add_sheet(&self, name: Option<&str>) -> Result<WorksheetHandle, XlsxError> {
        let mut wb = self.lock()?;
        let index = wb.worksheets().len();
        let ws = wb.add_worksheet();
        if let Some(n) = name {
            ws.set_name(n).map_err(map_writer_err)?;
        }
        Ok(WorksheetHandle {
            workbook: Arc::clone(&self.inner),
            index,
        })
    }

    /// Returns a handle to an existing worksheet by zero-based index.
    pub fn sheet_at(&self, index: usize) -> Result<WorksheetHandle, XlsxError> {
        let mut wb = self.lock()?;
        if index >= wb.worksheets().len() {
            return Err(XlsxError::InvalidArgument(format!(
                "worksheet index {index} is out of bounds"
            )));
        }
        Ok(WorksheetHandle {
            workbook: Arc::clone(&self.inner),
            index,
        })
    }

    /// Returns a handle to an existing worksheet by tab name.
    pub fn sheet_by_name(&self, name: &str) -> Result<WorksheetHandle, XlsxError> {
        let mut wb = self.lock()?;
        let index = wb
            .worksheets()
            .iter()
            .position(|ws| ws.name() == name)
            .ok_or_else(|| XlsxError::InvalidArgument(format!("worksheet '{name}' not found")))?;
        Ok(WorksheetHandle {
            workbook: Arc::clone(&self.inner),
            index,
        })
    }

    /// Returns worksheet names in tab order.
    pub fn sheet_names(&self) -> Result<Vec<String>, XlsxError> {
        let mut wb = self.lock()?;
        Ok(wb.worksheets().iter().map(|ws| ws.name()).collect())
    }

    /// Sets workbook document properties (title, author, company, etc.).
    pub fn set_properties(&self, props: &WorkbookProperties) -> Result<(), XlsxError> {
        let mut doc = DocProperties::new();
        if let Some(ref v) = props.title {
            doc = doc.set_title(v);
        }
        if let Some(ref v) = props.subject {
            doc = doc.set_subject(v);
        }
        if let Some(ref v) = props.author {
            doc = doc.set_author(v);
        }
        if let Some(ref v) = props.company {
            doc = doc.set_company(v);
        }
        if let Some(ref v) = props.comments {
            doc = doc.set_comment(v);
        }
        let mut wb = self.lock()?;
        wb.set_properties(&doc);
        Ok(())
    }

    /// Defines a workbook-level named range or constant formula.
    pub fn define_name(&self, name: &str, formula: &str) -> Result<(), XlsxError> {
        let mut wb = self.lock()?;
        wb.define_name(name, formula).map_err(map_writer_err)?;
        Ok(())
    }

    /// Serializes the workbook into an in-memory `.xlsx` byte buffer.
    pub fn to_bytes(&self) -> Result<Vec<u8>, XlsxError> {
        let mut wb = self.lock()?;
        wb.save_to_buffer().map_err(map_writer_err)
    }

    /// Saves the workbook to disk at `path`.
    pub fn save_path(&self, path: &Path) -> Result<(), XlsxError> {
        let mut wb = self.lock()?;
        wb.save(path).map_err(map_writer_err)
    }

    fn lock(&self) -> Result<MutexGuard<'_, Workbook>, XlsxError> {
        self.inner
            .lock()
            .map_err(|_| XlsxError::Format("workbook mutex poisoned".into()))
    }
}

/// Handle to a single worksheet inside a [`WorkbookWriter`].
#[derive(Clone)]
pub struct WorksheetHandle {
    pub(crate) workbook: Arc<Mutex<Workbook>>,
    pub(crate) index: usize,
}

impl WorksheetHandle {
    /// Executes a closure with mutable access to the underlying `Worksheet`.
    pub fn with_sheet<F, R>(&self, f: F) -> Result<R, XlsxError>
    where
        F: FnOnce(&mut Worksheet) -> Result<R, XlsxError>,
    {
        let mut wb = self
            .workbook
            .lock()
            .map_err(|_| XlsxError::Format("workbook mutex poisoned".into()))?;
        let ws = wb
            .worksheet_from_index(self.index)
            .map_err(map_writer_err)?;
        f(ws)
    }

    /// Returns the worksheet tab name.
    pub fn name(&self) -> Result<String, XlsxError> {
        self.with_sheet(|ws| Ok(ws.name()))
    }

    /// Renames the worksheet tab.
    pub fn set_name(&self, name: &str) -> Result<(), XlsxError> {
        self.with_sheet(|ws| {
            ws.set_name(name).map_err(map_writer_err)?;
            Ok(())
        })
    }

    /// Writes a typed [`CellValue`] at `addr` with an optional [`CellStyle`].
    pub fn write_cell(
        &self,
        addr: CellAddress,
        value: &CellValue,
        style: Option<&CellStyle>,
    ) -> Result<(), XlsxError> {
        let fmt = style.map(CellStyle::to_format).transpose()?;
        let col = to_u16_col(addr.col)?;
        self.with_sheet(|ws| write_cell_internal(ws, addr.row, col, value, fmt.as_ref()))
    }

    /// Writes a formula string (e.g. `"=SUM(B2:B10)"`) at `addr`.
    pub fn write_formula(
        &self,
        addr: CellAddress,
        formula: &str,
        style: Option<&CellStyle>,
    ) -> Result<(), XlsxError> {
        let fmt = style.map(CellStyle::to_format).transpose()?;
        let col = to_u16_col(addr.col)?;
        self.with_sheet(|ws| {
            match fmt.as_ref() {
                Some(f) => ws.write_formula_with_format(addr.row, col, formula, f),
                None => ws.write_formula(addr.row, col, formula),
            }
            .map_err(map_writer_err)?;
            Ok(())
        })
    }

    /// Writes an ISO-8601 date/time string (e.g. `"2026-12-30"` or `"2026-12-30T14:30:00"`).
    pub fn write_datetime(
        &self,
        addr: CellAddress,
        iso_datetime: &str,
        style: Option<&CellStyle>,
    ) -> Result<(), XlsxError> {
        let dt = ExcelDateTime::parse_from_str(iso_datetime).map_err(|e| {
            XlsxError::InvalidArgument(format!("invalid ISO datetime '{iso_datetime}': {e}"))
        })?;
        let fmt = style.map(CellStyle::to_format).transpose()?;
        let col = to_u16_col(addr.col)?;
        self.with_sheet(|ws| {
            match fmt.as_ref() {
                Some(f) => ws.write_datetime_with_format(addr.row, col, &dt, f),
                None => ws.write_datetime(addr.row, col, &dt),
            }
            .map_err(map_writer_err)?;
            Ok(())
        })
    }

    /// Writes a horizontal row of [`CellValue`] items starting at `(row, start_col)`.
    pub fn write_row(
        &self,
        row: u32,
        start_col: u32,
        values: &[CellValue],
        style: Option<&CellStyle>,
    ) -> Result<(), XlsxError> {
        let fmt = style.map(CellStyle::to_format).transpose()?;
        self.with_sheet(|ws| {
            for (offset, val) in values.iter().enumerate() {
                let col = to_u16_col(start_col + offset as u32)?;
                write_cell_internal(ws, row, col, val, fmt.as_ref())?;
            }
            Ok(())
        })
    }

    /// Writes a 2D matrix of [`CellValue`] rows starting at `origin`.
    pub fn write_matrix(
        &self,
        origin: CellAddress,
        rows: &[Vec<CellValue>],
        style: Option<&CellStyle>,
    ) -> Result<(), XlsxError> {
        let fmt = style.map(CellStyle::to_format).transpose()?;
        self.with_sheet(|ws| {
            for (r_off, row) in rows.iter().enumerate() {
                let r = origin.row + r_off as u32;
                for (c_off, val) in row.iter().enumerate() {
                    let c = to_u16_col(origin.col + c_off as u32)?;
                    write_cell_internal(ws, r, c, val, fmt.as_ref())?;
                }
            }
            Ok(())
        })
    }

    /// Writes a hyperlink at `addr` with optional display text and style.
    pub fn write_url(
        &self,
        addr: CellAddress,
        url: &str,
        text: Option<&str>,
        style: Option<&CellStyle>,
    ) -> Result<(), XlsxError> {
        let fmt = style.map(CellStyle::to_format).transpose()?;
        let col = to_u16_col(addr.col)?;
        let mut link = Url::new(url);
        if let Some(label) = text {
            link = link.set_text(label);
        }
        self.with_sheet(|ws| {
            match fmt.as_ref() {
                Some(f) => ws.write_url_with_format(addr.row, col, link, f),
                None => ws.write_url(addr.row, col, link),
            }
            .map_err(map_writer_err)?;
            Ok(())
        })
    }

    /// Attaches a cell note/comment at `addr`.
    pub fn add_note(
        &self,
        addr: CellAddress,
        text: &str,
        author: Option<&str>,
    ) -> Result<(), XlsxError> {
        let col = to_u16_col(addr.col)?;
        let mut note = Note::new(text);
        if let Some(a) = author {
            note = note.set_author(a);
        }
        self.with_sheet(|ws| {
            ws.insert_note(addr.row, col, &note).map_err(map_writer_err)?;
            Ok(())
        })
    }

    /// Sets the width of a zero-based column in character units.
    pub fn set_column_width(&self, col: u32, width: f64) -> Result<(), XlsxError> {
        let col_u16 = to_u16_col(col)?;
        self.with_sheet(|ws| {
            ws.set_column_width(col_u16, width)
                .map_err(map_writer_err)?;
            Ok(())
        })
    }

    /// Sets the height of a zero-based row in points.
    pub fn set_row_height(&self, row: u32, height: f64) -> Result<(), XlsxError> {
        self.with_sheet(|ws| {
            ws.set_row_height(row, height).map_err(map_writer_err)?;
            Ok(())
        })
    }

    /// Automatically fits column widths to cell contents on this worksheet.
    pub fn auto_fit(&self) -> Result<(), XlsxError> {
        self.with_sheet(|ws| {
            ws.autofit();
            Ok(())
        })
    }

    /// Merges cells across `range` and writes an optional center/formatted value.
    pub fn merge_range(
        &self,
        range: RangeRef,
        value: &CellValue,
        style: Option<&CellStyle>,
    ) -> Result<(), XlsxError> {
        let fmt = style
            .map(CellStyle::to_format)
            .transpose()?
            .unwrap_or_default();
        let c1 = to_u16_col(range.start.col)?;
        let c2 = to_u16_col(range.end.col)?;
        let text = value.to_string();
        self.with_sheet(|ws| {
            ws.merge_range(range.start.row, c1, range.end.row, c2, &text, &fmt)
                .map_err(map_writer_err)?;
            Ok(())
        })
    }

    /// Freezes rows above `row` and columns to the left of `col`.
    pub fn freeze_panes(&self, row: u32, col: u32) -> Result<(), XlsxError> {
        let col_u16 = to_u16_col(col)?;
        self.with_sheet(|ws| {
            ws.set_freeze_panes(row, col_u16).map_err(map_writer_err)?;
            Ok(())
        })
    }

    /// Enables an Excel AutoFilter over `range`.
    pub fn set_autofilter(&self, range: RangeRef) -> Result<(), XlsxError> {
        let c1 = to_u16_col(range.start.col)?;
        let c2 = to_u16_col(range.end.col)?;
        self.with_sheet(|ws| {
            ws.autofilter(range.start.row, c1, range.end.row, c2)
                .map_err(map_writer_err)?;
            Ok(())
        })
    }

    /// Groups rows `start_row..=end_row` as a collapsible outline.
    pub fn group_rows(&self, start_row: u32, end_row: u32) -> Result<(), XlsxError> {
        self.with_sheet(|ws| {
            ws.group_rows(start_row, end_row).map_err(map_writer_err)?;
            Ok(())
        })
    }

    /// Groups columns `start_col..=end_col` as a collapsible outline.
    pub fn group_columns(&self, start_col: u32, end_col: u32) -> Result<(), XlsxError> {
        let c1 = to_u16_col(start_col)?;
        let c2 = to_u16_col(end_col)?;
        self.with_sheet(|ws| {
            ws.group_columns(c1, c2).map_err(map_writer_err)?;
            Ok(())
        })
    }

    /// Sets the worksheet tab color (`#RRGGBB` or named color).
    pub fn set_tab_color(&self, color: &str) -> Result<(), XlsxError> {
        let parsed = parse_color(color)?;
        self.with_sheet(|ws| {
            ws.set_tab_color(parsed);
            Ok(())
        })
    }

    /// Sets worksheet zoom percentage (`10..=400`).
    pub fn set_zoom(&self, zoom: u16) -> Result<(), XlsxError> {
        self.with_sheet(|ws| {
            ws.set_zoom(zoom);
            Ok(())
        })
    }

    /// Shows or hides worksheet gridlines on screen.
    pub fn set_gridlines(&self, visible: bool) -> Result<(), XlsxError> {
        self.with_sheet(|ws| {
            ws.set_screen_gridlines(visible);
            Ok(())
        })
    }

    /// Sets worksheet visibility state (`visible`, `hidden`, or `veryHidden`).
    pub fn set_visibility(&self, visibility: SheetVisibility) -> Result<(), XlsxError> {
        self.with_sheet(|ws| {
            match visibility {
                SheetVisibility::Visible => {
                    ws.set_hidden(false);
                    ws.set_very_hidden(false);
                }
                SheetVisibility::Hidden => {
                    ws.set_hidden(true);
                }
                SheetVisibility::VeryHidden => {
                    ws.set_very_hidden(true);
                }
            }
            Ok(())
        })
    }

    /// Protects the worksheet with an optional password.
    pub fn protect(&self, password: Option<&str>) -> Result<(), XlsxError> {
        self.with_sheet(|ws| {
            match password {
                Some(pw) => ws.protect_with_password(pw),
                None => ws.protect(),
            };
            Ok(())
        })
    }
}

/// Builds a styled `.xlsx` workbook buffer from an array of JSON objects.
pub fn build_from_json_objects(
    rows: &[serde_json::Map<String, serde_json::Value>],
    opts: &FromJsonOptions,
) -> Result<Vec<u8>, XlsxError> {
    let wb = WorkbookWriter::new();
    let sheet_name = opts.sheet_name.as_deref().unwrap_or("Sheet1");
    let ws = wb.add_sheet(Some(sheet_name))?;

    let columns: Vec<String> = match &opts.columns {
        Some(cols) => cols.clone(),
        None => {
            let mut inferred = Vec::new();
            for row in rows {
                for key in row.keys() {
                    if !inferred.contains(key) {
                        inferred.push(key.clone());
                    }
                }
            }
            inferred
        }
    };

    if columns.is_empty() {
        return wb.to_bytes();
    }

    let default_header = CellStyle {
        bold: Some(true),
        bg_color: Some("#F3F4F6".into()),
        ..Default::default()
    };
    let header_style = opts.header_style.as_ref().unwrap_or(&default_header);
    let header_vals: Vec<CellValue> = columns.iter().cloned().map(CellValue::String).collect();
    ws.write_row(0, 0, &header_vals, Some(header_style))?;

    for (idx, row) in rows.iter().enumerate() {
        let row_vals: Vec<CellValue> = columns
            .iter()
            .map(|col| {
                row.get(col)
                    .cloned()
                    .map(CellValue::from_json)
                    .unwrap_or(CellValue::Empty)
            })
            .collect();
        ws.write_row((idx + 1) as u32, 0, &row_vals, None)?;
    }

    if opts.freeze_header.unwrap_or(true) {
        ws.freeze_panes(1, 0)?;
    }
    if opts.auto_filter.unwrap_or(true) {
        let end = CellAddress::new(rows.len() as u32, (columns.len() - 1) as u32)?;
        let start = CellAddress::new(0, 0)?;
        ws.set_autofilter(RangeRef::from_coords(start, end))?;
    }
    if opts.auto_fit.unwrap_or(true) {
        ws.auto_fit()?;
    }

    wb.to_bytes()
}

/// Builds an `.xlsx` workbook buffer from a delimited CSV string.
pub fn build_from_csv(
    csv: &str,
    delimiter: char,
    sheet_name: Option<&str>,
    auto_fit: bool,
) -> Result<Vec<u8>, XlsxError> {
    let wb = WorkbookWriter::new();
    let ws = wb.add_sheet(Some(sheet_name.unwrap_or("Sheet1")))?;
    let parsed_rows = parse_csv(csv, delimiter);

    let matrix: Vec<Vec<CellValue>> = parsed_rows
        .into_iter()
        .map(|row| {
            row.into_iter()
                .map(|field| {
                    if field.is_empty() {
                        CellValue::Empty
                    } else if let Ok(n) = field.parse::<f64>() && n.is_finite() {
                        CellValue::Number(n)
                    } else if field.eq_ignore_ascii_case("true") {
                        CellValue::Bool(true)
                    } else if field.eq_ignore_ascii_case("false") {
                        CellValue::Bool(false)
                    } else {
                        CellValue::String(field)
                    }
                })
                .collect()
        })
        .collect();

    ws.write_matrix(CellAddress::new(0, 0)?, &matrix, None)?;
    if auto_fit {
        ws.auto_fit()?;
    }
    wb.to_bytes()
}

pub(crate) fn to_u16_col(col: u32) -> Result<u16, XlsxError> {
    if col > MAX_COL {
        return Err(XlsxError::InvalidArgument(format!(
            "column index {col} exceeds Excel maximum ({MAX_COL})"
        )));
    }
    Ok(col as u16)
}

pub(crate) fn map_writer_err(err: rust_xlsxwriter::XlsxError) -> XlsxError {
    XlsxError::Format(err.to_string())
}

fn write_cell_internal(
    ws: &mut Worksheet,
    row: u32,
    col: u16,
    value: &CellValue,
    fmt: Option<&Format>,
) -> Result<(), XlsxError> {
    match value {
        CellValue::Empty => {
            if let Some(f) = fmt {
                ws.write_blank(row, col, f).map_err(map_writer_err)?;
            }
        }
        CellValue::String(s) | CellValue::Error(s) => {
            match fmt {
                Some(f) => ws.write_string_with_format(row, col, s, f),
                None => ws.write_string(row, col, s),
            }
            .map_err(map_writer_err)?;
        }
        CellValue::Number(n) => {
            match fmt {
                Some(f) => ws.write_number_with_format(row, col, *n, f),
                None => ws.write_number(row, col, *n),
            }
            .map_err(map_writer_err)?;
        }
        CellValue::Bool(b) => {
            match fmt {
                Some(f) => ws.write_boolean_with_format(row, col, *b, f),
                None => ws.write_boolean(row, col, *b),
            }
            .map_err(map_writer_err)?;
        }
        CellValue::DateTime(iso) => {
            if let Ok(dt) = ExcelDateTime::parse_from_str(iso) {
                match fmt {
                    Some(f) => ws.write_datetime_with_format(row, col, &dt, f),
                    None => ws.write_datetime(row, col, &dt),
                }
                .map_err(map_writer_err)?;
            } else {
                match fmt {
                    Some(f) => ws.write_string_with_format(row, col, iso, f),
                    None => ws.write_string(row, col, iso),
                }
                .map_err(map_writer_err)?;
            }
        }
    }
    Ok(())
}

fn parse_csv(input: &str, delimiter: char) -> Vec<Vec<String>> {
    let mut rows = Vec::new();
    let mut current_row = Vec::new();
    let mut current_field = String::new();
    let mut in_quotes = false;
    let mut chars = input.chars().peekable();

    while let Some(ch) = chars.next() {
        if in_quotes {
            if ch == '"' {
                if chars.peek() == Some(&'"') {
                    chars.next();
                    current_field.push('"');
                } else {
                    in_quotes = false;
                }
            } else {
                current_field.push(ch);
            }
        } else if ch == '"' && current_field.is_empty() {
            in_quotes = true;
        } else if ch == delimiter {
            current_row.push(std::mem::take(&mut current_field));
        } else if ch == '\r' {
            if chars.peek() == Some(&'\n') {
                chars.next();
            }
            current_row.push(std::mem::take(&mut current_field));
            rows.push(std::mem::take(&mut current_row));
        } else if ch == '\n' {
            current_row.push(std::mem::take(&mut current_field));
            rows.push(std::mem::take(&mut current_row));
        } else {
            current_field.push(ch);
        }
    }

    if !current_field.is_empty() || !current_row.is_empty() {
        current_row.push(current_field);
        rows.push(current_row);
    }

    rows
}

#[cfg(test)]
mod tests {
    use super::*;

    #[cfg(feature = "read")]
    #[test]
    fn json_and_csv_builders_roundtrip() {
        let mut row1 = serde_json::Map::new();
        row1.insert("Name".into(), serde_json::json!("Alpha"));
        row1.insert("Score".into(), serde_json::json!(99.5));

        let bytes = build_from_json_objects(&[row1], &FromJsonOptions::default()).unwrap();
        let mut reader = crate::reader::WorkbookReader::open_bytes(bytes).unwrap();
        let objs = reader.read_as_objects("Sheet1", 0, true).unwrap();
        assert_eq!(objs.len(), 1);
        assert_eq!(objs[0]["Name"], serde_json::json!("Alpha"));
        assert_eq!(objs[0]["Score"], serde_json::json!(99.5));

        let csv_bytes = build_from_csv("Item,Qty,Active\n\"Pen, Blue\",4,true", ',', None, true).unwrap();
        let mut csv_reader = crate::reader::WorkbookReader::open_bytes(csv_bytes).unwrap();
        let rows = csv_reader
            .read_sheet("Sheet1", &crate::reader::ReadOptions::default())
            .unwrap();
        assert_eq!(rows[1][0], CellValue::String("Pen, Blue".into()));
        assert_eq!(rows[1][1], CellValue::Number(4.0));
        assert_eq!(rows[1][2], CellValue::Bool(true));
    }

    #[test]
    fn writer_supports_formulas_notes_links_and_protection() {
        let wb = WorkbookWriter::new();
        wb.set_properties(&WorkbookProperties {
            title: Some("Q4 Report".into()),
            author: Some("NSH".into()),
            ..Default::default()
        })
        .unwrap();

        let ws = wb.add_sheet(Some("Report")).unwrap();
        ws.write_cell(CellAddress::parse("A1").unwrap(), &CellValue::from("Total"), None)
            .unwrap();
        ws.write_formula(CellAddress::parse("B1").unwrap(), "=SUM(10,20)", None)
            .unwrap();
        ws.write_datetime(CellAddress::parse("C1").unwrap(), "2026-12-30T09:15:00", None)
            .unwrap();
        ws.write_url(
            CellAddress::parse("D1").unwrap(),
            "https://nsh.dev",
            Some("NSH"),
            None,
        )
        .unwrap();
        ws.add_note(CellAddress::parse("A1").unwrap(), "Check total", Some("Bot"))
            .unwrap();
        ws.set_tab_color("#2563EB").unwrap();
        ws.protect(Some("secret")).unwrap();

        assert!(!wb.to_bytes().unwrap().is_empty());
    }
}