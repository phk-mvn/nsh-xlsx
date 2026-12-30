use std::fs::File;
use std::io::{BufReader, Cursor, Read, Seek};
use std::path::Path;

#[cfg(feature = "nsh")]
pub mod nsh;

use calamine::{
    Data, Dimensions, Ods, Range, Reader, SheetVisible, Sheets, Xls, Xlsb, Xlsx,
    open_workbook_auto, open_workbook_auto_from_rs,
};
#[cfg(feature = "nsh")]
use nsh_core::prelude::*;
use serde::{Deserialize, Serialize};

use crate::address::{CellAddress, RangeRef};
use crate::error::XlsxError;
use crate::types::{CellValue, MergedRange, SheetMeta, SheetVisibility, WorkbookMeta};

/// Options controlling worksheet row reading.
#[derive(Debug, Clone, Default)]
pub struct ReadOptions {
    /// Zero-based row offset relative to A1.
    pub offset: u32,
    /// Maximum number of rows to return (`None` reads all remaining rows).
    pub limit: Option<u32>,
    /// When `true`, rows containing only empty cells are omitted.
    pub skip_empty_rows: bool,
    /// When `true`, trailing empty cells at the end of each row are trimmed.
    pub trim_trailing_empty: bool,
}

/// Formula cell descriptor returned by formula inspection.
#[cfg_attr(feature = "nsh", derive(JsObject))]
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
pub struct FormulaCell {
    /// Zero-based row index.
    pub row: u32,
    /// Zero-based column index.
    pub col: u32,
    /// A1 coordinate (e.g. `"B3"`).
    pub a1: String,
    /// Raw formula expression (without leading `=` in calamine).
    pub formula: String,
}

/// Workbook-level defined name entry.
#[cfg_attr(feature = "nsh", derive(JsObject))]
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
pub struct DefinedNameInfo {
    /// Defined name identifier.
    pub name: String,
    /// Target formula or range expression.
    pub formula: String,
}

enum ReaderBackend {
    File(Sheets<BufReader<File>>),
    Memory(Sheets<Cursor<Vec<u8>>>),
}

/// Streaming/lazy workbook reader supporting `.xlsx`, `.xlsm`, `.xlsb`, `.xls`, and `.ods`.
pub struct WorkbookReader {
    backend: ReaderBackend,
}

impl WorkbookReader {
    /// Opens a spreadsheet file from disk with automatic format detection.
    pub fn open_path(path: &Path) -> Result<Self, XlsxError> {
        let sheets = open_workbook_auto(path).map_err(map_calamine_err)?;
        Ok(Self {
            backend: ReaderBackend::File(sheets),
        })
    }

    /// Opens a spreadsheet from an in-memory byte buffer with automatic format detection.
    pub fn open_bytes(bytes: Vec<u8>) -> Result<Self, XlsxError> {
        let cursor = Cursor::new(bytes);
        let sheets = open_workbook_auto_from_rs(cursor).map_err(map_calamine_err)?;
        Ok(Self {
            backend: ReaderBackend::Memory(sheets),
        })
    }

    /// Returns the detected container format (`"xlsx"`, `"xls"`, `"xlsb"`, or `"ods"`).
    pub fn format(&self) -> &'static str {
        match &self.backend {
            ReaderBackend::File(s) => sheets_format(s),
            ReaderBackend::Memory(s) => sheets_format(s),
        }
    }

    /// Returns worksheet names in tab order.
    pub fn sheet_names(&self) -> Vec<String> {
        match &self.backend {
            ReaderBackend::File(s) => s.sheet_names(),
            ReaderBackend::Memory(s) => s.sheet_names(),
        }
    }

    /// Returns workbook and per-sheet structural metadata.
    pub fn workbook_meta(&mut self) -> Result<WorkbookMeta, XlsxError> {
        match &mut self.backend {
            ReaderBackend::File(s) => collect_workbook_meta(s),
            ReaderBackend::Memory(s) => collect_workbook_meta(s),
        }
    }

    /// Reads rows from a worksheet according to [`ReadOptions`].
    pub fn read_sheet(
        &mut self,
        sheet_name: &str,
        opts: &ReadOptions,
    ) -> Result<Vec<Vec<CellValue>>, XlsxError> {
        let range = self.raw_range(sheet_name)?;
        let Some((_, _)) = range.start() else {
            return Ok(Vec::new());
        };
        let Some((end_row, end_col)) = range.end() else {
            return Ok(Vec::new());
        };

        if opts.offset > end_row {
            return Ok(Vec::new());
        }

        let max_row = match opts.limit {
            Some(0) => return Ok(Vec::new()),
            Some(limit) => opts.offset.saturating_add(limit - 1).min(end_row),
            None => end_row,
        };

        let mut rows = Vec::new();
        for row_idx in opts.offset..=max_row {
            let mut row = Vec::with_capacity((end_col + 1) as usize);
            let mut has_value = false;

            for col_idx in 0..=end_col {
                let val = range
                    .get_value((row_idx, col_idx))
                    .map(data_to_cell_value)
                    .unwrap_or(CellValue::Empty);
                if !val.is_empty() {
                    has_value = true;
                }
                row.push(val);
            }

            if opts.skip_empty_rows && !has_value {
                continue;
            }

            if opts.trim_trailing_empty {
                while row.last().is_some_and(CellValue::is_empty) {
                    row.pop();
                }
            }

            rows.push(row);
        }

        Ok(rows)
    }

    /// Reads an exact rectangular cell range (`start..=end`).
    pub fn read_range(
        &mut self,
        sheet_name: &str,
        target: RangeRef,
    ) -> Result<Vec<Vec<CellValue>>, XlsxError> {
        let range = self.raw_range(sheet_name)?;
        let mut rows = Vec::with_capacity(target.row_count() as usize);

        for r in target.start.row..=target.end.row {
            let mut row = Vec::with_capacity(target.col_count() as usize);
            for c in target.start.col..=target.end.col {
                let val = range
                    .get_value((r, c))
                    .map(data_to_cell_value)
                    .unwrap_or(CellValue::Empty);
                row.push(val);
            }
            rows.push(row);
        }

        Ok(rows)
    }

    /// Reads a single cell value at `(row, col)`.
    pub fn read_cell(&mut self, sheet_name: &str, addr: CellAddress) -> Result<CellValue, XlsxError> {
        let range = self.raw_range(sheet_name)?;
        Ok(range
            .get_value((addr.row, addr.col))
            .map(data_to_cell_value)
            .unwrap_or(CellValue::Empty))
    }

    /// Converts worksheet rows into JSON objects keyed by `header_row`.
    pub fn read_as_objects(
        &mut self,
        sheet_name: &str,
        header_row: u32,
        skip_empty_rows: bool,
    ) -> Result<Vec<serde_json::Map<String, serde_json::Value>>, XlsxError> {
        let range = self.raw_range(sheet_name)?;
        let Some((end_row, end_col)) = range.end() else {
            return Ok(Vec::new());
        };
        if header_row >= end_row {
            return Ok(Vec::new());
        }

        let mut headers = Vec::with_capacity((end_col + 1) as usize);
        for col_idx in 0..=end_col {
            let raw = range
                .get_value((header_row, col_idx))
                .map(data_to_cell_value)
                .unwrap_or(CellValue::Empty)
                .to_string();
            let header = if raw.trim().is_empty() {
                format!("col_{}", col_idx + 1)
            } else {
                raw
            };
            headers.push(header);
        }

        let mut result = Vec::new();
        for row_idx in (header_row + 1)..=end_row {
            let mut obj = serde_json::Map::new();
            let mut has_value = false;

            for (col_idx, key) in headers.iter().enumerate() {
                let val = range
                    .get_value((row_idx, col_idx as u32))
                    .map(data_to_cell_value)
                    .unwrap_or(CellValue::Empty);
                if !val.is_empty() {
                    has_value = true;
                }
                obj.insert(key.clone(), val.to_json());
            }

            if skip_empty_rows && !has_value {
                continue;
            }
            result.push(obj);
        }

        Ok(result)
    }

    /// Returns all non-empty formulas on the specified worksheet.
    pub fn read_formulas(&mut self, sheet_name: &str) -> Result<Vec<FormulaCell>, XlsxError> {
        let range = match &mut self.backend {
            ReaderBackend::File(s) => s.worksheet_formula(sheet_name).map_err(map_calamine_err)?,
            ReaderBackend::Memory(s) => s.worksheet_formula(sheet_name).map_err(map_calamine_err)?,
        };

        let (start_row, start_col) = range.start().unwrap_or((0, 0));
        let mut formulas = Vec::new();

        for (rel_r, rel_c, expr) in range.used_cells() {
            if expr.is_empty() {
                continue;
            }
            let abs_r = start_row + rel_r as u32;
            let abs_c = start_col + rel_c as u32;
            let a1 = CellAddress::new(abs_r, abs_c)?.to_a1();
            formulas.push(FormulaCell {
                row: abs_r,
                col: abs_c,
                a1,
                formula: expr.clone(),
            });
        }

        Ok(formulas)
    }

    /// Returns merged cell regions on the specified worksheet.
    pub fn merged_cells(&mut self, sheet_name: &str) -> Result<Vec<MergedRange>, XlsxError> {
        let dims = match &mut self.backend {
            ReaderBackend::File(s) => collect_merged_cells(s, sheet_name)?,
            ReaderBackend::Memory(s) => collect_merged_cells(s, sheet_name)?,
        };

        dims.into_iter()
            .map(|d| {
                let start = CellAddress::new(d.start.0, d.start.1)?;
                let end = CellAddress::new(d.end.0, d.end.1)?;
                Ok(MergedRange {
                    start_row: start.row,
                    start_col: start.col,
                    end_row: end.row,
                    end_col: end.col,
                    a1: RangeRef::from_coords(start, end).to_a1(),
                })
            })
            .collect()
    }

    /// Returns defined names (named ranges and constants) in the workbook.
    pub fn defined_names(&self) -> Vec<DefinedNameInfo> {
        let pairs = match &self.backend {
            ReaderBackend::File(s) => s.defined_names(),
            ReaderBackend::Memory(s) => s.defined_names(),
        };
        pairs
            .iter()
            .map(|(name, formula)| DefinedNameInfo {
                name: name.clone(),
                formula: formula.clone(),
            })
            .collect()
    }

    /// Serializes a worksheet to RFC-4180 CSV using the specified delimiter.
    pub fn to_csv(&mut self, sheet_name: &str, delimiter: char) -> Result<String, XlsxError> {
        let rows = self.read_sheet(
            sheet_name,
            &ReadOptions {
                trim_trailing_empty: false,
                ..Default::default()
            },
        )?;

        let mut out = String::new();
        for (i, row) in rows.iter().enumerate() {
            if i > 0 {
                out.push('\n');
            }
            for (j, cell) in row.iter().enumerate() {
                if j > 0 {
                    out.push(delimiter);
                }
                let text = cell.to_string();
                escape_csv_field(&text, delimiter, &mut out);
            }
        }
        Ok(out)
    }

    fn raw_range(&mut self, sheet_name: &str) -> Result<Range<Data>, XlsxError> {
        match &mut self.backend {
            ReaderBackend::File(s) => s.worksheet_range(sheet_name).map_err(map_calamine_err),
            ReaderBackend::Memory(s) => s.worksheet_range(sheet_name).map_err(map_calamine_err),
        }
    }
}

fn sheets_format<RS>(sheets: &Sheets<RS>) -> &'static str {
    match sheets {
        Sheets::Xlsx(_) => "xlsx",
        Sheets::Xls(_) => "xls",
        Sheets::Xlsb(_) => "xlsb",
        Sheets::Ods(_) => "ods",
    }
}

fn collect_workbook_meta<RS: Read + Seek>(sheets: &mut Sheets<RS>) -> Result<WorkbookMeta, XlsxError> {
    let format = sheets_format(sheets).to_string();
    let meta_list: Vec<_> = sheets
        .sheets_metadata()
        .iter()
        .map(|s| (s.name.clone(), s.visible))
        .collect();

    let mut sheet_metas = Vec::with_capacity(meta_list.len());
    for (idx, (name, visible)) in meta_list.into_iter().enumerate() {
        let (row_count, col_count) = match sheets.worksheet_range(&name) {
            Ok(range) => match range.end() {
                Some((end_r, end_c)) => (end_r + 1, end_c + 1),
                None => (0, 0),
            },
            Err(_) => (0, 0),
        };

        sheet_metas.push(SheetMeta {
            name,
            index: idx as u32,
            visibility: map_visibility(visible),
            row_count,
            col_count,
        });
    }

    Ok(WorkbookMeta {
        format,
        sheet_count: sheet_metas.len() as u32,
        sheets: sheet_metas,
    })
}

fn collect_merged_cells<RS: Read + Seek>(
    sheets: &mut Sheets<RS>,
    sheet_name: &str,
) -> Result<Vec<Dimensions>, XlsxError> {
    match sheets {
        Sheets::Xlsx(wb) => Xlsx::merge_cells_by_sheet_name(wb, sheet_name)
            .map_err(|e| XlsxError::Format(e.to_string())),
        Sheets::Xls(wb) => Xls::merge_cells_by_sheet_name(wb, sheet_name)
            .map_err(|e| XlsxError::Format(e.to_string())),
        Sheets::Xlsb(wb) => Xlsb::merge_cells_by_sheet_name(wb, sheet_name)
            .map_err(|e| XlsxError::Format(e.to_string())),
        Sheets::Ods(wb) => {
            if Ods::sheet_names(wb).iter().any(|n| n == sheet_name) {
                Ok(Vec::new())
            } else {
                Err(XlsxError::InvalidArgument(format!(
                    "worksheet '{sheet_name}' not found"
                )))
            }
        }
    }
}

fn map_visibility(v: SheetVisible) -> SheetVisibility {
    match v {
        SheetVisible::Visible => SheetVisibility::Visible,
        SheetVisible::Hidden => SheetVisibility::Hidden,
        SheetVisible::VeryHidden => SheetVisibility::VeryHidden,
    }
}

fn data_to_cell_value(data: &Data) -> CellValue {
    match data {
        Data::Empty => CellValue::Empty,
        Data::Int(v) => CellValue::Number(*v as f64),
        Data::Float(v) => CellValue::from(*v),
        Data::String(s) => CellValue::String(s.clone()),
        Data::Bool(b) => CellValue::Bool(*b),
        Data::DateTime(dt) => match dt.as_datetime() {
            Some(naive) => CellValue::DateTime(naive.to_string().replacen(' ', "T", 1)),
            None => CellValue::Number(dt.as_f64()),
        },
        Data::DateTimeIso(s) | Data::DurationIso(s) => CellValue::DateTime(s.clone()),
        Data::Error(err) => CellValue::Error(err.to_string()),
    }
}

fn escape_csv_field(field: &str, delimiter: char, out: &mut String) {
    let needs_quotes =
        field.contains(delimiter) || field.contains('"') || field.contains('\n') || field.contains('\r');
    if !needs_quotes {
        out.push_str(field);
        return;
    }
    out.push('"');
    for ch in field.chars() {
        if ch == '"' {
            out.push_str("\"\"");
        } else {
            out.push(ch);
        }
    }
    out.push('"');
}

fn map_calamine_err(err: calamine::Error) -> XlsxError {
    match err {
        calamine::Error::Io(io_err) => XlsxError::Io(io_err),
        other => XlsxError::Format(other.to_string()),
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn rejects_invalid_bytes() {
        let res = WorkbookReader::open_bytes(b"not a spreadsheet".to_vec());
        assert!(res.is_err());
    }

    #[test]
    fn csv_escaping_handles_quotes_and_commas() {
        let mut out = String::new();
        escape_csv_field("hello, \"world\"", ',', &mut out);
        assert_eq!(out, "\"hello, \"\"world\"\"\"");
    }

    #[cfg(feature = "write")]
    #[test]
    fn reads_generated_xlsx_roundtrip() {
        let mut wb = rust_xlsxwriter::Workbook::new();
        let ws = wb.add_worksheet();
        ws.set_name("Sales").unwrap();
        ws.write_string(0, 0, "Item").unwrap();
        ws.write_string(0, 1, "Price").unwrap();
        ws.write_string(0, 2, "InStock").unwrap();
        ws.write_string(1, 0, "Widget").unwrap();
        ws.write_number(1, 1, 19.5).unwrap();
        ws.write_boolean(1, 2, true).unwrap();
        ws.write_formula(2, 1, "=B2*2").unwrap();
        ws.merge_range(3, 0, 3, 2, "Footer", &rust_xlsxwriter::Format::new())
            .unwrap();
        let bytes = wb.save_to_buffer().unwrap();

        let mut reader = WorkbookReader::open_bytes(bytes).unwrap();
        assert_eq!(reader.format(), "xlsx");
        assert_eq!(reader.sheet_names(), vec!["Sales"]);

        let meta = reader.workbook_meta().unwrap();
        assert_eq!(meta.sheet_count, 1);
        assert_eq!(meta.sheets[0].row_count, 4);
        assert_eq!(meta.sheets[0].col_count, 3);

        let objects = reader.read_as_objects("Sales", 0, true).unwrap();
        assert_eq!(objects[0]["Item"], serde_json::json!("Widget"));
        assert_eq!(objects[0]["Price"], serde_json::json!(19.5));
        assert_eq!(objects[0]["InStock"], serde_json::json!(true));

        let formulas = reader.read_formulas("Sales").unwrap();
        assert_eq!(formulas.len(), 1);
        assert_eq!(formulas[0].a1, "B3");
        assert_eq!(formulas[0].formula, "B2*2");

        let merges = reader.merged_cells("Sales").unwrap();
        assert_eq!(merges.len(), 1);
        assert_eq!(merges[0].a1, "A4:C4");

        let csv = reader.to_csv("Sales", ',').unwrap();
        assert!(csv.starts_with("Item,Price,InStock\nWidget,19.5,true"));
    }
}