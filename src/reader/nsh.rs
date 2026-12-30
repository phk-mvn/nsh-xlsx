use nsh_core::prelude::*;

use crate::address::{CellAddress, RangeRef};
use crate::error::XlsxError;
use crate::fs_guard::authorize_path;
use crate::reader::{DefinedNameInfo, FormulaCell, ReadOptions, WorkbookReader};
use crate::types::{CellValue, MergedRange, WorkbookMeta};

/// Options passed from JS/TS when reading worksheet rows.
#[derive(Debug, Clone, Default, JsObject)]
pub struct ReadOptionsJs {
    /// Zero-based starting row index.
    pub offset: Option<u32>,
    /// Maximum number of rows to read.
    pub limit: Option<u32>,
    /// Skip rows where every cell is empty.
    pub skip_empty_rows: Option<bool>,
    /// Trim trailing empty cells at the end of each row.
    pub trim_trailing_empty: Option<bool>,
}

impl From<ReadOptionsJs> for ReadOptions {
    fn from(js: ReadOptionsJs) -> Self {
        Self {
            offset: js.offset.unwrap_or(0),
            limit: js.limit,
            skip_empty_rows: js.skip_empty_rows.unwrap_or(false),
            trim_trailing_empty: js.trim_trailing_empty.unwrap_or(true),
        }
    }
}

/// High-performance workbook reader supporting `.xlsx`, `.xlsm`, `.xlsb`, `.xls`, and `.ods`.
#[class]
pub struct XlsxReader {
    inner: WorkbookReader,
}

#[class]
impl XlsxReader {
    /// Opens a spreadsheet file from disk (requires `capabilities.fs.read`).
    pub fn open(path: String, sys: System) -> Result<Self, JsError> {
        let resolved = authorize_path(&sys, &path, false)?;
        let inner = WorkbookReader::open_path(&resolved)?;
        Ok(Self { inner })
    }

    /// Opens a spreadsheet from an in-memory `Uint8Array` (works on all platforms including Web).
    pub fn open_bytes(bytes: Vec<u8>) -> Result<Self, JsError> {
        let inner = WorkbookReader::open_bytes(bytes)?;
        Ok(Self { inner })
    }

    /// Returns the detected container format (`"xlsx"`, `"xls"`, `"xlsb"`, or `"ods"`).
    pub fn format(&self) -> String {
        self.inner.format().to_string()
    }

    /// Returns worksheet tab names in workbook order.
    pub fn sheet_names(&self) -> Vec<String> {
        self.inner.sheet_names()
    }

    /// Returns workbook and per-sheet structural metadata.
    pub fn meta(&mut self) -> Result<WorkbookMeta, JsError> {
        Ok(self.inner.workbook_meta()?)
    }

    /// Reads worksheet rows as a 2D array of JSON primitives.
    pub fn read_sheet(
        &mut self,
        sheet_name: Option<String>,
        options: Option<ReadOptionsJs>,
    ) -> Result<Vec<Vec<nsh_core::JsonValue>>, JsError> {
        let name = resolve_sheet_name(&self.inner, sheet_name)?;
        let opts = options.map(ReadOptions::from).unwrap_or_default();
        let rows = self.inner.read_sheet(&name, &opts)?;
        rows_to_js(rows)
    }

    /// Reads an A1 range (e.g. `"A1:D20"`) as a 2D array of JSON primitives.
    pub fn read_range(
        &mut self,
        sheet_name: Option<String>,
        range: String,
    ) -> Result<Vec<Vec<nsh_core::JsonValue>>, JsError> {
        let name = resolve_sheet_name(&self.inner, sheet_name)?;
        let parsed = RangeRef::parse(&range)?;
        let rows = self.inner.read_range(&name, parsed)?;
        rows_to_js(rows)
    }

    /// Reads a single cell value by A1 coordinate (e.g. `"B4"`).
    pub fn read_cell(
        &mut self,
        sheet_name: Option<String>,
        cell: String,
    ) -> Result<nsh_core::JsonValue, JsError> {
        let name = resolve_sheet_name(&self.inner, sheet_name)?;
        let addr = CellAddress::parse(&cell)?;
        let val = self.inner.read_cell(&name, addr)?;
        cell_to_js(&val)
    }

    /// Converts worksheet rows into objects keyed by `headerRow` (defaults to `0`).
    pub fn read_as_objects(
        &mut self,
        sheet_name: Option<String>,
        header_row: Option<u32>,
        skip_empty_rows: Option<bool>,
    ) -> Result<Vec<nsh_core::JsonValue>, JsError> {
        let name = resolve_sheet_name(&self.inner, sheet_name)?;
        let objs = self.inner.read_as_objects(
            &name,
            header_row.unwrap_or(0),
            skip_empty_rows.unwrap_or(true),
        )?;
        objs.into_iter()
            .map(|map| {
                serde_json::from_value(serde_json::Value::Object(map))
                    .map_err(|e| XlsxError::Format(e.to_string()).into())
            })
            .collect()
    }

    /// Returns all non-empty formulas on the specified worksheet.
    pub fn read_formulas(&mut self, sheet_name: Option<String>) -> Result<Vec<FormulaCell>, JsError> {
        let name = resolve_sheet_name(&self.inner, sheet_name)?;
        Ok(self.inner.read_formulas(&name)?)
    }

    /// Returns merged cell regions on the specified worksheet.
    pub fn merged_cells(&mut self, sheet_name: Option<String>) -> Result<Vec<MergedRange>, JsError> {
        let name = resolve_sheet_name(&self.inner, sheet_name)?;
        Ok(self.inner.merged_cells(&name)?)
    }

    /// Returns workbook-level defined names and named ranges.
    pub fn defined_names(&self) -> Vec<DefinedNameInfo> {
        self.inner.defined_names()
    }

    /// Exports the specified worksheet as an RFC-4180 CSV string.
    pub fn to_csv(
        &mut self,
        sheet_name: Option<String>,
        delimiter: Option<String>,
    ) -> Result<String, JsError> {
        let name = resolve_sheet_name(&self.inner, sheet_name)?;
        let delim = parse_delimiter(delimiter)?;
        Ok(self.inner.to_csv(&name, delim)?)
    }
}

pub(crate) fn resolve_sheet_name(
    reader: &WorkbookReader,
    sheet_name: Option<String>,
) -> Result<String, XlsxError> {
    match sheet_name {
        Some(name) => Ok(name),
        None => reader
            .sheet_names()
            .into_iter()
            .next()
            .ok_or_else(|| XlsxError::Format("workbook contains no worksheets".into())),
    }
}

pub(crate) fn parse_delimiter(delimiter: Option<String>) -> Result<char, XlsxError> {
    match delimiter {
        None => Ok(','),
        Some(s) => {
            let mut chars = s.chars();
            match (chars.next(), chars.next()) {
                (Some(c), None) => Ok(c),
                _ => Err(XlsxError::InvalidArgument(
                    "CSV delimiter must be a single character".into(),
                )),
            }
        }
    }
}

fn cell_to_js(cell: &CellValue) -> Result<nsh_core::JsonValue, JsError> {
    serde_json::from_value(cell.to_json()).map_err(|e| XlsxError::Format(e.to_string()).into())
}

fn rows_to_js(rows: Vec<Vec<CellValue>>) -> Result<Vec<Vec<nsh_core::JsonValue>>, JsError> {
    rows.into_iter()
        .map(|row| row.iter().map(cell_to_js).collect())
        .collect()
}