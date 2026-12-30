use nsh_core::prelude::*;

use crate::address::{CellAddress, RangeRef};
use crate::error::XlsxError;
use crate::fs_guard::authorize_path;
use crate::types::{CellValue, SheetVisibility};
use crate::writer::advanced::{
    ChartOptions, ConditionalFormatOptions, DataValidationOptions, ImageOptions, PageSetupOptions,
    SparklineOptions, TableOptions,
};
use crate::style::CellStyle;
use crate::writer::{
    FromJsonOptions, WorkbookProperties, WorkbookWriter, WorksheetHandle, build_from_csv,
    build_from_json_objects,
};

/// Workbook builder exposed to Native Shell for generating `.xlsx` files from scratch.
#[class]
pub struct Workbook {
    inner: WorkbookWriter,
}

#[class]
impl Workbook {
    /// Creates an empty `.xlsx` workbook.
    pub fn new() -> Self {
        Self {
            inner: WorkbookWriter::new(),
        }
    }

    /// Adds a new worksheet with an optional tab name and returns its handle.
    pub fn add_sheet(&self, name: Option<String>) -> Result<Worksheet, JsError> {
        let handle = self.inner.add_sheet(name.as_deref())?;
        Ok(Worksheet { inner: handle })
    }

    /// Returns an existing worksheet handle by zero-based index.
    pub fn sheet_at(&self, index: u32) -> Result<Worksheet, JsError> {
        let handle = self.inner.sheet_at(index as usize)?;
        Ok(Worksheet { inner: handle })
    }

    /// Returns an existing worksheet handle by tab name.
    pub fn sheet_by_name(&self, name: String) -> Result<Worksheet, JsError> {
        let handle = self.inner.sheet_by_name(&name)?;
        Ok(Worksheet { inner: handle })
    }

    /// Returns worksheet tab names in workbook order.
    pub fn sheet_names(&self) -> Result<Vec<String>, JsError> {
        Ok(self.inner.sheet_names()?)
    }

    /// Sets workbook document properties (title, author, company, subject, comments).
    pub fn set_properties(&self, properties: WorkbookProperties) -> Result<(), JsError> {
        Ok(self.inner.set_properties(&properties)?)
    }

    /// Defines a workbook-level named range or constant formula.
    pub fn define_name(&self, name: String, formula: String) -> Result<(), JsError> {
        Ok(self.inner.define_name(&name, &formula)?)
    }

    /// Serializes the workbook into an in-memory `Uint8Array` (works on all platforms including Web).
    pub fn to_bytes(&self) -> Result<Vec<u8>, JsError> {
        Ok(self.inner.to_bytes()?)
    }

    /// Saves the workbook to disk (requires `capabilities.fs.write`).
    pub fn save(&self, path: String, sys: System) -> Result<(), JsError> {
        let resolved = authorize_path(&sys, &path, true)?;
        if let Some(parent) = resolved.parent() {
            std::fs::create_dir_all(parent).map_err(XlsxError::from)?;
        }
        Ok(self.inner.save_path(&resolved)?)
    }
}

/// Worksheet handle inside a [`Workbook`] for writing data, styles, formulas, and visuals.
#[class]
pub struct Worksheet {
    inner: WorksheetHandle,
}

#[class]
impl Worksheet {
    /// Returns the worksheet tab name.
    pub fn name(&self) -> Result<String, JsError> {
        Ok(self.inner.name()?)
    }

    /// Renames the worksheet tab.
    pub fn set_name(&self, name: String) -> Result<(), JsError> {
        Ok(self.inner.set_name(&name)?)
    }

    /// Writes a value at an A1 cell coordinate (e.g. `"B4"`).
    pub fn set_cell(
        &self,
        cell: String,
        value: nsh_core::JsonValue,
        style: Option<CellStyle>,
    ) -> Result<(), JsError> {
        let addr = CellAddress::parse(&cell)?;
        let cell_val = js_to_cell(value)?;
        Ok(self.inner.write_cell(addr, &cell_val, style.as_ref())?)
    }

    /// Writes a value at zero-based `(row, col)` coordinates.
    pub fn set_cell_at(
        &self,
        row: u32,
        col: u32,
        value: nsh_core::JsonValue,
        style: Option<CellStyle>,
    ) -> Result<(), JsError> {
        let addr = CellAddress::new(row, col)?;
        let cell_val = js_to_cell(value)?;
        Ok(self.inner.write_cell(addr, &cell_val, style.as_ref())?)
    }

    /// Writes an Excel formula at an A1 cell coordinate (e.g. `"B10"`).
    pub fn set_formula(
        &self,
        cell: String,
        formula: String,
        style: Option<CellStyle>,
    ) -> Result<(), JsError> {
        let addr = CellAddress::parse(&cell)?;
        Ok(self.inner.write_formula(addr, &formula, style.as_ref())?)
    }

    /// Writes an Excel formula at zero-based `(row, col)` coordinates.
    pub fn set_formula_at(
        &self,
        row: u32,
        col: u32,
        formula: String,
        style: Option<CellStyle>,
    ) -> Result<(), JsError> {
        let addr = CellAddress::new(row, col)?;
        Ok(self.inner.write_formula(addr, &formula, style.as_ref())?)
    }

    /// Writes an ISO-8601 date/time string (e.g. `"2026-12-30"` or `"2026-12-30T14:30:00"`).
    pub fn set_datetime(
        &self,
        cell: String,
        iso_datetime: String,
        style: Option<CellStyle>,
    ) -> Result<(), JsError> {
        let addr = CellAddress::parse(&cell)?;
        Ok(self
            .inner
            .write_datetime(addr, &iso_datetime, style.as_ref())?)
    }

    /// Writes a horizontal row of values starting at `row` (and optional `startCol`).
    pub fn write_row(
        &self,
        row: u32,
        values: Vec<nsh_core::JsonValue>,
        style: Option<CellStyle>,
        start_col: Option<u32>,
    ) -> Result<(), JsError> {
        let converted: Vec<CellValue> = values
            .into_iter()
            .map(js_to_cell)
            .collect::<Result<_, _>>()?;
        Ok(self.inner.write_row(
            row,
            start_col.unwrap_or(0),
            &converted,
            style.as_ref(),
        )?)
    }

    /// Writes a 2D array of values starting at `origin` (e.g. `"A1"`).
    pub fn write_matrix(
        &self,
        origin: String,
        rows: Vec<Vec<nsh_core::JsonValue>>,
        style: Option<CellStyle>,
    ) -> Result<(), JsError> {
        let addr = CellAddress::parse(&origin)?;
        let matrix: Vec<Vec<CellValue>> = rows
            .into_iter()
            .map(|r| r.into_iter().map(js_to_cell).collect::<Result<_, _>>())
            .collect::<Result<_, _>>()?;
        Ok(self.inner.write_matrix(addr, &matrix, style.as_ref())?)
    }

    /// Writes an array of JSON objects with a header row starting at `origin` (defaults to `"A1"`).
    pub fn write_objects(
        &self,
        rows: Vec<nsh_core::JsonValue>,
        origin: Option<String>,
        columns: Option<Vec<String>>,
        header_style: Option<CellStyle>,
    ) -> Result<(), JsError> {
        let addr = match origin {
            Some(ref r) => CellAddress::parse(r)?,
            None => CellAddress::new(0, 0)?,
        };
        let maps = js_rows_to_maps(rows)?;
        let cols: Vec<String> = match columns {
            Some(c) => c,
            None => {
                let mut inferred = Vec::new();
                for row in &maps {
                    for key in row.keys() {
                        if !inferred.contains(key) {
                            inferred.push(key.clone());
                        }
                    }
                }
                inferred
            }
        };
        if cols.is_empty() {
            return Ok(());
        }

        let header_vals: Vec<CellValue> = cols.iter().cloned().map(CellValue::String).collect();
        self.inner
            .write_row(addr.row, addr.col, &header_vals, header_style.as_ref())?;

        for (offset, row) in maps.iter().enumerate() {
            let vals: Vec<CellValue> = cols
                .iter()
                .map(|k| {
                    row.get(k)
                        .cloned()
                        .map(CellValue::from_json)
                        .unwrap_or(CellValue::Empty)
                })
                .collect();
            self.inner
                .write_row(addr.row + 1 + offset as u32, addr.col, &vals, None)?;
        }
        Ok(())
    }

    /// Writes a hyperlink at an A1 coordinate.
    pub fn write_url(
        &self,
        cell: String,
        url: String,
        text: Option<String>,
        style: Option<CellStyle>,
    ) -> Result<(), JsError> {
        let addr = CellAddress::parse(&cell)?;
        Ok(self
            .inner
            .write_url(addr, &url, text.as_deref(), style.as_ref())?)
    }

    /// Attaches a cell comment/note at an A1 coordinate.
    pub fn add_note(
        &self,
        cell: String,
        text: String,
        author: Option<String>,
    ) -> Result<(), JsError> {
        let addr = CellAddress::parse(&cell)?;
        Ok(self.inner.add_note(addr, &text, author.as_deref())?)
    }

    /// Sets zero-based column width in character units.
    pub fn set_column_width(&self, col: u32, width: f64) -> Result<(), JsError> {
        Ok(self.inner.set_column_width(col, width)?)
    }

    /// Sets zero-based row height in points.
    pub fn set_row_height(&self, row: u32, height: f64) -> Result<(), JsError> {
        Ok(self.inner.set_row_height(row, height)?)
    }

    /// Automatically fits column widths to cell contents.
    pub fn auto_fit(&self) -> Result<(), JsError> {
        Ok(self.inner.auto_fit()?)
    }

    /// Merges cells across `range` (e.g. `"A1:D1"`) and writes an optional value.
    pub fn merge_range(
        &self,
        range: String,
        value: Option<nsh_core::JsonValue>,
        style: Option<CellStyle>,
    ) -> Result<(), JsError> {
        let parsed = RangeRef::parse(&range)?;
        let cell_val = match value {
            Some(v) => js_to_cell(v)?,
            None => CellValue::Empty,
        };
        Ok(self
            .inner
            .merge_range(parsed, &cell_val, style.as_ref())?)
    }

    /// Freezes rows above `row` and columns to the left of `col`.
    pub fn freeze_panes(&self, row: u32, col: u32) -> Result<(), JsError> {
        Ok(self.inner.freeze_panes(row, col)?)
    }

    /// Enables an Excel AutoFilter over `range` (e.g. `"A1:D50"`).
    pub fn set_autofilter(&self, range: String) -> Result<(), JsError> {
        let parsed = RangeRef::parse(&range)?;
        Ok(self.inner.set_autofilter(parsed)?)
    }

    /// Groups rows `startRow..=endRow` as a collapsible outline.
    pub fn group_rows(&self, start_row: u32, end_row: u32) -> Result<(), JsError> {
        Ok(self.inner.group_rows(start_row, end_row)?)
    }

    /// Groups columns `startCol..=endCol` as a collapsible outline.
    pub fn group_columns(&self, start_col: u32, end_col: u32) -> Result<(), JsError> {
        Ok(self.inner.group_columns(start_col, end_col)?)
    }

    /// Sets the worksheet tab color (`"#RRGGBB"` or named color).
    pub fn set_tab_color(&self, color: String) -> Result<(), JsError> {
        Ok(self.inner.set_tab_color(&color)?)
    }

    /// Sets worksheet zoom percentage (`10..=400`).
    pub fn set_zoom(&self, zoom: u16) -> Result<(), JsError> {
        Ok(self.inner.set_zoom(zoom)?)
    }

    /// Shows or hides screen gridlines.
    pub fn set_gridlines(&self, visible: bool) -> Result<(), JsError> {
        Ok(self.inner.set_gridlines(visible)?)
    }

    /// Sets worksheet visibility state (`"visible"`, `"hidden"`, `"veryHidden"`).
    pub fn set_visibility(&self, visibility: SheetVisibility) -> Result<(), JsError> {
        Ok(self.inner.set_visibility(visibility)?)
    }

    /// Protects the worksheet with an optional password.
    pub fn protect(&self, password: Option<String>) -> Result<(), JsError> {
        Ok(self.inner.protect(password.as_deref())?)
    }

    /// Adds a formatted Excel Table over `range` (e.g. `"A1:E20"`).
    pub fn add_table(&self, range: String, options: Option<TableOptions>) -> Result<(), JsError> {
        let parsed = RangeRef::parse(&range)?;
        Ok(self
            .inner
            .add_table(parsed, &options.unwrap_or_default())?)
    }

    /// Adds a conditional formatting rule over `range`.
    pub fn add_conditional_format(
        &self,
        range: String,
        options: ConditionalFormatOptions,
    ) -> Result<(), JsError> {
        let parsed = RangeRef::parse(&range)?;
        Ok(self.inner.add_conditional_format(parsed, &options)?)
    }

    /// Adds a data validation rule over `range`.
    pub fn add_data_validation(
        &self,
        range: String,
        options: DataValidationOptions,
    ) -> Result<(), JsError> {
        let parsed = RangeRef::parse(&range)?;
        Ok(self.inner.add_data_validation(parsed, &options)?)
    }

    /// Inserts a chart anchored at `anchor` (e.g. `"F2"`).
    pub fn add_chart(&self, anchor: String, options: ChartOptions) -> Result<(), JsError> {
        let addr = CellAddress::parse(&anchor)?;
        Ok(self.inner.add_chart(addr, &options)?)
    }

    /// Inserts an image from a `Uint8Array` (PNG, JPEG, GIF) anchored at `anchor`.
    pub fn insert_image(
        &self,
        anchor: String,
        bytes: Vec<u8>,
        options: Option<ImageOptions>,
    ) -> Result<(), JsError> {
        let addr = CellAddress::parse(&anchor)?;
        Ok(self.inner.insert_image(addr, &bytes, options.as_ref())?)
    }

    /// Adds a sparkline inside `target` cell (e.g. `"G2"`).
    pub fn add_sparkline(
        &self,
        target: String,
        options: SparklineOptions,
    ) -> Result<(), JsError> {
        let addr = CellAddress::parse(&target)?;
        Ok(self.inner.add_sparkline(addr, &options)?)
    }

    /// Configures worksheet print layout, margins, headers, and footers.
    pub fn set_page_setup(&self, options: PageSetupOptions) -> Result<(), JsError> {
        Ok(self.inner.set_page_setup(&options)?)
    }
}

pub(crate) fn js_to_cell(value: nsh_core::JsonValue) -> Result<CellValue, XlsxError> {
    let json = serde_json::to_value(value).map_err(|e| XlsxError::Format(e.to_string()))?;
    Ok(CellValue::from_json(json))
}

pub(crate) fn js_rows_to_maps(
    rows: Vec<nsh_core::JsonValue>,
) -> Result<Vec<serde_json::Map<String, serde_json::Value>>, XlsxError> {
    rows.into_iter()
        .map(|item| {
            let val = serde_json::to_value(item).map_err(|e| XlsxError::Format(e.to_string()))?;
            match val {
                serde_json::Value::Object(map) => Ok(map),
                _ => Err(XlsxError::InvalidArgument(
                    "each row item must be a JSON object".into(),
                )),
            }
        })
        .collect()
}

pub(crate) fn build_json_bytes_from_js(
    rows: Vec<nsh_core::JsonValue>,
    options: Option<FromJsonOptions>,
) -> Result<Vec<u8>, XlsxError> {
    let maps = js_rows_to_maps(rows)?;
    build_from_json_objects(&maps, &options.unwrap_or_default())
}

pub(crate) fn save_bytes_to_path(
    sys: &System,
    path: &str,
    bytes: &[u8],
) -> Result<(), XlsxError> {
    let resolved = authorize_path(sys, path, true)?;
    if let Some(parent) = resolved.parent() {
        std::fs::create_dir_all(parent)?;
    }
    std::fs::write(resolved, bytes)?;
    Ok(())
}

pub(crate) fn build_csv_bytes_from_js(
    csv: &str,
    delimiter: Option<String>,
    sheet_name: Option<String>,
    auto_fit: Option<bool>,
) -> Result<Vec<u8>, XlsxError> {
    let delim = match delimiter {
        None => ',',
        Some(s) => {
            let mut chars = s.chars();
            match (chars.next(), chars.next()) {
                (Some(c), None) => c,
                _ => {
                    return Err(XlsxError::InvalidArgument(
                        "CSV delimiter must be a single character".into(),
                    ));
                }
            }
        }
    };
    build_from_csv(csv, delim, sheet_name.as_deref(), auto_fit.unwrap_or(true))
}