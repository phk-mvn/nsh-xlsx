use nsh_core::prelude::*;

use crate::address::CellAddress;
use crate::editor::WorkbookEditor;
use crate::editor::template::TemplateOptions;
use crate::error::XlsxError;
use crate::fs_guard::authorize_path;
use crate::types::CellValue;
use crate::style::CellStyle;

/// Options passed from JS/TS when rendering an `.xlsx` template.
#[derive(Debug, Clone, Default, JsObject)]
pub struct TemplateOptionsJs {
    /// Replaces unresolved `{{placeholders}}` with empty strings when `true` (defaults to `true`).
    pub clear_missing: Option<bool>,
    /// Removes template loop rows when their target array is empty (defaults to `true`).
    pub remove_empty_loops: Option<bool>,
}

impl From<TemplateOptionsJs> for TemplateOptions {
    fn from(js: TemplateOptionsJs) -> Self {
        Self {
            clear_missing: js.clear_missing.unwrap_or(true),
            remove_empty_loops: js.remove_empty_loops.unwrap_or(true),
        }
    }
}

/// Existing `.xlsx` / `.xlsm` workbook editor exposed to Native Shell.
#[class]
pub struct XlsxEditor {
    inner: WorkbookEditor,
}

#[class]
impl XlsxEditor {
    /// Opens an existing `.xlsx` / `.xlsm` file from disk (requires `capabilities.fs.read`).
    pub fn open(path: String, sys: System) -> Result<Self, JsError> {
        let resolved = authorize_path(&sys, &path, false)?;
        let inner = WorkbookEditor::open_path(&resolved)?;
        Ok(Self { inner })
    }

    /// Opens an existing `.xlsx` / `.xlsm` workbook from an in-memory `Uint8Array`.
    pub fn open_bytes(bytes: Vec<u8>) -> Result<Self, JsError> {
        let inner = WorkbookEditor::open_bytes(bytes)?;
        Ok(Self { inner })
    }

    /// Returns worksheet tab names in workbook order.
    pub fn sheet_names(&self) -> Vec<String> {
        self.inner.sheet_names()
    }

    /// Adds a new empty worksheet tab.
    pub fn add_sheet(&mut self, name: String) -> Result<(), JsError> {
        Ok(self.inner.add_sheet(&name)?)
    }

    /// Clones an existing worksheet under a new tab name.
    pub fn clone_sheet(&mut self, source_name: String, new_name: String) -> Result<(), JsError> {
        Ok(self.inner.clone_sheet(&source_name, &new_name)?)
    }

    /// Renames an existing worksheet tab.
    pub fn rename_sheet(&mut self, old_name: String, new_name: String) -> Result<(), JsError> {
        Ok(self.inner.rename_sheet(&old_name, &new_name)?)
    }

    /// Removes a worksheet tab by name.
    pub fn remove_sheet(&mut self, name: String) -> Result<(), JsError> {
        Ok(self.inner.remove_sheet(&name)?)
    }

    /// Reads the raw cell value at an A1 coordinate (e.g. `"B4"`).
    pub fn get_cell(&self, sheet_name: String, cell: String) -> Result<nsh_core::JsonValue, JsError> {
        let addr = CellAddress::parse(&cell)?;
        let val = self.inner.get_cell(&sheet_name, addr)?;
        cell_to_js(&val)
    }

    /// Reads the formula expression at an A1 coordinate, or `null` if none.
    pub fn get_formula(&self, sheet_name: String, cell: String) -> Result<Option<String>, JsError> {
        let addr = CellAddress::parse(&cell)?;
        Ok(self.inner.get_formula(&sheet_name, addr)?)
    }

    /// Sets a cell value at an A1 coordinate while preserving existing formatting.
    pub fn set_cell(
        &mut self,
        sheet_name: String,
        cell: String,
        value: nsh_core::JsonValue,
    ) -> Result<(), JsError> {
        let addr = CellAddress::parse(&cell)?;
        let val = js_to_cell(value)?;
        Ok(self.inner.set_cell(&sheet_name, addr, &val)?)
    }

    /// Sets a cell value at zero-based `(row, col)` coordinates while preserving formatting.
    pub fn set_cell_at(
        &mut self,
        sheet_name: String,
        row: u32,
        col: u32,
        value: nsh_core::JsonValue,
    ) -> Result<(), JsError> {
        let addr = CellAddress::new(row, col)?;
        let val = js_to_cell(value)?;
        Ok(self.inner.set_cell(&sheet_name, addr, &val)?)
    }

    /// Sets a formula expression at an A1 coordinate while preserving formatting.
    pub fn set_formula(
        &mut self,
        sheet_name: String,
        cell: String,
        formula: String,
    ) -> Result<(), JsError> {
        let addr = CellAddress::parse(&cell)?;
        Ok(self.inner.set_formula(&sheet_name, addr, &formula)?)
    }

    /// Clears value and formula at an A1 coordinate while keeping formatting intact.
    pub fn clear_cell(&mut self, sheet_name: String, cell: String) -> Result<(), JsError> {
        let addr = CellAddress::parse(&cell)?;
        Ok(self.inner.clear_cell(&sheet_name, addr)?)
    }

    /// Patches cell styling at an A1 coordinate without overwriting unspecified attributes.
    pub fn patch_style(
        &mut self,
        sheet_name: String,
        cell: String,
        style: CellStyle,
    ) -> Result<(), JsError> {
        let addr = CellAddress::parse(&cell)?;
        Ok(self.inner.patch_style(&sheet_name, addr, &style)?)
    }

    /// Inserts `count` blank rows at zero-based `rowIndex`, shifting rows below downward.
    pub fn insert_rows(
        &mut self,
        sheet_name: String,
        row_index: u32,
        count: u32,
    ) -> Result<(), JsError> {
        Ok(self.inner.insert_rows(&sheet_name, row_index, count)?)
    }

    /// Removes `count` rows starting at zero-based `rowIndex`.
    pub fn remove_rows(
        &mut self,
        sheet_name: String,
        row_index: u32,
        count: u32,
    ) -> Result<(), JsError> {
        Ok(self.inner.remove_rows(&sheet_name, row_index, count)?)
    }

    /// Inserts `count` blank columns at zero-based `colIndex`.
    pub fn insert_columns(
        &mut self,
        sheet_name: String,
        col_index: u32,
        count: u32,
    ) -> Result<(), JsError> {
        Ok(self.inner.insert_columns(&sheet_name, col_index, count)?)
    }

    /// Removes `count` columns starting at zero-based `colIndex`.
    pub fn remove_columns(
        &mut self,
        sheet_name: String,
        col_index: u32,
        count: u32,
    ) -> Result<(), JsError> {
        Ok(self.inner.remove_columns(&sheet_name, col_index, count)?)
    }

    /// Copies values, formulas, styles, and row height from `fromRow` to `toRow` (0-based).
    pub fn copy_row(
        &mut self,
        sheet_name: String,
        from_row: u32,
        to_row: u32,
    ) -> Result<(), JsError> {
        Ok(self.inner.copy_row(&sheet_name, from_row, to_row)?)
    }

    /// Sets zero-based column width in character units.
    pub fn set_column_width(
        &mut self,
        sheet_name: String,
        col: u32,
        width: f64,
    ) -> Result<(), JsError> {
        Ok(self.inner.set_column_width(&sheet_name, col, width)?)
    }

    /// Sets zero-based row height in points.
    pub fn set_row_height(
        &mut self,
        sheet_name: String,
        row: u32,
        height: f64,
    ) -> Result<(), JsError> {
        Ok(self.inner.set_row_height(&sheet_name, row, height)?)
    }

    /// Lists all unique `{{placeholder}}` tags found across the workbook.
    pub fn inspect_placeholders(&self) -> Vec<String> {
        self.inner.inspect_template_placeholders()
    }

    /// Renders `{{placeholders}}` and `{{#array.field}}` table loops using `data`.
    pub fn render_template(
        &mut self,
        data: nsh_core::JsonValue,
        options: Option<TemplateOptionsJs>,
    ) -> Result<(), JsError> {
        let json = serde_json::to_value(data).map_err(|e| XlsxError::Format(e.to_string()))?;
        let opts = options.map(TemplateOptions::from).unwrap_or_default();
        Ok(self.inner.render_template(&json, &opts)?)
    }

    /// Serializes the modified workbook into an in-memory `Uint8Array`.
    pub fn to_bytes(&self) -> Result<Vec<u8>, JsError> {
        Ok(self.inner.to_bytes()?)
    }

    /// Saves the modified workbook to disk (requires `capabilities.fs.write`).
    pub fn save(
        &self,
        path: String,
        password: Option<String>,
        sys: System,
    ) -> Result<(), JsError> {
        let resolved = authorize_path(&sys, &path, true)?;
        if let Some(parent) = resolved.parent() {
            std::fs::create_dir_all(parent).map_err(XlsxError::from)?;
        }
        Ok(self.inner.save_path(&resolved, password.as_deref())?)
    }
}

fn cell_to_js(cell: &CellValue) -> Result<nsh_core::JsonValue, JsError> {
    serde_json::from_value(cell.to_json()).map_err(|e| XlsxError::Format(e.to_string()).into())
}

fn js_to_cell(value: nsh_core::JsonValue) -> Result<CellValue, XlsxError> {
    let json = serde_json::to_value(value).map_err(|e| XlsxError::Format(e.to_string()))?;
    Ok(CellValue::from_json(json))
}