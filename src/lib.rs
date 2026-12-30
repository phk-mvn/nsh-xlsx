pub mod address;
#[cfg(feature = "edit")]
pub mod editor;
pub mod error;
#[cfg(feature = "nsh")]
pub mod fs_guard;
#[cfg(feature = "read")]
pub mod reader;
pub mod style;
pub mod types;
#[cfg(feature = "write")]
pub mod writer;

#[cfg(feature = "nsh")]
use nsh_core::prelude::*;

/// Compiled engine capabilities and version metadata for `nsh-xlsx`.
#[cfg_attr(feature = "nsh", derive(JsObject))]
#[derive(Debug, Clone, serde::Serialize)]
pub struct XlsxCapabilities {
    /// Crate version.
    pub version: String,
    /// Fast reader engine (`calamine`) availability.
    pub can_read: bool,
    /// Report writer engine (`rust_xlsxwriter`) availability.
    pub can_write: bool,
    /// Existing workbook editor engine (`umya-spreadsheet`) availability.
    pub can_edit: bool,
}

/// Returns compiled engine availability and crate version.
pub fn engine_info() -> XlsxCapabilities {
    XlsxCapabilities {
        version: env!("CARGO_PKG_VERSION").to_string(),
        can_read: cfg!(feature = "read"),
        can_write: cfg!(feature = "write"),
        can_edit: cfg!(feature = "edit"),
    }
}

#[cfg(feature = "nsh")]
#[native_module("nsh-xlsx")]
fn native(registry: &mut Registry) {
    registry.module::<Xlsx>();
    #[cfg(feature = "read")]
    registry.class::<reader::nsh::XlsxReader>();
    #[cfg(feature = "write")]
    {
        registry.class::<writer::nsh::Workbook>();
        registry.class::<writer::nsh::Worksheet>();
    }
    #[cfg(feature = "edit")]
    registry.class::<editor::nsh::XlsxEditor>();
}

/// High-level spreadsheet facade exposed to Native Shell.
#[cfg(feature = "nsh")]
#[module]
pub struct Xlsx;

#[cfg(feature = "nsh")]
#[module]
impl Xlsx {
    /// Returns compiled engine capabilities and crate version.
    pub fn info() -> XlsxCapabilities {
        engine_info()
    }

    /// Reads workbook and worksheet metadata from a file path.
    #[cfg(feature = "read")]
    pub fn inspect(path: String, sys: System) -> Result<types::WorkbookMeta, JsError> {
        let mut r = reader::nsh::XlsxReader::open(path, sys)?;
        r.meta()
    }

    /// Reads workbook and worksheet metadata from an in-memory `Uint8Array`.
    #[cfg(feature = "read")]
    pub fn inspect_bytes(bytes: Vec<u8>) -> Result<types::WorkbookMeta, JsError> {
        let mut r = reader::nsh::XlsxReader::open_bytes(bytes)?;
        r.meta()
    }

    /// Reads a worksheet from a file path into an array of JSON objects keyed by `headerRow`.
    #[cfg(feature = "read")]
    pub fn to_json(
        path: String,
        sheet_name: Option<String>,
        header_row: Option<u32>,
        sys: System,
    ) -> Result<Vec<nsh_core::JsonValue>, JsError> {
        let mut r = reader::nsh::XlsxReader::open(path, sys)?;
        r.read_as_objects(sheet_name, header_row, Some(true))
    }

    /// Reads a worksheet from a `Uint8Array` into an array of JSON objects keyed by `headerRow`.
    #[cfg(feature = "read")]
    pub fn to_json_bytes(
        bytes: Vec<u8>,
        sheet_name: Option<String>,
        header_row: Option<u32>,
    ) -> Result<Vec<nsh_core::JsonValue>, JsError> {
        let mut r = reader::nsh::XlsxReader::open_bytes(bytes)?;
        r.read_as_objects(sheet_name, header_row, Some(true))
    }

    /// Converts a worksheet from a file path to an RFC-4180 CSV string.
    #[cfg(feature = "read")]
    pub fn to_csv(
        path: String,
        sheet_name: Option<String>,
        delimiter: Option<String>,
        sys: System,
    ) -> Result<String, JsError> {
        let mut r = reader::nsh::XlsxReader::open(path, sys)?;
        r.to_csv(sheet_name, delimiter)
    }

    /// Converts a worksheet from a `Uint8Array` to an RFC-4180 CSV string.
    #[cfg(feature = "read")]
    pub fn to_csv_bytes(
        bytes: Vec<u8>,
        sheet_name: Option<String>,
        delimiter: Option<String>,
    ) -> Result<String, JsError> {
        let mut r = reader::nsh::XlsxReader::open_bytes(bytes)?;
        r.to_csv(sheet_name, delimiter)
    }

    /// Creates an `.xlsx` file from an array of JSON objects (requires `capabilities.fs.write`).
    #[cfg(feature = "write")]
    pub fn from_json(
        path: String,
        rows: Vec<nsh_core::JsonValue>,
        options: Option<writer::FromJsonOptions>,
        sys: System,
    ) -> Result<(), JsError> {
        let bytes = writer::nsh::build_json_bytes_from_js(rows, options)?;
        writer::nsh::save_bytes_to_path(&sys, &path, &bytes)?;
        Ok(())
    }

    /// Creates an in-memory `.xlsx` `Uint8Array` from an array of JSON objects.
    #[cfg(feature = "write")]
    pub fn from_json_bytes(
        rows: Vec<nsh_core::JsonValue>,
        options: Option<writer::FromJsonOptions>,
    ) -> Result<Vec<u8>, JsError> {
        Ok(writer::nsh::build_json_bytes_from_js(rows, options)?)
    }

    /// Converts a CSV string into an `.xlsx` file on disk (requires `capabilities.fs.write`).
    #[cfg(feature = "write")]
    pub fn from_csv(
        path: String,
        csv: String,
        delimiter: Option<String>,
        sheet_name: Option<String>,
        auto_fit: Option<bool>,
        sys: System,
    ) -> Result<(), JsError> {
        let bytes = writer::nsh::build_csv_bytes_from_js(&csv, delimiter, sheet_name, auto_fit)?;
        writer::nsh::save_bytes_to_path(&sys, &path, &bytes)?;
        Ok(())
    }

    /// Converts a CSV string into an in-memory `.xlsx` `Uint8Array`.
    #[cfg(feature = "write")]
    pub fn from_csv_bytes(
        csv: String,
        delimiter: Option<String>,
        sheet_name: Option<String>,
        auto_fit: Option<bool>,
    ) -> Result<Vec<u8>, JsError> {
        Ok(writer::nsh::build_csv_bytes_from_js(
            &csv, delimiter, sheet_name, auto_fit,
        )?)
    }

    /// Fills an `.xlsx` template file on disk and writes the rendered workbook to `outputPath`.
    #[cfg(feature = "edit")]
    pub fn fill_template(
        template_path: String,
        output_path: String,
        data: nsh_core::JsonValue,
        options: Option<editor::nsh::TemplateOptionsJs>,
        sys: System,
    ) -> Result<(), JsError> {
        let mut editor = editor::nsh::XlsxEditor::open(template_path, sys.clone())?;
        editor.render_template(data, options)?;
        editor.save(output_path, None, sys)
    }

    /// Fills an in-memory `.xlsx` template `Uint8Array` and returns the rendered `Uint8Array`.
    #[cfg(feature = "edit")]
    pub fn fill_template_bytes(
        template_bytes: Vec<u8>,
        data: nsh_core::JsonValue,
        options: Option<editor::nsh::TemplateOptionsJs>,
    ) -> Result<Vec<u8>, JsError> {
        let mut editor = editor::nsh::XlsxEditor::open_bytes(template_bytes)?;
        editor.render_template(data, options)?;
        editor.to_bytes()
    }

    /// Merges multiple `.xlsx` files on disk into `outputPath` (requires `capabilities.fs.read` and `write`).
    #[cfg(feature = "edit")]
    pub fn merge_workbooks(
        paths: Vec<String>,
        output_path: String,
        sys: System,
    ) -> Result<(), JsError> {
        let mut buffers = Vec::with_capacity(paths.len());
        for p in paths {
            let resolved = fs_guard::authorize_path(&sys, &p, false)?;
            let bytes = std::fs::read(resolved).map_err(error::XlsxError::from)?;
            buffers.push(bytes);
        }
        let merged = editor::merge_workbooks_bytes(&buffers)?;
        let out_resolved = fs_guard::authorize_path(&sys, &output_path, true)?;
        if let Some(parent) = out_resolved.parent() {
            std::fs::create_dir_all(parent).map_err(error::XlsxError::from)?;
        }
        std::fs::write(out_resolved, merged).map_err(error::XlsxError::from)?;
        Ok(())
    }

    /// Merges multiple in-memory `.xlsx` `Uint8Array` buffers into a single `Uint8Array`.
    #[cfg(feature = "edit")]
    pub fn merge_workbooks_bytes(workbooks: Vec<Vec<u8>>) -> Result<Vec<u8>, JsError> {
        Ok(editor::merge_workbooks_bytes(&workbooks)?)
    }
}