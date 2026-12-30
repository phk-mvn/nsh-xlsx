use std::collections::HashSet;

use serde_json::Value;

use crate::address::CellAddress;
use crate::editor::{WorkbookEditor, apply_value_to_umya_cell};
use crate::error::XlsxError;
use crate::types::CellValue;

/// Options controlling `.xlsx` template rendering.
#[derive(Debug, Clone)]
pub struct TemplateOptions {
    /// Replaces unresolved `{{placeholders}}` with empty strings when `true`.
    pub clear_missing: bool,
    /// Removes template loop rows when their target array is empty.
    pub remove_empty_loops: bool,
}

impl Default for TemplateOptions {
    fn default() -> Self {
        Self {
            clear_missing: true,
            remove_empty_loops: true,
        }
    }
}

impl WorkbookEditor {
    /// Renders `{{placeholders}}` and `{{#array.field}}` repeating rows across all worksheets.
    pub fn render_template(
        &mut self,
        data: &Value,
        opts: &TemplateOptions,
    ) -> Result<(), XlsxError> {
        let sheets = self.sheet_names();
        for sheet in sheets {
            self.render_sheet_loops(&sheet, data, opts)?;
            self.render_sheet_scalars(&sheet, data, opts)?;
        }
        Ok(())
    }

    fn render_sheet_loops(
        &mut self,
        sheet_name: &str,
        data: &Value,
        opts: &TemplateOptions,
    ) -> Result<(), XlsxError> {
        let mut row_0: u32 = 0;

        loop {
            let (max_col, max_row) = {
                let ws = self.book().sheet_by_name(sheet_name).map_err(|_| {
                    XlsxError::InvalidArgument(format!("worksheet '{sheet_name}' not found"))
                })?;
                ws.highest_column_and_row()
            };

            if row_0 + 1 > max_row {
                break;
            }

            let loop_key = {
                let ws = self.book().sheet_by_name(sheet_name).map_err(|_| {
                    XlsxError::InvalidArgument(format!("worksheet '{sheet_name}' not found"))
                })?;
                detect_row_loop_key(ws, row_0 + 1, max_col)
            };

            let Some(array_key) = loop_key else {
                row_0 += 1;
                continue;
            };

            let items = resolve_json_path(data, &array_key)
                .and_then(Value::as_array)
                .cloned()
                .unwrap_or_default();

            if items.is_empty() {
                if opts.remove_empty_loops {
                    self.remove_rows(sheet_name, row_0, 1)?;
                    continue;
                } else {
                    self.render_row_with_context(sheet_name, row_0, data, None, &array_key, 0, opts)?;
                    row_0 += 1;
                    continue;
                }
            }

            let count = items.len();
            if count > 1 {
                self.insert_rows(sheet_name, row_0 + 1, (count - 1) as u32)?;
            }

            let src_row_1 = row_0 + 1;
            for idx in 1..count {
                let dst_row_0 = row_0 + idx as u32;
                self.copy_row(sheet_name, row_0, dst_row_0)?;
                self.shift_row_formulas(sheet_name, dst_row_0, src_row_1, dst_row_0 + 1)?;
            }

            for (idx, item) in items.iter().enumerate() {
                self.render_row_with_context(
                    sheet_name,
                    row_0 + idx as u32,
                    data,
                    Some(item),
                    &array_key,
                    idx,
                    opts,
                )?;
            }

            row_0 += count as u32;
        }

        Ok(())
    }

    fn shift_row_formulas(
        &mut self,
        sheet_name: &str,
        row_0: u32,
        from_row_1: u32,
        to_row_1: u32,
    ) -> Result<(), XlsxError> {
        let ws = self.book_mut().sheet_by_name_mut(sheet_name).map_err(|_| {
            XlsxError::InvalidArgument(format!("worksheet '{sheet_name}' not found"))
        })?;
        let (max_col, _) = ws.highest_column_and_row();
        let row_1 = row_0 + 1;

        for col_1 in 1..=max_col.max(1) {
            if let Some(cell) = ws.cell((col_1, row_1))
                && cell.is_formula()
            {
                let shifted = shift_row_in_formula(cell.formula(), from_row_1, to_row_1);
                ws.cell_mut((col_1, row_1)).set_formula(shifted);
            }
        }
        Ok(())
    }

    #[allow(clippy::too_many_arguments)]
    fn render_row_with_context(
        &mut self,
        sheet_name: &str,
        row_0: u32,
        root: &Value,
        item: Option<&Value>,
        array_key: &str,
        index: usize,
        opts: &TemplateOptions,
    ) -> Result<(), XlsxError> {
        let ws = self.book_mut().sheet_by_name_mut(sheet_name).map_err(|_| {
            XlsxError::InvalidArgument(format!("worksheet '{sheet_name}' not found"))
        })?;
        let (max_col, _) = ws.highest_column_and_row();
        let row_1 = row_0 + 1;

        for col_1 in 1..=max_col.max(1) {
            let Some(cell) = ws.cell((col_1, row_1)) else {
                continue;
            };
            if cell.is_formula() {
                continue;
            }
            let raw = cell.value().to_string();
            if !raw.contains("{{") {
                continue;
            }
            let rendered = evaluate_cell_template(
                &raw,
                root,
                item,
                Some(array_key),
                Some(index),
                opts.clear_missing,
            );
            apply_value_to_umya_cell(ws.cell_mut((col_1, row_1)), &rendered);
        }
        Ok(())
    }

    fn render_sheet_scalars(
        &mut self,
        sheet_name: &str,
        root: &Value,
        opts: &TemplateOptions,
    ) -> Result<(), XlsxError> {
        let ws = self.book_mut().sheet_by_name_mut(sheet_name).map_err(|_| {
            XlsxError::InvalidArgument(format!("worksheet '{sheet_name}' not found"))
        })?;
        let (max_col, max_row) = ws.highest_column_and_row();

        for row_1 in 1..=max_row.max(1) {
            for col_1 in 1..=max_col.max(1) {
                let Some(cell) = ws.cell((col_1, row_1)) else {
                    continue;
                };
                if cell.is_formula() {
                    continue;
                }
                let raw = cell.value().to_string();
                if !raw.contains("{{") {
                    continue;
                }
                let rendered =
                    evaluate_cell_template(&raw, root, None, None, None, opts.clear_missing);
                apply_value_to_umya_cell(ws.cell_mut((col_1, row_1)), &rendered);
            }
        }
        Ok(())
    }

    /// Collects all unique `{{placeholder}}` names present in the workbook.
    pub fn inspect_template_placeholders(&self) -> Vec<String> {
        let mut seen = HashSet::new();
        let mut list = Vec::new();

        for ws in self.book().sheet_collection() {
            let (max_col, max_row) = ws.highest_column_and_row();
            for row_1 in 1..=max_row.max(1) {
                for col_1 in 1..=max_col.max(1) {
                    let Some(cell) = ws.cell((col_1, row_1)) else {
                        continue;
                    };
                    if cell.is_formula() {
                        continue;
                    }
                    let raw = cell.value();
                    for token in extract_tokens(raw.as_ref()) {
                        let cleaned = token.strip_prefix('#').unwrap_or(token).to_string();
                        if seen.insert(cleaned.clone()) {
                            list.push(cleaned);
                        }
                    }
                }
            }
        }

        list
    }
}

fn detect_row_loop_key(ws: &umya_spreadsheet::Worksheet, row_1: u32, max_col: u32) -> Option<String> {
    for col_1 in 1..=max_col.max(1) {
        let Some(cell) = ws.cell((col_1, row_1)) else {
            continue;
        };
        if cell.is_formula() {
            continue;
        }
        let raw = cell.value();
        for token in extract_tokens(raw.as_ref()) {
            if let Some(rest) = token.strip_prefix('#') {
                let array_key = rest.split('.').next().unwrap_or(rest).trim();
                if !array_key.is_empty() {
                    return Some(array_key.to_string());
                }
            }
        }
    }
    None
}

fn extract_tokens(input: &str) -> Vec<&str> {
    let mut tokens = Vec::new();
    let mut rest = input;
    while let Some(start) = rest.find("{{") {
        let after_open = &rest[start + 2..];
        let Some(end) = after_open.find("}}") else {
            break;
        };
        tokens.push(after_open[..end].trim());
        rest = &after_open[end + 2..];
    }
    tokens
}

fn evaluate_cell_template(
    raw: &str,
    root: &Value,
    item: Option<&Value>,
    array_key: Option<&str>,
    index: Option<usize>,
    clear_missing: bool,
) -> CellValue {
    let trimmed = raw.trim();
    if trimmed.starts_with("{{") && trimmed.ends_with("}}") {
        let inner = &trimmed[2..trimmed.len() - 2];
        if !inner.contains("{{") && !inner.contains("}}") {
            let resolved = resolve_token(inner.trim(), root, item, array_key, index);
            return match resolved {
                Some(Value::Null) | None => {
                    if clear_missing {
                        CellValue::Empty
                    } else {
                        CellValue::String(raw.to_string())
                    }
                }
                Some(Value::Bool(b)) => CellValue::Bool(b),
                Some(Value::Number(n)) => n
                    .as_f64()
                    .map(CellValue::Number)
                    .unwrap_or_else(|| CellValue::String(n.to_string())),
                Some(Value::String(s)) => CellValue::String(s),
                Some(other) => CellValue::String(other.to_string()),
            };
        }
    }

    let mut out = String::with_capacity(raw.len());
    let mut rest = raw;
    while let Some(start) = rest.find("{{") {
        out.push_str(&rest[..start]);
        let after_open = &rest[start + 2..];
        let Some(end) = after_open.find("}}") else {
            out.push_str(&rest[start..]);
            rest = "";
            break;
        };
        let token = after_open[..end].trim();
        match resolve_token(token, root, item, array_key, index) {
            Some(Value::Null) | None => {
                if !clear_missing {
                    out.push_str(&rest[start..start + 2 + end + 2]);
                }
            }
            Some(Value::String(s)) => out.push_str(&s),
            Some(Value::Bool(b)) => out.push_str(if b { "true" } else { "false" }),
            Some(Value::Number(n)) => out.push_str(&n.to_string()),
            Some(other) => out.push_str(&other.to_string()),
        }
        rest = &after_open[end + 2..];
    }
    out.push_str(rest);

    if out.is_empty() {
        CellValue::Empty
    } else {
        CellValue::String(out)
    }
}

fn resolve_token(
    token: &str,
    root: &Value,
    item: Option<&Value>,
    array_key: Option<&str>,
    index: Option<usize>,
) -> Option<Value> {
    let clean = token.strip_prefix('#').unwrap_or(token).trim();

    if clean == "@index" {
        return index.map(|i| Value::from(i as u64));
    }
    if clean == "@number" {
        return index.map(|i| Value::from((i + 1) as u64));
    }

    if let (Some(item_val), Some(arr_key)) = (item, array_key) {
        if clean == arr_key || clean == "@this" || clean == "." {
            return Some(item_val.clone());
        }
        if let Some(sub) = clean.strip_prefix(&format!("{arr_key}.")) {
            if sub == "@index" {
                return index.map(|i| Value::from(i as u64));
            }
            if sub == "@number" {
                return index.map(|i| Value::from((i + 1) as u64));
            }
            if let Some(v) = resolve_json_path(item_val, sub) {
                return Some(v.clone());
            }
        }
        if let Some(v) = resolve_json_path(item_val, clean) {
            return Some(v.clone());
        }
    }

    resolve_json_path(root, clean).cloned()
}

fn resolve_json_path<'a>(root: &'a Value, path: &str) -> Option<&'a Value> {
    let mut current = root;
    for segment in path.split('.') {
        match current {
            Value::Object(map) => current = map.get(segment)?,
            Value::Array(arr) => {
                let idx: usize = segment.parse().ok()?;
                current = arr.get(idx)?;
            }
            _ => return None,
        }
    }
    Some(current)
}

/// Shifts row-relative A1 references matching `from_row_1` to `to_row_1` inside a formula.
fn shift_row_in_formula(formula: &str, from_row_1: u32, to_row_1: u32) -> String {
    let bytes = formula.as_bytes();
    let mut out = String::with_capacity(formula.len() + 8);
    let mut i = 0;
    let mut in_quotes = false;

    while i < bytes.len() {
        let ch = bytes[i] as char;
        if ch == '"' {
            in_quotes = !in_quotes;
            out.push(ch);
            i += 1;
            continue;
        }
        if in_quotes {
            out.push(ch);
            i += 1;
            continue;
        }

        let is_boundary = i == 0
            || !(bytes[i - 1].is_ascii_alphanumeric() || bytes[i - 1] == b'_' || bytes[i - 1] == b'$');

        if is_boundary && (ch.is_ascii_alphabetic() || ch == '$') {
            let start = i;
            let mut cursor = i;
            if bytes[cursor] == b'$' {
                cursor += 1;
            }
            let col_start = cursor;
            while cursor < bytes.len() && bytes[cursor].is_ascii_alphabetic() {
                cursor += 1;
            }
            let col_end = cursor;
            let row_locked = cursor < bytes.len() && bytes[cursor] == b'$';
            if row_locked {
                cursor += 1;
            }
            let row_start = cursor;
            while cursor < bytes.len() && bytes[cursor].is_ascii_digit() {
                cursor += 1;
            }
            let row_end = cursor;
            let next_is_ident = cursor < bytes.len()
                && (bytes[cursor].is_ascii_alphanumeric() || bytes[cursor] == b'(' || bytes[cursor] == b'_');

            if col_end > col_start && row_end > row_start && !next_is_ident {
                let slice = &formula[start..row_end];
                if CellAddress::parse(slice).is_ok()
                    && let Ok(row_num) = formula[row_start..row_end].parse::<u32>()
                    && !row_locked
                    && row_num == from_row_1
                {
                    out.push_str(&formula[start..row_start]);
                    out.push_str(&to_row_1.to_string());
                    i = row_end;
                    continue;
                }
            }
        }

        out.push(ch);
        i += 1;
    }

    out
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn shifts_only_unlocked_matching_rows_in_formulas() {
        assert_eq!(shift_row_in_formula("B5*C5+$D$5", 5, 7), "B7*C7+$D$5");
        assert_eq!(shift_row_in_formula("SUM(A5:D5)", 5, 6), "SUM(A6:D6)");
        assert_eq!(shift_row_in_formula("\"B5\"", 5, 9), "\"B5\"");
    }

    #[cfg(all(feature = "write", feature = "read"))]
    #[test]
    fn renders_scalars_and_repeating_rows_with_shifted_footer() {
        let wb = crate::writer::WorkbookWriter::new();
        let ws = wb.add_sheet(Some("Invoice")).unwrap();
        ws.write_row(
            0,
            0,
            &[CellValue::from("Invoice for {{customer.name}}")],
            None,
        )
        .unwrap();
        ws.write_row(
            1,
            0,
            &[
                CellValue::from("#"),
                CellValue::from("Item"),
                CellValue::from("Qty"),
                CellValue::from("Price"),
                CellValue::from("LineTotal"),
            ],
            None,
        )
        .unwrap();
        ws.write_row(
            2,
            0,
            &[
                CellValue::from("{{@number}}"),
                CellValue::from("{{#items.title}}"),
                CellValue::from("{{#items.qty}}"),
                CellValue::from("{{#items.price}}"),
            ],
            None,
        )
        .unwrap();
        ws.write_formula(CellAddress::parse("E3").unwrap(), "=C3*D3", None)
            .unwrap();
        ws.write_row(3, 0, &[CellValue::from("Total items: {{summary.count}}")], None)
            .unwrap();

        let template_bytes = wb.to_bytes().unwrap();

        let mut editor = WorkbookEditor::open_bytes(template_bytes).unwrap();
        let placeholders = editor.inspect_template_placeholders();
        assert!(placeholders.contains(&"customer.name".to_string()));
        assert!(placeholders.contains(&"items.title".to_string()));

        let payload = serde_json::json!({
            "customer": { "name": "Acme Corp" },
            "summary": { "count": 2 },
            "items": [
                { "title": "Widget", "qty": 3, "price": 10.5 },
                { "title": "Gadget", "qty": 2, "price": 25.0 }
            ]
        });

        editor
            .render_template(&payload, &TemplateOptions::default())
            .unwrap();
        let out_bytes = editor.to_bytes().unwrap();

        let mut reader = crate::reader::WorkbookReader::open_bytes(out_bytes).unwrap();
        assert_eq!(
            reader.read_cell("Invoice", CellAddress::parse("A1").unwrap()).unwrap(),
            CellValue::String("Invoice for Acme Corp".into())
        );
        assert_eq!(
            reader.read_cell("Invoice", CellAddress::parse("A3").unwrap()).unwrap(),
            CellValue::Number(1.0)
        );
        assert_eq!(
            reader.read_cell("Invoice", CellAddress::parse("B3").unwrap()).unwrap(),
            CellValue::String("Widget".into())
        );
        assert_eq!(
            reader.read_cell("Invoice", CellAddress::parse("A4").unwrap()).unwrap(),
            CellValue::Number(2.0)
        );
        assert_eq!(
            reader.read_cell("Invoice", CellAddress::parse("B4").unwrap()).unwrap(),
            CellValue::String("Gadget".into())
        );
        assert_eq!(
            reader.read_cell("Invoice", CellAddress::parse("A5").unwrap()).unwrap(),
            CellValue::String("Total items: 2".into())
        );

        let formulas = reader.read_formulas("Invoice").unwrap();
        assert_eq!(formulas.len(), 2);
        assert_eq!(formulas[0].a1, "E3");
        assert_eq!(formulas[0].formula, "C3*D3");
        assert_eq!(formulas[1].a1, "E4");
        assert_eq!(formulas[1].formula, "C4*D4");
    }
}