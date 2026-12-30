# nsh-xlsx

Complete spreadsheet toolkit for **Native Shell (NSH)** and **Rust** — fast reading, rich `.xlsx` report generation, existing workbook editing, workbook merging, and template rendering.

Built on three pure-Rust engines behind one unified API:

- **Read (`calamine`)** — fast lazy reading for `.xlsx`, `.xlsm`, `.xlsb`, `.xls`, and `.ods`.
- **Write (`rust_xlsxwriter`)** — report creation from scratch with full cell styling, formulas, Excel tables, conditional formatting, data validation, charts, images, sparklines, and print setup.
- **Edit (`umya-spreadsheet`)** — open, modify, merge, and password-protect existing `.xlsx` / `.xlsm` files while preserving existing styles and drawings, plus a `{{var}}` / `{{#array.field}}` template engine.

---

## Table of Contents

- [Installation](#installation)
- [Cargo Features](#cargo-features)
- [Platform Support & Sandbox Capabilities](#platform-support--sandbox-capabilities)
- [Quick Start (TSX)](#quick-start-tsx)
- [TypeScript / JavaScript API Reference](#typescript--javascript-api-reference)
  - [Conventions](#conventions)
  - [`Xlsx` Module](#xlsx-module)
  - [`XlsxReader` Class](#xlsxreader-class)
  - [`Workbook` Class](#workbook-class)
  - [`Worksheet` Class](#worksheet-class)
  - [`XlsxEditor` Class](#xlsxeditor-class)
  - [Template Engine Syntax](#template-engine-syntax)
  - [Types, Options & Enums](#types-options--enums)
- [Pure Rust API Reference](#pure-rust-api-reference)
- [Error Codes](#error-codes)
- [License](#license)

---

## Installation

### Native Shell (TSX / Mixed / Rust)

```bash
nsh add nsh-xlsx
```

### Pure Rust (`Cargo.toml`)

```toml
[dependencies]
# Without NSH / QuickJS bindings:
nsh-xlsx = { version = "0.1.0", default-features = false, features = ["read", "write", "edit"] }
```

---

## Cargo Features

| Feature | Default | Description |
| :--- | :---: | :--- |
| `nsh` | Yes | Enables `nsh-core` bindings (`#[native_module("nsh-xlsx")]`), TSX classes/functions, and `fs_guard`. |
| `full` | Yes | Meta-feature enabling all three engines (`read`, `write`, `edit`). |
| `read` | via `full` | Enables `WorkbookReader` / `XlsxReader` (`calamine`). |
| `write` | via `full` | Enables `WorkbookWriter` / `Workbook` / `Worksheet` (`rust_xlsxwriter`; auto-enables `wasm` on `wasm32`). |
| `edit` | via `full` | Enables `WorkbookEditor` / `XlsxEditor`, template rendering, and workbook merging (`umya-spreadsheet`). |

All engines (`read`, `write`, `edit`) compile independently with `--no-default-features`.

---

## Platform Support & Sandbox Capabilities

Supported targets: **Windows**, **macOS**, **Linux**, **iOS**, **Android**, **Web (`wasm32`)**.

### In-memory vs Filesystem

- All `*Bytes` methods (`openBytes`, `toBytes`, `inspectBytes`, `toJsonBytes`, `fromJsonBytes`, `toCsvBytes`, `fromCsvBytes`, `fillTemplateBytes`, `mergeWorkbooksBytes`) operate purely in memory using `Uint8Array`, require **no `capabilities.fs` permissions**, and work on every platform including **Web**.
- File-path methods enforce NSH sandbox policies (`capabilities.fs.read` / `capabilities.fs.write` in `nsh.json`). Calling them on Web or without matching permissions throws `ERR_UNSUPPORTED` or `ERR_ACCESS_DENIED`.

Supported NSH path placeholders: `${appData}`, `${appCache}`, `${home}`, `${documents}`, `${desktop}`, `${downloads}`, `${temp}` (resolved via `nsh-core`).

Example `nsh.json`:

```json
{
  "capabilities": {
    "fs": {
      "read": ["${appData}/**", "${documents}/**"],
      "write": ["${appData}/**"]
    }
  }
}
```

---

## Quick Start (TSX)

```tsx
import { Workbook, Xlsx, XlsxEditor, XlsxReader } from "nsh-xlsx";

// 1. One-line JSON -> styled .xlsx -> JSON
const bytes = Xlsx.fromJsonBytes(
  [
    { Name: "Alice", Total: 1200, Paid: true },
    { Name: "Bob", Total: 850.5, Paid: false },
  ],
  { sheetName: "Orders", autoFilter: true, freezeHeader: true, autoFit: true },
);
const parsed = Xlsx.toJsonBytes(bytes);

// 2. Full report builder
const wb = new Workbook();
const ws = wb.addSheet("Sales");
ws.writeRow(0, ["Month", "Revenue"], { bold: true, bgColor: "#E2E8F0" });
ws.writeRow(1, ["Jan", 1500]);
ws.writeRow(2, ["Feb", 2100]);
ws.setFormula("B4", "=SUM(B2:B3)", { bold: true, numFormat: "#,##0.00" });
ws.autoFit();
const reportBytes = wb.toBytes();

// 3. Render an existing .xlsx template
const invoiceBytes = Xlsx.fillTemplateBytes(templateBytes, {
  customer: "Acme Corp",
  items: [
    { title: "Widget", qty: 3, price: 10.5 },
    { title: "Gadget", qty: 2, price: 25.0 },
  ],
});

// 4. Inspect and read back
const reader = XlsxReader.openBytes(invoiceBytes);
console.log(reader.sheetNames(), reader.readFormulas("Invoice"));
```

---

## TypeScript / JavaScript API Reference

```tsx
import { Xlsx, XlsxReader, Workbook, Worksheet, XlsxEditor } from "nsh-xlsx";
```

### Conventions

- **Cell addresses**: `"A1"`, `"B4"`, `"$AA$10"` (case-insensitive) or zero-based `(row, col)` on `*At` / row-column methods.
- **Range addresses**: `"A1:D20"` (automatically normalized if reversed, e.g. `"D20:A1"` -> `"A1:D20"`), or single cell `"B2"`.
- **Colors**: `"#RRGGBB"`, `"#RGB"`, `"0xRRGGBB"`, or named colors (`"black"`, `"white"`, `"red"`, `"green"`, `"blue"`, `"yellow"`, `"orange"`, `"purple"`, `"gray"` / `"grey"`, `"silver"`, `"cyan"`, `"navy"`, `"pink"`, `"brown"`, `"lime"`, `"magenta"`). In `XlsxEditor.patchStyle`, hex colors (`#RGB`, `#RRGGBB`, `AARRGGBB`) are used.

---

### `Xlsx` Module

High-level one-liner facade.

- **`Xlsx.info(): XlsxCapabilities`** — Returns crate version and compiled engine availability (`canRead`, `canWrite`, `canEdit`). *(always available)*
- **`Xlsx.inspect(path: string): WorkbookMeta`** — Reads workbook format and per-sheet metadata from disk. *(`read`, `fs.read`)*
- **`Xlsx.inspectBytes(bytes: Uint8Array): WorkbookMeta`** — Reads workbook format and per-sheet metadata from memory. *(`read`)*
- **`Xlsx.toJson(path: string, sheetName?: string | null, headerRow?: number | null): JsonValue[]`** — Reads a worksheet from disk into an array of objects keyed by `headerRow` (defaults: first sheet, row `0`). *(`read`, `fs.read`)*
- **`Xlsx.toJsonBytes(bytes: Uint8Array, sheetName?: string | null, headerRow?: number | null): JsonValue[]`** — Reads a worksheet from `Uint8Array` into an array of objects keyed by `headerRow`. *(`read`)*
- **`Xlsx.toCsv(path: string, sheetName?: string | null, delimiter?: string | null): string`** — Exports a worksheet from disk to RFC-4180 CSV (defaults: first sheet, `","`). *(`read`, `fs.read`)*
- **`Xlsx.toCsvBytes(bytes: Uint8Array, sheetName?: string | null, delimiter?: string | null): string`** — Exports a worksheet from `Uint8Array` to RFC-4180 CSV. *(`read`)*
- **`Xlsx.fromJson(path: string, rows: JsonValue[], options?: FromJsonOptions | null): void`** — Builds a styled `.xlsx` from an array of JSON objects and writes it to disk. *(`write`, `fs.write`)*
- **`Xlsx.fromJsonBytes(rows: JsonValue[], options?: FromJsonOptions | null): Uint8Array`** — Builds a styled `.xlsx` from an array of JSON objects in memory. *(`write`)*
- **`Xlsx.fromCsv(path: string, csv: string, delimiter?: string | null, sheetName?: string | null, autoFit?: boolean | null): void`** — Converts a CSV string into `.xlsx` on disk (auto-parses numbers and booleans; defaults: `","`, `"Sheet1"`, `autoFit = true`). *(`write`, `fs.write`)*
- **`Xlsx.fromCsvBytes(csv: string, delimiter?: string | null, sheetName?: string | null, autoFit?: boolean | null): Uint8Array`** — Converts a CSV string into an in-memory `.xlsx` `Uint8Array`. *(`write`)*
- **`Xlsx.fillTemplate(templatePath: string, outputPath: string, data: JsonValue, options?: TemplateOptionsJs | null): void`** — Renders an `.xlsx` template file on disk and writes the rendered workbook to `outputPath`. *(`edit`, `fs.read` + `fs.write`)*
- **`Xlsx.fillTemplateBytes(templateBytes: Uint8Array, data: JsonValue, options?: TemplateOptionsJs | null): Uint8Array`** — Renders an `.xlsx` template in memory and returns `Uint8Array`. *(`edit`)*
- **`Xlsx.mergeWorkbooks(paths: string[], outputPath: string): void`** — Merges multiple `.xlsx`/`.xlsm` files on disk into `outputPath`, preserving styles and deduplicating conflicting sheet names. *(`edit`, `fs.read` + `fs.write`)*
- **`Xlsx.mergeWorkbooksBytes(workbooks: Uint8Array[]): Uint8Array`** — Merges multiple in-memory `.xlsx`/`.xlsm` buffers into a single `Uint8Array`. *(`edit`)*

---

### `XlsxReader` Class

Lazy/fast reader supporting `.xlsx`, `.xlsm`, `.xlsb`, `.xls`, and `.ods`. *(Requires feature `read`.)*

- **`XlsxReader.open(path: string): XlsxReader`** — Opens a spreadsheet file from disk (`capabilities.fs.read`).
- **`XlsxReader.openBytes(bytes: Uint8Array): XlsxReader`** — Opens a spreadsheet from an in-memory `Uint8Array`.
- **`reader.format(): string`** — Returns detected format (`"xlsx"`, `"xls"`, `"xlsb"`, or `"ods"`).
- **`reader.sheetNames(): string[]`** — Returns worksheet tab names in workbook order.
- **`reader.meta(): WorkbookMeta`** — Returns workbook format, sheet count, and per-sheet dimensions and visibility.
- **`reader.readSheet(sheetName?: string | null, options?: ReadOptionsJs | null): JsonValue[][]`** — Reads rows as a 2D array (defaults to first sheet). Supports pagination via `offset` / `limit`.
- **`reader.readRange(sheetName: string | null | undefined, range: string): JsonValue[][]`** — Reads an exact A1 range (e.g. `"A1:F50"`). Passing `null`/`undefined` selects the first sheet.
- **`reader.readCell(sheetName: string | null | undefined, cell: string): JsonValue`** — Reads a single cell value at A1 coordinate (e.g. `"B4"`).
- **`reader.readAsObjects(sheetName?: string | null, headerRow?: number | null, skipEmptyRows?: boolean | null): JsonValue[]`** — Maps rows after `headerRow` (default `0`) into objects keyed by header names (`skipEmptyRows` defaults to `true`).
- **`reader.readFormulas(sheetName?: string | null): FormulaCell[]`** — Lists all formula cells (`row`, `col`, `a1`, `formula` without leading `=`).
- **`reader.mergedCells(sheetName?: string | null): MergedRange[]`** — Lists all merged cell regions on the worksheet.
- **`reader.definedNames(): DefinedNameInfo[]`** — Returns workbook-level defined names and named ranges.
- **`reader.toCsv(sheetName?: string | null, delimiter?: string | null): string`** — Exports the worksheet as an RFC-4180 CSV string (default delimiter `","`).

---

### `Workbook` Class

Report generator backed by `rust_xlsxwriter`. *(Requires feature `write`.)*

- **`new Workbook()`** — Creates an empty `.xlsx` workbook.
- **`wb.addSheet(name?: string | null): Worksheet`** — Adds a new worksheet (auto-named `"Sheet1"`, etc. when omitted) and returns its handle.
- **`wb.sheetAt(index: number): Worksheet`** — Returns a handle to an existing worksheet by zero-based index.
- **`wb.sheetByName(name: string): Worksheet`** — Returns a handle to an existing worksheet by tab name.
- **`wb.sheetNames(): string[]`** — Returns worksheet tab names in workbook order.
- **`wb.setProperties(properties: WorkbookProperties): void`** — Sets document metadata (`title`, `subject`, `author`, `company`, `comments`).
- **`wb.defineName(name: string, formula: string): void`** — Defines a workbook-level named range or constant formula (e.g. `"TaxRate"`, `"=0.2"`).
- **`wb.toBytes(): Uint8Array`** — Serializes the workbook into an in-memory `.xlsx` `Uint8Array` (non-destructive; can be called repeatedly).
- **`wb.save(path: string): void`** — Saves the workbook to disk (`capabilities.fs.write`; creates parent directories automatically).

---

### `Worksheet` Class

Worksheet handle returned by `Workbook.addSheet`, `sheetAt`, or `sheetByName`. *(Requires feature `write`.)*

#### Metadata & Tab Settings

- **`ws.name(): string`** — Returns the worksheet tab name.
- **`ws.setName(name: string): void`** — Renames the worksheet tab.
- **`ws.setTabColor(color: string): void`** — Sets tab color (`#RRGGBB`, `#RGB`, or named color).
- **`ws.setZoom(zoom: number): void`** — Sets worksheet zoom percentage (`10..=400`).
- **`ws.setGridlines(visible: boolean): void`** — Shows or hides screen gridlines.
- **`ws.setVisibility(visibility: SheetVisibility): void`** — Sets visibility (`"visible"`, `"hidden"`, `"veryHidden"`).
- **`ws.protect(password?: string | null): void`** — Protects the worksheet with an optional password.

#### Writing Cells, Rows, Formulas, Dates, Links & Notes

- **`ws.setCell(cell: string, value: JsonValue, style?: CellStyle | null): void`** — Writes a value at A1 coordinate (e.g. `"B4"`).
- **`ws.setCellAt(row: number, col: number, value: JsonValue, style?: CellStyle | null): void`** — Writes a value at zero-based `(row, col)`.
- **`ws.setFormula(cell: string, formula: string, style?: CellStyle | null): void`** — Writes a formula at A1 coordinate (e.g. `"=SUM(B2:B10)"`).
- **`ws.setFormulaAt(row: number, col: number, formula: string, style?: CellStyle | null): void`** — Writes a formula at zero-based `(row, col)`.
- **`ws.setDatetime(cell: string, isoDatetime: string, style?: CellStyle | null): void`** — Writes an ISO-8601 date/time (`"2026-12-30"`, `"2026-12-30T14:30:00"`). Pass `numFormat` in `style` for display formatting.
- **`ws.writeRow(row: number, values: JsonValue[], style?: CellStyle | null, startCol?: number | null): void`** — Writes a horizontal row starting at `(row, startCol ?? 0)`.
- **`ws.writeMatrix(origin: string, rows: JsonValue[][], style?: CellStyle | null): void`** — Writes a 2D array starting at `origin` (e.g. `"A1"`).
- **`ws.writeObjects(rows: JsonValue[], origin?: string | null, columns?: string[] | null, headerStyle?: CellStyle | null): void`** — Writes an array of objects with a header row starting at `origin ?? "A1"`.
- **`ws.writeUrl(cell: string, url: string, text?: string | null, style?: CellStyle | null): void`** — Writes a hyperlink with optional display label and style.
- **`ws.addNote(cell: string, text: string, author?: string | null): void`** — Attaches a cell comment/note at an A1 coordinate.

#### Layout, Grouping, AutoFilter & Merging

- **`ws.setColumnWidth(col: number, width: number): void`** — Sets zero-based column width in character units.
- **`ws.setRowHeight(row: number, height: number): void`** — Sets zero-based row height in points.
- **`ws.autoFit(): void`** — Automatically fits all column widths to cell contents.
- **`ws.mergeRange(range: string, value?: JsonValue | null, style?: CellStyle | null): void`** — Merges cells across `range` (e.g. `"A1:D1"`) with an optional value and style.
- **`ws.freezePanes(row: number, col: number): void`** — Freezes rows above `row` and columns left of `col`.
- **`ws.setAutofilter(range: string): void`** — Enables AutoFilter dropdowns over `range` (e.g. `"A1:D50"`).
- **`ws.groupRows(startRow: number, endRow: number): void`** — Groups rows `startRow..=endRow` into a collapsible outline.
- **`ws.groupColumns(startCol: number, endCol: number): void`** — Groups columns `startCol..=endCol` into a collapsible outline.

#### Tables, Validation, Conditional Formatting, Charts, Images, Sparklines & Print

- **`ws.addTable(range: string, options?: TableOptions | null): void`** — Adds a formatted Excel Table over `range`.
- **`ws.addConditionalFormat(range: string, options: ConditionalFormatOptions): void`** — Adds a conditional formatting rule (`twoColorScale`, `threeColorScale`, `dataBar`, `cell`, `formula`).
- **`ws.addDataValidation(range: string, options: DataValidationOptions): void`** — Adds dropdown lists or numeric/text-length validation over `range`.
- **`ws.addChart(anchor: string, options: ChartOptions): void`** — Inserts a chart (`column`, `bar`, `line`, `area`, `pie`, `doughnut`, `scatter`) anchored at `anchor`.
- **`ws.insertImage(anchor: string, bytes: Uint8Array, options?: ImageOptions | null): void`** — Inserts PNG/JPEG/GIF image bytes anchored at `anchor`.
- **`ws.addSparkline(target: string, options: SparklineOptions): void`** — Inserts a sparkline (`line`, `column`, `winLose`) inside `target` cell.
- **`ws.setPageSetup(options: PageSetupOptions): void`** — Configures print orientation, paper size, margins, fit-to-pages, headers/footers, print area, and repeat rows.

---

### `XlsxEditor` Class

Editor for existing `.xlsx` / `.xlsm` files (preserves original formatting, charts, drawings, and VBA macros). *(Requires feature `edit`.)*

- **`XlsxEditor.open(path: string): XlsxEditor`** — Opens an existing `.xlsx`/`.xlsm` file from disk (`capabilities.fs.read`).
- **`XlsxEditor.openBytes(bytes: Uint8Array): XlsxEditor`** — Opens an existing `.xlsx`/`.xlsm` from an in-memory `Uint8Array`.
- **`editor.sheetNames(): string[]`** — Lists worksheet tab names in workbook order.
- **`editor.addSheet(name: string): void`** — Adds a new empty worksheet tab.
- **`editor.cloneSheet(sourceName: string, newName: string): void`** — Clones an existing worksheet under a new tab name.
- **`editor.renameSheet(oldName: string, newName: string): void`** — Renames an existing worksheet tab.
- **`editor.removeSheet(name: string): void`** — Removes a worksheet tab by name.
- **`editor.getCell(sheetName: string, cell: string): JsonValue`** — Reads the cell value at A1 coordinate.
- **`editor.getFormula(sheetName: string, cell: string): string | null`** — Reads the formula expression at A1 coordinate, or `null`.
- **`editor.setCell(sheetName: string, cell: string, value: JsonValue): void`** — Sets cell value at A1 coordinate while preserving existing formatting.
- **`editor.setCellAt(sheetName: string, row: number, col: number, value: JsonValue): void`** — Sets cell value at zero-based `(row, col)` while preserving formatting.
- **`editor.setFormula(sheetName: string, cell: string, formula: string): void`** — Sets formula expression at A1 coordinate while preserving formatting.
- **`editor.clearCell(sheetName: string, cell: string): void`** — Clears value/formula at A1 coordinate while keeping cell formatting intact.
- **`editor.patchStyle(sheetName: string, cell: string, style: CellStyle): void`** — Patches `bold`, `italic`, `strike`, `fontName`, `fontSize`, `fontColor`, `bgColor`, `numFormat`, `wrapText`, `align`, `verticalAlign` on an existing cell without wiping other attributes.
- **`editor.insertRows(sheetName: string, rowIndex: number, count: number): void`** — Inserts `count` blank rows at zero-based `rowIndex`, shifting rows below downward.
- **`editor.removeRows(sheetName: string, rowIndex: number, count: number): void`** — Removes `count` rows starting at zero-based `rowIndex`.
- **`editor.insertColumns(sheetName: string, colIndex: number, count: number): void`** — Inserts `count` blank columns at zero-based `colIndex`.
- **`editor.removeColumns(sheetName: string, colIndex: number, count: number): void`** — Removes `count` columns starting at zero-based `colIndex`.
- **`editor.copyRow(sheetName: string, fromRow: number, toRow: number): void`** — Copies values, formulas, styles, and row height from zero-based `fromRow` to `toRow`.
- **`editor.setColumnWidth(sheetName: string, col: number, width: number): void`** — Sets zero-based column width.
- **`editor.setRowHeight(sheetName: string, row: number, height: number): void`** — Sets zero-based row height.
- **`editor.inspectPlaceholders(): string[]`** — Lists all unique `{{placeholder}}` tags found across all worksheets.
- **`editor.renderTemplate(data: JsonValue, options?: TemplateOptionsJs | null): void`** — Renders `{{placeholders}}` and `{{#array.field}}` repeating rows across all worksheets.
- **`editor.toBytes(): Uint8Array`** — Serializes the modified workbook into a `Uint8Array`.
- **`editor.save(path: string, password?: string | null): void`** — Saves the modified workbook to disk (`capabilities.fs.write`), optionally encrypted with `password`.

---

### Template Engine Syntax

Used by `Xlsx.fillTemplate`, `Xlsx.fillTemplateBytes`, and `XlsxEditor.renderTemplate`:

- **Scalar placeholders**: `{{customer}}`, `{{company.name}}`, `{{items.0.title}}`.
  - If a cell contains *only* a single placeholder (e.g. `{{total}}`) and its JSON value is a number or boolean, it is written as a native Excel number/boolean so formulas (`=SUM(...)`) work automatically while preserving the template cell's number format.
  - Mixed strings (e.g. `"Order #{{id}} for {{customer}}"`) interpolate values into text.
- **Repeating table rows**: Place `{{#arrayPath.field}}` in any cell(s) of a template row (e.g. `{{#items.name}}`, `{{#items.qty}}`, `{{#items.price}}`):
  - Special tokens inside loop rows: `{{@index}}` (0-based index), `{{@number}}` (1-based index), `{{@this}}` / `{{.}}` (primitive array element).
  - Rows below the template row (totals, footers, merged cells) automatically shift downward by `items.length - 1`.
  - Styles, borders, number formats, and row height are cloned onto every generated row.
  - Relative row formulas inside the template row (e.g. `=C2*D2`, while keeping `$D$2` locked) automatically adjust their row numbers (`=C3*D3`, `=C4*D4`, ...).
  - Empty arrays (`[]`) remove the template row when `removeEmptyLoops` is `true` (default).

---

### Types, Options & Enums

#### Metadata & Reader Types

```ts
export interface XlsxCapabilities {
  version: string;
  canRead: boolean;
  canWrite: boolean;
  canEdit: boolean;
}

export type SheetVisibility = "visible" | "hidden" | "veryHidden";

export type CellType = "empty" | "string" | "number" | "bool" | "dateTime" | "error";

export interface SheetMeta {
  name: string;
  index: number;
  visibility: SheetVisibility;
  rowCount: number;
  colCount: number;
}

export interface WorkbookMeta {
  format: string;
  sheetCount: number;
  sheets: SheetMeta[];
}

export interface MergedRange {
  startRow: number;
  startCol: number;
  endRow: number;
  endCol: number;
  a1: string;
}

export interface FormulaCell {
  row: number;
  col: number;
  a1: string;
  formula: string;
}

export interface DefinedNameInfo {
  name: string;
  formula: string;
}

export interface ReadOptionsJs {
  offset?: number;            // 0-based starting row (default: 0)
  limit?: number;             // max rows to read
  skipEmptyRows?: boolean;    // default: false
  trimTrailingEmpty?: boolean; // default: true
}
```

#### Writer & Style Types

```ts
export interface WorkbookProperties {
  title?: string;
  subject?: string;
  author?: string;
  company?: string;
  comments?: string;
}

export interface FromJsonOptions {
  sheetName?: string;     // default: "Sheet1"
  columns?: string[];     // inferred from rows when omitted
  headerStyle?: CellStyle; // default: bold with #F3F4F6 background
  autoFilter?: boolean;   // default: true
  freezeHeader?: boolean; // default: true
  autoFit?: boolean;      // default: true
}

export type HorizontalAlign =
  | "general"
  | "left"
  | "center"
  | "right"
  | "fill"
  | "justify"
  | "centerAcross"
  | "distributed";

export type VerticalAlign = "top" | "center" | "bottom" | "justify" | "distributed";

export type BorderStyle =
  | "none"
  | "thin"
  | "medium"
  | "thick"
  | "dashed"
  | "dotted"
  | "double"
  | "hair";

export type UnderlineStyle =
  | "none"
  | "single"
  | "double"
  | "singleAccounting"
  | "doubleAccounting";

export interface CellStyle {
  bold?: boolean;
  italic?: boolean;
  underline?: UnderlineStyle;
  strike?: boolean;
  fontName?: string;
  fontSize?: number;         // (0, 409]
  fontColor?: string;
  bgColor?: string;
  fgColor?: string;
  align?: HorizontalAlign;
  verticalAlign?: VerticalAlign;
  wrapText?: boolean;
  rotation?: number;         // -90..=90 or 270
  indent?: number;           // 0..=250
  shrink?: boolean;
  numFormat?: string;        // e.g. "#,##0.00", "yyyy-mm-dd", "0.0%"
  border?: BorderStyle;
  borderTop?: BorderStyle;
  borderRight?: BorderStyle;
  borderBottom?: BorderStyle;
  borderLeft?: BorderStyle;
  borderColor?: string;
  locked?: boolean;
  hidden?: boolean;
}
```

#### Tables, Validation, Conditional Formatting, Charts, Images, Sparklines, Print & Templates

```ts
export type TableTotalFunction =
  | "none"
  | "average"
  | "count"
  | "countNumbers"
  | "max"
  | "min"
  | "sum"
  | "stdDev"
  | "var";

export type TableStylePreset =
  | "light1"
  | "light9"
  | "medium2"
  | "medium6"
  | "medium9"
  | "medium15"
  | "dark1"
  | "dark2";

export interface TableColumnOptions {
  header?: string;
  totalLabel?: string;
  totalFunction?: TableTotalFunction;
}

export interface TableOptions {
  name?: string;
  style?: TableStylePreset;
  headerRow?: boolean;
  totalRow?: boolean;
  bandedRows?: boolean;
  bandedColumns?: boolean;
  firstColumn?: boolean;
  lastColumn?: boolean;
  autoFilter?: boolean;
  columns?: TableColumnOptions[];
}

export type ConditionalFormatKind =
  | "twoColorScale"
  | "threeColorScale"
  | "dataBar"
  | "cell"
  | "formula";

export type CellRuleOperator =
  | "equalTo"
  | "notEqualTo"
  | "greaterThan"
  | "greaterThanOrEqualTo"
  | "lessThan"
  | "lessThanOrEqualTo"
  | "between"
  | "notBetween";

export interface ConditionalFormatOptions {
  kind: ConditionalFormatKind;
  operator?: CellRuleOperator;
  value?: number;
  secondValue?: number;
  formula?: string;
  style?: CellStyle;
  minColor?: string;
  midColor?: string;
  maxColor?: string;
  solidFill?: boolean;
}

export type ValidationKind =
  | "list"
  | "listFormula"
  | "wholeNumber"
  | "decimal"
  | "textLength";

export type ValidationOperator =
  | "between"
  | "notBetween"
  | "equalTo"
  | "notEqualTo"
  | "greaterThan"
  | "greaterThanOrEqualTo"
  | "lessThan"
  | "lessThanOrEqualTo";

export interface DataValidationOptions {
  kind: ValidationKind;
  listItems?: string[];
  formula?: string;
  operator?: ValidationOperator;
  value?: number;
  secondValue?: number;
  inputTitle?: string;
  inputMessage?: string;
  errorTitle?: string;
  errorMessage?: string;
  ignoreBlank?: boolean;
}

export type ChartKind = "column" | "bar" | "line" | "area" | "pie" | "doughnut" | "scatter";

export type LegendPosition = "none" | "right" | "top" | "bottom" | "left";

export interface ChartSeriesOptions {
  name?: string;
  categories?: string;
  values: string;
}

export interface ChartOptions {
  kind: ChartKind;
  series: ChartSeriesOptions[];
  title?: string;
  xAxisTitle?: string;
  yAxisTitle?: string;
  width?: number;
  height?: number;
  legend?: LegendPosition;
}

export interface ImageOptions {
  scaleWidth?: number;
  scaleHeight?: number;
  altText?: string;
}

export type SparklineKind = "line" | "column" | "winLose";

export interface SparklineOptions {
  sourceSheet: string;
  dataRange: string;
  kind?: SparklineKind;
  showMarkers?: boolean;
  showHighPoint?: boolean;
  showLowPoint?: boolean;
  showNegativePoints?: boolean;
  style?: number; // 1..=36
}

export interface PageSetupOptions {
  landscape?: boolean;
  paperSize?: number; // 9 = A4, 1 = Letter
  marginLeft?: number;
  marginRight?: number;
  marginTop?: number;
  marginBottom?: number;
  fitWidthPages?: number;
  fitHeightPages?: number;
  printGridlines?: boolean;
  centerHorizontally?: boolean;
  header?: string;
  footer?: string;
  printArea?: string;
  repeatRows?: number[]; // [startRow, endRow]
}

export interface TemplateOptionsJs {
  clearMissing?: boolean;     // default: true
  removeEmptyLoops?: boolean; // default: true
}
```

---

## Pure Rust API Reference

When used as a Rust crate (with or without the `nsh` feature):

- **`nsh_xlsx::engine_info() -> XlsxCapabilities`**
- **`nsh_xlsx::address`**: `MAX_ROW`, `MAX_COL`, `CellAddress::{new, parse, to_a1}`, `RangeRef::{from_coords, parse, to_a1, row_count, col_count, contains}`, `col_to_name`, `name_to_col`
- **`nsh_xlsx::error`**: `XlsxError::{AccessDenied, InvalidArgument, Unsupported, Io, Format}`, `XlsxError::code()`
- **`nsh_xlsx::types`**: `CellValue::{Empty, String, Number, Bool, DateTime, Error}` (`cell_type`, `is_empty`, `as_str`, `as_f64`, `as_bool`, `to_json`, `from_json`), `CellType`, `SheetVisibility`, `MergedRange`, `SheetMeta`, `WorkbookMeta`
- **`nsh_xlsx::style`**: `CellStyle` (`to_format` under `write`), `parse_color` (under `write`), `HorizontalAlign`, `VerticalAlign`, `BorderStyle`, `UnderlineStyle`
- **`nsh_xlsx::reader`** *(feature `read`)*: `WorkbookReader::{open_path, open_bytes, format, sheet_names, workbook_meta, read_sheet, read_range, read_cell, read_as_objects, read_formulas, merged_cells, defined_names, to_csv}`, `ReadOptions`, `FormulaCell`, `DefinedNameInfo`
- **`nsh_xlsx::writer`** *(feature `write`)*: `WorkbookWriter`, `WorksheetHandle` (all cell, style, layout, table, conditional format, validation, chart, image, sparkline, and page-setup methods), `build_from_json_objects`, `build_from_csv`, `WorkbookProperties`, `FromJsonOptions`, `writer::advanced::*`
- **`nsh_xlsx::editor`** *(feature `edit`)*: `WorkbookEditor::{open_path, open_bytes, sheet_names, add_sheet, clone_sheet, rename_sheet, remove_sheet, get_cell, get_formula, set_cell, set_formula, clear_cell, patch_style, insert_rows, remove_rows, insert_columns, remove_columns, copy_row, set_column_width, set_row_height, to_bytes, save_path, render_template, inspect_template_placeholders}`, `merge_workbooks_bytes`, `editor::template::TemplateOptions`
- **`nsh_xlsx::fs_guard`** *(feature `nsh`)*: `authorize_path`, `lexical_clean`, `is_within_root`

---

## Error Codes

Errors returned to JavaScript/TypeScript carry machine-readable `.code` properties (and `XlsxError::code()` in Rust):

| Code | Meaning |
| :--- | :--- |
| `ERR_ACCESS_DENIED` | Path is not authorized under `capabilities.fs.read` or `capabilities.fs.write`. |
| `ERR_INVALID_ARGUMENT` | Invalid A1 address/range, sheet name, color, index, or option value. |
| `ERR_UNSUPPORTED` | Native filesystem path API called on a target without native file access (e.g. Web). |
| `ERR_IO` | Underlying OS file I/O failure. |
| `ERR_XLSX_FORMAT` | Invalid/corrupted spreadsheet container or underlying engine error. |

---

## License

MIT