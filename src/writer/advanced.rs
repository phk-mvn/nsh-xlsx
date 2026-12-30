#[cfg(feature = "nsh")]
use nsh_core::prelude::*;
use rust_xlsxwriter::{
    Chart, ChartLegendPosition, ChartType, ConditionalFormat2ColorScale,
    ConditionalFormat3ColorScale, ConditionalFormatCell, ConditionalFormatCellRule,
    ConditionalFormatDataBar, ConditionalFormatFormula, DataValidation, DataValidationRule,
    Formula, Image, Sparkline, SparklineType, Table, TableColumn, TableFunction, TableStyle,
};
use serde::{Deserialize, Serialize};

use crate::address::{CellAddress, RangeRef};
use crate::error::XlsxError;
use crate::style::{CellStyle, parse_color};
use crate::writer::{WorksheetHandle, map_writer_err, to_u16_col};

/// Built-in Excel table subtotal function.
#[cfg_attr(feature = "nsh", derive(PropEnum))]
#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum TableTotalFunction {
    None,
    Average,
    Count,
    CountNumbers,
    Max,
    Min,
    Sum,
    StdDev,
    Var,
}

impl From<TableTotalFunction> for TableFunction {
    fn from(v: TableTotalFunction) -> Self {
        match v {
            TableTotalFunction::None => Self::None,
            TableTotalFunction::Average => Self::Average,
            TableTotalFunction::Count => Self::Count,
            TableTotalFunction::CountNumbers => Self::CountNumbers,
            TableTotalFunction::Max => Self::Max,
            TableTotalFunction::Min => Self::Min,
            TableTotalFunction::Sum => Self::Sum,
            TableTotalFunction::StdDev => Self::StdDev,
            TableTotalFunction::Var => Self::Var,
        }
    }
}

/// Column configuration inside an Excel Table.
#[cfg_attr(feature = "nsh", derive(JsObject))]
#[derive(Debug, Clone, Default, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct TableColumnOptions {
    /// Optional header caption override.
    pub header: Option<String>,
    /// Label text placed in the total row for this column.
    pub total_label: Option<String>,
    /// Subtotal function applied in the total row.
    pub total_function: Option<TableTotalFunction>,
}

/// Excel Table style preset (`"medium2"`, `"medium9"`, `"light1"`, `"dark1"`, etc.).
#[cfg_attr(feature = "nsh", derive(PropEnum))]
#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum TableStylePreset {
    Light1,
    Light9,
    Medium2,
    Medium6,
    Medium9,
    Medium15,
    Dark1,
    Dark2,
}

impl From<TableStylePreset> for TableStyle {
    fn from(v: TableStylePreset) -> Self {
        match v {
            TableStylePreset::Light1 => Self::Light1,
            TableStylePreset::Light9 => Self::Light9,
            TableStylePreset::Medium2 => Self::Medium2,
            TableStylePreset::Medium6 => Self::Medium6,
            TableStylePreset::Medium9 => Self::Medium9,
            TableStylePreset::Medium15 => Self::Medium15,
            TableStylePreset::Dark1 => Self::Dark1,
            TableStylePreset::Dark2 => Self::Dark2,
        }
    }
}

/// Configuration for creating a structured Excel Table over a range.
#[cfg_attr(feature = "nsh", derive(JsObject))]
#[derive(Debug, Clone, Default, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct TableOptions {
    /// Optional table name (must be unique and valid in Excel).
    pub name: Option<String>,
    /// Built-in visual table style preset.
    pub style: Option<TableStylePreset>,
    /// Shows header row (defaults to `true`).
    pub header_row: Option<bool>,
    /// Shows bottom total row.
    pub total_row: Option<bool>,
    /// Alternates row background shading.
    pub banded_rows: Option<bool>,
    /// Alternates column background shading.
    pub banded_columns: Option<bool>,
    /// Highlights the first column.
    pub first_column: Option<bool>,
    /// Highlights the last column.
    pub last_column: Option<bool>,
    /// Enables autofilter dropdowns on headers.
    pub auto_filter: Option<bool>,
    /// Per-column header and subtotal options.
    pub columns: Option<Vec<TableColumnOptions>>,
}

/// Kind of conditional formatting rule.
#[cfg_attr(feature = "nsh", derive(PropEnum))]
#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum ConditionalFormatKind {
    TwoColorScale,
    ThreeColorScale,
    DataBar,
    Cell,
    Formula,
}

/// Comparison operator for `cell` conditional formatting rules.
#[cfg_attr(feature = "nsh", derive(PropEnum))]
#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum CellRuleOperator {
    EqualTo,
    NotEqualTo,
    GreaterThan,
    GreaterThanOrEqualTo,
    LessThan,
    LessThanOrEqualTo,
    Between,
    NotBetween,
}

/// Conditional formatting rule options.
#[cfg_attr(feature = "nsh", derive(JsObject))]
#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct ConditionalFormatOptions {
    /// Rule kind (`"twoColorScale"`, `"threeColorScale"`, `"dataBar"`, `"cell"`, `"formula"`).
    pub kind: ConditionalFormatKind,
    /// Comparison operator for `kind = "cell"`.
    pub operator: Option<CellRuleOperator>,
    /// Primary numeric threshold (used by `cell` rules).
    pub value: Option<f64>,
    /// Secondary numeric threshold (used by `between` / `notBetween`).
    pub second_value: Option<f64>,
    /// Formula expression (used by `kind = "formula"`).
    pub formula: Option<String>,
    /// Style applied when `cell` or `formula` rule matches.
    pub style: Option<CellStyle>,
    /// Minimum/fill color (`#RRGGBB` or color name).
    pub min_color: Option<String>,
    /// Midpoint color for 3-color scales.
    pub mid_color: Option<String>,
    /// Maximum color for 2/3-color scales or border color for data bars.
    pub max_color: Option<String>,
    /// Uses solid fill instead of gradient for data bars.
    pub solid_fill: Option<bool>,
}

/// Kind of data validation constraint.
#[cfg_attr(feature = "nsh", derive(PropEnum))]
#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum ValidationKind {
    List,
    ListFormula,
    WholeNumber,
    Decimal,
    TextLength,
}

/// Numeric comparison rule for data validation.
#[cfg_attr(feature = "nsh", derive(PropEnum))]
#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum ValidationOperator {
    Between,
    NotBetween,
    EqualTo,
    NotEqualTo,
    GreaterThan,
    GreaterThanOrEqualTo,
    LessThan,
    LessThanOrEqualTo,
}

/// Data validation rule and prompt configuration.
#[cfg_attr(feature = "nsh", derive(JsObject))]
#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct DataValidationOptions {
    /// Validation kind (`"list"`, `"listFormula"`, `"wholeNumber"`, `"decimal"`, `"textLength"`).
    pub kind: ValidationKind,
    /// Dropdown items for `kind = "list"`.
    pub list_items: Option<Vec<String>>,
    /// Source formula (e.g. `"=Lists!$A$1:$A$10"`) for `kind = "listFormula"`.
    pub formula: Option<String>,
    /// Comparison operator for numeric/text-length validations.
    pub operator: Option<ValidationOperator>,
    /// Primary comparison threshold.
    pub value: Option<f64>,
    /// Secondary comparison threshold (for `between` / `notBetween`).
    pub second_value: Option<f64>,
    /// Input prompt dialog title.
    pub input_title: Option<String>,
    /// Input prompt dialog body.
    pub input_message: Option<String>,
    /// Error alert dialog title.
    pub error_title: Option<String>,
    /// Error alert dialog body.
    pub error_message: Option<String>,
    /// Allows empty cells (defaults to `true`).
    pub ignore_blank: Option<bool>,
}

/// Supported chart types.
#[cfg_attr(feature = "nsh", derive(PropEnum))]
#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum ChartKind {
    Column,
    Bar,
    Line,
    Area,
    Pie,
    Doughnut,
    Scatter,
}

impl From<ChartKind> for ChartType {
    fn from(v: ChartKind) -> Self {
        match v {
            ChartKind::Column => Self::Column,
            ChartKind::Bar => Self::Bar,
            ChartKind::Line => Self::Line,
            ChartKind::Area => Self::Area,
            ChartKind::Pie => Self::Pie,
            ChartKind::Doughnut => Self::Doughnut,
            ChartKind::Scatter => Self::Scatter,
        }
    }
}

/// Legend placement inside a chart.
#[cfg_attr(feature = "nsh", derive(PropEnum))]
#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum LegendPosition {
    None,
    Right,
    Top,
    Bottom,
    Left,
}

/// Single chart data series specification.
#[cfg_attr(feature = "nsh", derive(JsObject))]
#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct ChartSeriesOptions {
    /// Optional series name (plain text or formula like `"=Sheet1!$B$1"`).
    pub name: Option<String>,
    /// Optional category labels range (e.g. `"Sheet1!$A$2:$A$10"`).
    pub categories: Option<String>,
    /// Required values range (e.g. `"Sheet1!$B$2:$B$10"`).
    pub values: String,
}

/// Chart configuration and placement options.
#[cfg_attr(feature = "nsh", derive(JsObject))]
#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct ChartOptions {
    /// Chart visualization type.
    pub kind: ChartKind,
    /// Data series plotted on the chart.
    pub series: Vec<ChartSeriesOptions>,
    /// Optional chart title.
    pub title: Option<String>,
    /// Optional X-axis label.
    pub x_axis_title: Option<String>,
    /// Optional Y-axis label.
    pub y_axis_title: Option<String>,
    /// Chart width in pixels.
    pub width: Option<u32>,
    /// Chart height in pixels.
    pub height: Option<u32>,
    /// Legend placement.
    pub legend: Option<LegendPosition>,
}

/// Image insertion scaling and metadata options.
#[cfg_attr(feature = "nsh", derive(JsObject))]
#[derive(Debug, Clone, Default, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct ImageOptions {
    /// Horizontal scale factor (e.g. `0.5` for 50%).
    pub scale_width: Option<f64>,
    /// Vertical scale factor (e.g. `0.5` for 50%).
    pub scale_height: Option<f64>,
    /// Accessibility alternative text.
    pub alt_text: Option<String>,
}

/// Sparkline visualization type.
#[cfg_attr(feature = "nsh", derive(PropEnum))]
#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum SparklineKind {
    Line,
    Column,
    WinLose,
}

impl From<SparklineKind> for SparklineType {
    fn from(v: SparklineKind) -> Self {
        match v {
            SparklineKind::Line => Self::Line,
            SparklineKind::Column => Self::Column,
            SparklineKind::WinLose => Self::WinLose,
        }
    }
}

/// Sparkline configuration referencing a worksheet data range.
#[cfg_attr(feature = "nsh", derive(JsObject))]
#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct SparklineOptions {
    /// Source worksheet name containing the data.
    pub source_sheet: String,
    /// Source data range in A1 notation (e.g. `"B2:F2"`).
    pub data_range: String,
    /// Sparkline style (`"line"`, `"column"`, `"winLose"`).
    pub kind: Option<SparklineKind>,
    /// Highlights individual points on line sparklines.
    pub show_markers: Option<bool>,
    /// Highlights highest value point.
    pub show_high_point: Option<bool>,
    /// Highlights lowest value point.
    pub show_low_point: Option<bool>,
    /// Highlights negative values.
    pub show_negative_points: Option<bool>,
    /// Built-in Excel sparkline style index (`1..=36`).
    pub style: Option<u16>,
}

/// Worksheet print and page layout configuration.
#[cfg_attr(feature = "nsh", derive(JsObject))]
#[derive(Debug, Clone, Default, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct PageSetupOptions {
    /// Sets landscape orientation when `true`, portrait when `false`.
    pub landscape: Option<bool>,
    /// Excel paper size code (`9` = A4, `1` = Letter).
    pub paper_size: Option<u16>,
    /// Left margin in inches.
    pub margin_left: Option<f64>,
    /// Right margin in inches.
    pub margin_right: Option<f64>,
    /// Top margin in inches.
    pub margin_top: Option<f64>,
    /// Bottom margin in inches.
    pub margin_bottom: Option<f64>,
    /// Fit printed output width to N pages (`0` = automatic).
    pub fit_width_pages: Option<u16>,
    /// Fit printed output height to N pages (`0` = automatic).
    pub fit_height_pages: Option<u16>,
    /// Prints worksheet gridlines when `true`.
    pub print_gridlines: Option<bool>,
    /// Centers content horizontally on printed page.
    pub center_horizontally: Option<bool>,
    /// Print header string (supports `&L`, `&C`, `&R`, `&[Page]`, `&[Pages]`).
    pub header: Option<String>,
    /// Print footer string.
    pub footer: Option<String>,
    /// Explicit A1 print area (e.g. `"A1:H40"`).
    pub print_area: Option<String>,
    /// Zero-based start/end rows repeated at the top of each printed page.
    pub repeat_rows: Option<Vec<u32>>,
}

impl WorksheetHandle {
    /// Adds a formatted Excel Table over `range`.
    pub fn add_table(&self, range: RangeRef, opts: &TableOptions) -> Result<(), XlsxError> {
        let mut table = Table::new();
        if let Some(ref name) = opts.name {
            table = table.set_name(name);
        }
        if let Some(style) = opts.style {
            table = table.set_style(style.into());
        }
        if let Some(v) = opts.header_row {
            table = table.set_header_row(v);
        }
        if let Some(v) = opts.total_row {
            table = table.set_total_row(v);
        }
        if let Some(v) = opts.banded_rows {
            table = table.set_banded_rows(v);
        }
        if let Some(v) = opts.banded_columns {
            table = table.set_banded_columns(v);
        }
        if let Some(v) = opts.first_column {
            table = table.set_first_column(v);
        }
        if let Some(v) = opts.last_column {
            table = table.set_last_column(v);
        }
        if let Some(v) = opts.auto_filter {
            table = table.set_autofilter(v);
        }
        if let Some(ref cols) = opts.columns {
            let built: Vec<TableColumn> = cols
                .iter()
                .map(|c| {
                    let mut col = TableColumn::new();
                    if let Some(ref h) = c.header {
                        col = col.set_header(h);
                    }
                    if let Some(ref lbl) = c.total_label {
                        col = col.set_total_label(lbl);
                    }
                    if let Some(func) = c.total_function {
                        col = col.set_total_function(func.into());
                    }
                    col
                })
                .collect();
            table = table.set_columns(&built);
        }

        let c1 = to_u16_col(range.start.col)?;
        let c2 = to_u16_col(range.end.col)?;
        self.with_sheet(|ws| {
            ws.add_table(range.start.row, c1, range.end.row, c2, &table)
                .map_err(map_writer_err)?;
            Ok(())
        })
    }

    /// Adds a conditional formatting rule over `range`.
    pub fn add_conditional_format(
        &self,
        range: RangeRef,
        opts: &ConditionalFormatOptions,
    ) -> Result<(), XlsxError> {
        let c1 = to_u16_col(range.start.col)?;
        let c2 = to_u16_col(range.end.col)?;
        let r1 = range.start.row;
        let r2 = range.end.row;

        match opts.kind {
            ConditionalFormatKind::TwoColorScale => {
                let mut cf = ConditionalFormat2ColorScale::new();
                if let Some(ref c) = opts.min_color {
                    cf = cf.set_minimum_color(parse_color(c)?);
                }
                if let Some(ref c) = opts.max_color {
                    cf = cf.set_maximum_color(parse_color(c)?);
                }
                self.with_sheet(|ws| {
                    ws.add_conditional_format(r1, c1, r2, c2, &cf)
                        .map_err(map_writer_err)?;
                    Ok(())
                })
            }
            ConditionalFormatKind::ThreeColorScale => {
                let mut cf = ConditionalFormat3ColorScale::new();
                if let Some(ref c) = opts.min_color {
                    cf = cf.set_minimum_color(parse_color(c)?);
                }
                if let Some(ref c) = opts.mid_color {
                    cf = cf.set_midpoint_color(parse_color(c)?);
                }
                if let Some(ref c) = opts.max_color {
                    cf = cf.set_maximum_color(parse_color(c)?);
                }
                self.with_sheet(|ws| {
                    ws.add_conditional_format(r1, c1, r2, c2, &cf)
                        .map_err(map_writer_err)?;
                    Ok(())
                })
            }
            ConditionalFormatKind::DataBar => {
                let mut cf = ConditionalFormatDataBar::new();
                if let Some(ref c) = opts.min_color {
                    cf = cf.set_fill_color(parse_color(c)?);
                }
                if let Some(ref c) = opts.max_color {
                    cf = cf.set_border_color(parse_color(c)?);
                }
                if let Some(solid) = opts.solid_fill {
                    cf = cf.set_solid_fill(solid);
                }
                self.with_sheet(|ws| {
                    ws.add_conditional_format(r1, c1, r2, c2, &cf)
                        .map_err(map_writer_err)?;
                    Ok(())
                })
            }
            ConditionalFormatKind::Cell => {
                let op = opts.operator.ok_or_else(|| {
                    XlsxError::InvalidArgument(
                        "operator is required for conditional format kind 'cell'".into(),
                    )
                })?;
                let v1 = opts.value.ok_or_else(|| {
                    XlsxError::InvalidArgument(
                        "value is required for conditional format kind 'cell'".into(),
                    )
                })?;
                let rule = match op {
                    CellRuleOperator::EqualTo => ConditionalFormatCellRule::EqualTo(v1),
                    CellRuleOperator::NotEqualTo => ConditionalFormatCellRule::NotEqualTo(v1),
                    CellRuleOperator::GreaterThan => ConditionalFormatCellRule::GreaterThan(v1),
                    CellRuleOperator::GreaterThanOrEqualTo => {
                        ConditionalFormatCellRule::GreaterThanOrEqualTo(v1)
                    }
                    CellRuleOperator::LessThan => ConditionalFormatCellRule::LessThan(v1),
                    CellRuleOperator::LessThanOrEqualTo => {
                        ConditionalFormatCellRule::LessThanOrEqualTo(v1)
                    }
                    CellRuleOperator::Between => {
                        let v2 = opts.second_value.ok_or_else(|| {
                            XlsxError::InvalidArgument(
                                "secondValue is required for 'between'".into(),
                            )
                        })?;
                        ConditionalFormatCellRule::Between(v1, v2)
                    }
                    CellRuleOperator::NotBetween => {
                        let v2 = opts.second_value.ok_or_else(|| {
                            XlsxError::InvalidArgument(
                                "secondValue is required for 'notBetween'".into(),
                            )
                        })?;
                        ConditionalFormatCellRule::NotBetween(v1, v2)
                    }
                };
                let mut cf = ConditionalFormatCell::new().set_rule(rule);
                if let Some(ref style) = opts.style {
                    cf = cf.set_format(style.to_format()?);
                }
                self.with_sheet(|ws| {
                    ws.add_conditional_format(r1, c1, r2, c2, &cf)
                        .map_err(map_writer_err)?;
                    Ok(())
                })
            }
            ConditionalFormatKind::Formula => {
                let expr = opts.formula.as_deref().ok_or_else(|| {
                    XlsxError::InvalidArgument(
                        "formula is required for conditional format kind 'formula'".into(),
                    )
                })?;
                let mut cf = ConditionalFormatFormula::new().set_rule(Formula::new(expr));
                if let Some(ref style) = opts.style {
                    cf = cf.set_format(style.to_format()?);
                }
                self.with_sheet(|ws| {
                    ws.add_conditional_format(r1, c1, r2, c2, &cf)
                        .map_err(map_writer_err)?;
                    Ok(())
                })
            }
        }
    }

    /// Adds a data validation rule (dropdown list, numeric/text limits) over `range`.
    pub fn add_data_validation(
        &self,
        range: RangeRef,
        opts: &DataValidationOptions,
    ) -> Result<(), XlsxError> {
        let mut dv = DataValidation::new();

        match opts.kind {
            ValidationKind::List => {
                let items = opts.list_items.as_ref().ok_or_else(|| {
                    XlsxError::InvalidArgument(
                        "listItems is required for validation kind 'list'".into(),
                    )
                })?;
                let refs: Vec<&str> = items.iter().map(String::as_str).collect();
                dv = dv.allow_list_strings(&refs).map_err(map_writer_err)?;
            }
            ValidationKind::ListFormula => {
                let expr = opts.formula.as_deref().ok_or_else(|| {
                    XlsxError::InvalidArgument(
                        "formula is required for validation kind 'listFormula'".into(),
                    )
                })?;
                dv = dv.allow_list_formula(Formula::new(expr));
            }
            ValidationKind::WholeNumber => {
                let rule = build_int_validation_rule(opts)?;
                dv = dv.allow_whole_number(rule);
            }
            ValidationKind::Decimal => {
                let rule = build_float_validation_rule(opts)?;
                dv = dv.allow_decimal_number(rule);
            }
            ValidationKind::TextLength => {
                let rule = build_u32_validation_rule(opts)?;
                dv = dv.allow_text_length(rule);
            }
        }

        if let Some(ref title) = opts.input_title {
            dv = dv.set_input_title(title).map_err(map_writer_err)?;
        }
        if let Some(ref msg) = opts.input_message {
            dv = dv.set_input_message(msg).map_err(map_writer_err)?;
        }
        if let Some(ref title) = opts.error_title {
            dv = dv.set_error_title(title).map_err(map_writer_err)?;
        }
        if let Some(ref msg) = opts.error_message {
            dv = dv.set_error_message(msg).map_err(map_writer_err)?;
        }
        if let Some(ignore) = opts.ignore_blank {
            dv = dv.ignore_blank(ignore);
        }

        let c1 = to_u16_col(range.start.col)?;
        let c2 = to_u16_col(range.end.col)?;
        self.with_sheet(|ws| {
            ws.add_data_validation(range.start.row, c1, range.end.row, c2, &dv)
                .map_err(map_writer_err)?;
            Ok(())
        })
    }

    /// Inserts a chart anchored at `anchor`.
    pub fn add_chart(&self, anchor: CellAddress, opts: &ChartOptions) -> Result<(), XlsxError> {
        if opts.series.is_empty() {
            return Err(XlsxError::InvalidArgument(
                "chart requires at least one series".into(),
            ));
        }

        let mut chart = Chart::new(opts.kind.into());
        if let Some(ref title) = opts.title {
            chart.title().set_name(title);
        }
        if let Some(ref x_title) = opts.x_axis_title {
            chart.x_axis().set_name(x_title);
        }
        if let Some(ref y_title) = opts.y_axis_title {
            chart.y_axis().set_name(y_title);
        }
        if let Some(w) = opts.width {
            chart.set_width(w);
        }
        if let Some(h) = opts.height {
            chart.set_height(h);
        }
        if let Some(legend) = opts.legend {
            match legend {
                LegendPosition::None => {
                    chart.legend().set_hidden();
                }
                LegendPosition::Right => {
                    chart.legend().set_position(ChartLegendPosition::Right);
                }
                LegendPosition::Top => {
                    chart.legend().set_position(ChartLegendPosition::Top);
                }
                LegendPosition::Bottom => {
                    chart.legend().set_position(ChartLegendPosition::Bottom);
                }
                LegendPosition::Left => {
                    chart.legend().set_position(ChartLegendPosition::Left);
                }
            }
        }

        for item in &opts.series {
            let s = chart.add_series();
            s.set_values(item.values.as_str());
            if let Some(ref cats) = item.categories {
                s.set_categories(cats.as_str());
            }
            if let Some(ref name) = item.name {
                s.set_name(name.as_str());
            }
        }

        let col = to_u16_col(anchor.col)?;
        self.with_sheet(|ws| {
            ws.insert_chart(anchor.row, col, &chart)
                .map_err(map_writer_err)?;
            Ok(())
        })
    }

    /// Inserts an image from raw bytes (PNG, JPEG, GIF) at `anchor`.
    pub fn insert_image(
        &self,
        anchor: CellAddress,
        bytes: &[u8],
        opts: Option<&ImageOptions>,
    ) -> Result<(), XlsxError> {
        let mut img = Image::new_from_buffer(bytes).map_err(map_writer_err)?;
        if let Some(o) = opts {
            if let Some(sw) = o.scale_width {
                img = img.set_scale_width(sw);
            }
            if let Some(sh) = o.scale_height {
                img = img.set_scale_height(sh);
            }
            if let Some(ref alt) = o.alt_text {
                img = img.set_alt_text(alt);
            }
        }

        let col = to_u16_col(anchor.col)?;
        self.with_sheet(|ws| {
            ws.insert_image(anchor.row, col, &img)
                .map_err(map_writer_err)?;
            Ok(())
        })
    }

    /// Adds a sparkline into `target` cell.
    pub fn add_sparkline(
        &self,
        target: CellAddress,
        opts: &SparklineOptions,
    ) -> Result<(), XlsxError> {
        let data_range = RangeRef::parse(&opts.data_range)?;
        let c1 = to_u16_col(data_range.start.col)?;
        let c2 = to_u16_col(data_range.end.col)?;

        let mut spark = Sparkline::new().set_range((
            opts.source_sheet.as_str(),
            data_range.start.row,
            c1,
            data_range.end.row,
            c2,
        ));

        if let Some(kind) = opts.kind {
            spark = spark.set_type(kind.into());
        }
        if let Some(v) = opts.show_markers {
            spark = spark.show_markers(v);
        }
        if let Some(v) = opts.show_high_point {
            spark = spark.show_high_point(v);
        }
        if let Some(v) = opts.show_low_point {
            spark = spark.show_low_point(v);
        }
        if let Some(v) = opts.show_negative_points {
            spark = spark.show_negative_points(v);
        }
        if let Some(style_idx) = opts.style {
            if style_idx > 36 {
                return Err(XlsxError::InvalidArgument(format!(
                    "sparkline style {style_idx} must be within 1..=36"
                )));
            }
            spark = spark.set_style(style_idx as u8);
        }

        let target_col = to_u16_col(target.col)?;
        self.with_sheet(|ws| {
            ws.add_sparkline(target.row, target_col, &spark)
                .map_err(map_writer_err)?;
            Ok(())
        })
    }

    /// Configures worksheet print layout, margins, headers, and footers.
    pub fn set_page_setup(&self, opts: &PageSetupOptions) -> Result<(), XlsxError> {
        let print_area = opts
            .print_area
            .as_deref()
            .map(RangeRef::parse)
            .transpose()?;

        self.with_sheet(|ws| {
            if let Some(landscape) = opts.landscape {
                if landscape {
                    ws.set_landscape();
                } else {
                    ws.set_portrait();
                }
            }
            if let Some(paper) = opts.paper_size {
                if paper > u8::MAX as u16 {
                    return Err(XlsxError::InvalidArgument(format!(
                        "paperSize {paper} must fit in 0..=255"
                    )));
                }
                ws.set_paper_size(paper as u8);
            }
            if opts.margin_left.is_some()
                || opts.margin_right.is_some()
                || opts.margin_top.is_some()
                || opts.margin_bottom.is_some()
            {
                ws.set_margins(
                    opts.margin_left.unwrap_or(0.7),
                    opts.margin_right.unwrap_or(0.7),
                    opts.margin_top.unwrap_or(0.75),
                    opts.margin_bottom.unwrap_or(0.75),
                    0.3,
                    0.3,
                );
            }
            if opts.fit_width_pages.is_some() || opts.fit_height_pages.is_some() {
                ws.set_print_fit_to_pages(
                    opts.fit_width_pages.unwrap_or(1),
                    opts.fit_height_pages.unwrap_or(0),
                );
            }
            if let Some(gridlines) = opts.print_gridlines {
                ws.set_print_gridlines(gridlines);
            }
            if let Some(center) = opts.center_horizontally {
                ws.set_print_center_horizontally(center);
            }
            if let Some(ref header) = opts.header {
                ws.set_header(header);
            }
            if let Some(ref footer) = opts.footer {
                ws.set_footer(footer);
            }
            if let Some(area) = print_area {
                let c1 = to_u16_col(area.start.col)?;
                let c2 = to_u16_col(area.end.col)?;
                ws.set_print_area(area.start.row, c1, area.end.row, c2)
                    .map_err(map_writer_err)?;
            }
            if let Some(ref rows) = opts.repeat_rows
                && rows.len() == 2
            {
                ws.set_repeat_rows(rows[0], rows[1])
                    .map_err(map_writer_err)?;
            }
            Ok(())
        })
    }
}

fn build_int_validation_rule(
    opts: &DataValidationOptions,
) -> Result<DataValidationRule<i32>, XlsxError> {
    let op = opts.operator.ok_or_else(|| {
        XlsxError::InvalidArgument("operator is required for wholeNumber validation".into())
    })?;
    let v1 = opts.value.ok_or_else(|| {
        XlsxError::InvalidArgument("value is required for wholeNumber validation".into())
    })? as i32;

    Ok(match op {
        ValidationOperator::EqualTo => DataValidationRule::EqualTo(v1),
        ValidationOperator::NotEqualTo => DataValidationRule::NotEqualTo(v1),
        ValidationOperator::GreaterThan => DataValidationRule::GreaterThan(v1),
        ValidationOperator::GreaterThanOrEqualTo => DataValidationRule::GreaterThanOrEqualTo(v1),
        ValidationOperator::LessThan => DataValidationRule::LessThan(v1),
        ValidationOperator::LessThanOrEqualTo => DataValidationRule::LessThanOrEqualTo(v1),
        ValidationOperator::Between => {
            let v2 = opts.second_value.ok_or_else(|| {
                XlsxError::InvalidArgument("secondValue is required for 'between'".into())
            })? as i32;
            DataValidationRule::Between(v1, v2)
        }
        ValidationOperator::NotBetween => {
            let v2 = opts.second_value.ok_or_else(|| {
                XlsxError::InvalidArgument("secondValue is required for 'notBetween'".into())
            })? as i32;
            DataValidationRule::NotBetween(v1, v2)
        }
    })
}

fn build_float_validation_rule(
    opts: &DataValidationOptions,
) -> Result<DataValidationRule<f64>, XlsxError> {
    let op = opts.operator.ok_or_else(|| {
        XlsxError::InvalidArgument("operator is required for decimal validation".into())
    })?;
    let v1 = opts.value.ok_or_else(|| {
        XlsxError::InvalidArgument("value is required for decimal validation".into())
    })?;

    Ok(match op {
        ValidationOperator::EqualTo => DataValidationRule::EqualTo(v1),
        ValidationOperator::NotEqualTo => DataValidationRule::NotEqualTo(v1),
        ValidationOperator::GreaterThan => DataValidationRule::GreaterThan(v1),
        ValidationOperator::GreaterThanOrEqualTo => DataValidationRule::GreaterThanOrEqualTo(v1),
        ValidationOperator::LessThan => DataValidationRule::LessThan(v1),
        ValidationOperator::LessThanOrEqualTo => DataValidationRule::LessThanOrEqualTo(v1),
        ValidationOperator::Between => {
            let v2 = opts.second_value.ok_or_else(|| {
                XlsxError::InvalidArgument("secondValue is required for 'between'".into())
            })?;
            DataValidationRule::Between(v1, v2)
        }
        ValidationOperator::NotBetween => {
            let v2 = opts.second_value.ok_or_else(|| {
                XlsxError::InvalidArgument("secondValue is required for 'notBetween'".into())
            })?;
            DataValidationRule::NotBetween(v1, v2)
        }
    })
}

fn build_u32_validation_rule(
    opts: &DataValidationOptions,
) -> Result<DataValidationRule<u32>, XlsxError> {
    let op = opts.operator.ok_or_else(|| {
        XlsxError::InvalidArgument("operator is required for textLength validation".into())
    })?;
    let v1 = opts.value.ok_or_else(|| {
        XlsxError::InvalidArgument("value is required for textLength validation".into())
    })? as u32;

    Ok(match op {
        ValidationOperator::EqualTo => DataValidationRule::EqualTo(v1),
        ValidationOperator::NotEqualTo => DataValidationRule::NotEqualTo(v1),
        ValidationOperator::GreaterThan => DataValidationRule::GreaterThan(v1),
        ValidationOperator::GreaterThanOrEqualTo => DataValidationRule::GreaterThanOrEqualTo(v1),
        ValidationOperator::LessThan => DataValidationRule::LessThan(v1),
        ValidationOperator::LessThanOrEqualTo => DataValidationRule::LessThanOrEqualTo(v1),
        ValidationOperator::Between => {
            let v2 = opts.second_value.ok_or_else(|| {
                XlsxError::InvalidArgument("secondValue is required for 'between'".into())
            })? as u32;
            DataValidationRule::Between(v1, v2)
        }
        ValidationOperator::NotBetween => {
            let v2 = opts.second_value.ok_or_else(|| {
                XlsxError::InvalidArgument("secondValue is required for 'notBetween'".into())
            })? as u32;
            DataValidationRule::NotBetween(v1, v2)
        }
    })
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::types::CellValue;
    use crate::writer::WorkbookWriter;

    #[test]
    fn builds_table_validation_cf_chart_sparkline_and_page_setup() {
        let wb = WorkbookWriter::new();
        let ws = wb.add_sheet(Some("Analytics")).unwrap();

        ws.write_row(
            0,
            0,
            &[
                CellValue::from("Month"),
                CellValue::from("Revenue"),
                CellValue::from("Status"),
            ],
            None,
        )
        .unwrap();
        ws.write_row(
            1,
            0,
            &[
                CellValue::from("Jan"),
                CellValue::from(1200),
                CellValue::from("Paid"),
            ],
            None,
        )
        .unwrap();
        ws.write_row(
            2,
            0,
            &[
                CellValue::from("Feb"),
                CellValue::from(1850),
                CellValue::from("Pending"),
            ],
            None,
        )
        .unwrap();

        ws.add_table(
            RangeRef::parse("A1:C3").unwrap(),
            &TableOptions {
                name: Some("SalesTable".into()),
                style: Some(TableStylePreset::Medium9),
                banded_rows: Some(true),
                ..Default::default()
            },
        )
        .unwrap();

        ws.add_conditional_format(
            RangeRef::parse("B2:B3").unwrap(),
            &ConditionalFormatOptions {
                kind: ConditionalFormatKind::DataBar,
                operator: None,
                value: None,
                second_value: None,
                formula: None,
                style: None,
                min_color: Some("#3B82F6".into()),
                mid_color: None,
                max_color: Some("#1D4ED8".into()),
                solid_fill: Some(true),
            },
        )
        .unwrap();

        ws.add_data_validation(
            RangeRef::parse("C2:C3").unwrap(),
            &DataValidationOptions {
                kind: ValidationKind::List,
                list_items: Some(vec!["Paid".into(), "Pending".into(), "Cancelled".into()]),
                formula: None,
                operator: None,
                value: None,
                second_value: None,
                input_title: Some("Status".into()),
                input_message: Some("Choose order status".into()),
                error_title: None,
                error_message: None,
                ignore_blank: Some(true),
            },
        )
        .unwrap();

        ws.add_chart(
            CellAddress::parse("E2").unwrap(),
            &ChartOptions {
                kind: ChartKind::Column,
                title: Some("Monthly Revenue".into()),
                x_axis_title: Some("Month".into()),
                y_axis_title: Some("USD".into()),
                width: Some(480),
                height: Some(300),
                legend: Some(LegendPosition::Bottom),
                series: vec![ChartSeriesOptions {
                    name: Some("Revenue".into()),
                    categories: Some("Analytics!$A$2:$A$3".into()),
                    values: "Analytics!$B$2:$B$3".into(),
                }],
            },
        )
        .unwrap();

        ws.add_sparkline(
            CellAddress::parse("D2").unwrap(),
            &SparklineOptions {
                source_sheet: "Analytics".into(),
                data_range: "B2:B3".into(),
                kind: Some(SparklineKind::Column),
                show_markers: None,
                show_high_point: Some(true),
                show_low_point: Some(true),
                show_negative_points: None,
                style: Some(12),
            },
        )
        .unwrap();

        ws.set_page_setup(&PageSetupOptions {
            landscape: Some(true),
            paper_size: Some(9),
            fit_width_pages: Some(1),
            fit_height_pages: Some(0),
            print_gridlines: Some(true),
            header: Some("&CMonthly Analytics".into()),
            footer: Some("&RPage &[Page] of &[Pages]".into()),
            print_area: Some("A1:D3".into()),
            ..Default::default()
        })
        .unwrap();

        let bytes = wb.to_bytes().unwrap();
        assert!(!bytes.is_empty());
    }
}