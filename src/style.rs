#[cfg(feature = "nsh")]
use nsh_core::prelude::*;
#[cfg(feature = "write")]
use rust_xlsxwriter::{Color, Format, FormatAlign, FormatBorder, FormatUnderline};
use serde::{Deserialize, Serialize};

#[cfg(feature = "write")]
use crate::error::XlsxError;

/// Horizontal text alignment inside a cell.
#[cfg_attr(feature = "nsh", derive(PropEnum))]
#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum HorizontalAlign {
    General,
    Left,
    Center,
    Right,
    Fill,
    Justify,
    CenterAcross,
    Distributed,
}

#[cfg(feature = "write")]
impl From<HorizontalAlign> for FormatAlign {
    fn from(v: HorizontalAlign) -> Self {
        match v {
            HorizontalAlign::General => Self::General,
            HorizontalAlign::Left => Self::Left,
            HorizontalAlign::Center => Self::Center,
            HorizontalAlign::Right => Self::Right,
            HorizontalAlign::Fill => Self::Fill,
            HorizontalAlign::Justify => Self::Justify,
            HorizontalAlign::CenterAcross => Self::CenterAcross,
            HorizontalAlign::Distributed => Self::Distributed,
        }
    }
}

/// Vertical text alignment inside a cell.
#[cfg_attr(feature = "nsh", derive(PropEnum))]
#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum VerticalAlign {
    Top,
    Center,
    Bottom,
    Justify,
    Distributed,
}

#[cfg(feature = "write")]
impl From<VerticalAlign> for FormatAlign {
    fn from(v: VerticalAlign) -> Self {
        match v {
            VerticalAlign::Top => Self::Top,
            VerticalAlign::Center => Self::VerticalCenter,
            VerticalAlign::Bottom => Self::Bottom,
            VerticalAlign::Justify => Self::VerticalJustify,
            VerticalAlign::Distributed => Self::VerticalDistributed,
        }
    }
}

/// Cell border line style.
#[cfg_attr(feature = "nsh", derive(PropEnum))]
#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum BorderStyle {
    None,
    Thin,
    Medium,
    Thick,
    Dashed,
    Dotted,
    Double,
    Hair,
}

#[cfg(feature = "write")]
impl From<BorderStyle> for FormatBorder {
    fn from(v: BorderStyle) -> Self {
        match v {
            BorderStyle::None => Self::None,
            BorderStyle::Thin => Self::Thin,
            BorderStyle::Medium => Self::Medium,
            BorderStyle::Thick => Self::Thick,
            BorderStyle::Dashed => Self::Dashed,
            BorderStyle::Dotted => Self::Dotted,
            BorderStyle::Double => Self::Double,
            BorderStyle::Hair => Self::Hair,
        }
    }
}

/// Font underline style.
#[cfg_attr(feature = "nsh", derive(PropEnum))]
#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum UnderlineStyle {
    None,
    Single,
    Double,
    SingleAccounting,
    DoubleAccounting,
}

#[cfg(feature = "write")]
impl From<UnderlineStyle> for FormatUnderline {
    fn from(v: UnderlineStyle) -> Self {
        match v {
            UnderlineStyle::None => Self::None,
            UnderlineStyle::Single => Self::Single,
            UnderlineStyle::Double => Self::Double,
            UnderlineStyle::SingleAccounting => Self::SingleAccounting,
            UnderlineStyle::DoubleAccounting => Self::DoubleAccounting,
        }
    }
}

/// Declarative cell formatting options shared across Rust and TypeScript.
#[cfg_attr(feature = "nsh", derive(JsObject))]
#[derive(Debug, Clone, Default, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct CellStyle {
    /// Enables bold font weight.
    pub bold: Option<bool>,
    /// Enables italic font style.
    pub italic: Option<bool>,
    /// Font underline style.
    pub underline: Option<UnderlineStyle>,
    /// Enables font strikethrough.
    pub strike: Option<bool>,
    /// Font family name (e.g. `"Calibri"`, `"Inter"`).
    pub font_name: Option<String>,
    /// Font size in points.
    pub font_size: Option<f64>,
    /// Font color (`"#RRGGBB"`, `"#RGB"`, or named color like `"red"`).
    pub font_color: Option<String>,
    /// Cell background fill color (`"#RRGGBB"` or named color).
    pub bg_color: Option<String>,
    /// Cell foreground pattern color.
    pub fg_color: Option<String>,
    /// Horizontal text alignment.
    pub align: Option<HorizontalAlign>,
    /// Vertical text alignment.
    pub vertical_align: Option<VerticalAlign>,
    /// Wraps text inside cell bounds.
    pub wrap_text: Option<bool>,
    /// Text rotation angle in degrees (`-90..=90`, or `270` for vertical).
    pub rotation: Option<i16>,
    /// Indentation level (`0..=250`).
    pub indent: Option<u16>,
    /// Shrinks text to fit column width.
    pub shrink: Option<bool>,
    /// Excel number format string (e.g. `"#,##0.00"`, `"yyyy-mm-dd"`, `"0.0%"`).
    pub num_format: Option<String>,
    /// Uniform border style applied to all four sides.
    pub border: Option<BorderStyle>,
    /// Top border style (overrides `border`).
    pub border_top: Option<BorderStyle>,
    /// Right border style (overrides `border`).
    pub border_right: Option<BorderStyle>,
    /// Bottom border style (overrides `border`).
    pub border_bottom: Option<BorderStyle>,
    /// Left border style (overrides `border`).
    pub border_left: Option<BorderStyle>,
    /// Border line color (`"#RRGGBB"` or named color).
    pub border_color: Option<String>,
    /// Cell protection lock flag (`true` by default in Excel).
    pub locked: Option<bool>,
    /// Hides cell formula when sheet protection is enabled.
    pub hidden: Option<bool>,
}

#[cfg(feature = "write")]
impl CellStyle {
    /// Converts this style descriptor into a `rust_xlsxwriter::Format`.
    pub fn to_format(&self) -> Result<Format, XlsxError> {
        let mut fmt = Format::new();

        if self.bold == Some(true) {
            fmt = fmt.set_bold();
        }
        if self.italic == Some(true) {
            fmt = fmt.set_italic();
        }
        if let Some(u) = self.underline {
            fmt = fmt.set_underline(u.into());
        }
        if self.strike == Some(true) {
            fmt = fmt.set_font_strikethrough();
        }
        if let Some(ref name) = self.font_name {
            fmt = fmt.set_font_name(name);
        }
        if let Some(size) = self.font_size {
            if size <= 0.0 || size > 409.0 {
                return Err(XlsxError::InvalidArgument(format!(
                    "fontSize {size} must be within (0, 409]"
                )));
            }
            fmt = fmt.set_font_size(size);
        }
        if let Some(ref c) = self.font_color {
            fmt = fmt.set_font_color(parse_color(c)?);
        }

        if let Some(ref c) = self.bg_color {
            fmt = fmt.set_background_color(parse_color(c)?);
        }
        if let Some(ref c) = self.fg_color {
            fmt = fmt.set_foreground_color(parse_color(c)?);
        }

        if let Some(h) = self.align {
            fmt = fmt.set_align(h.into());
        }
        if let Some(v) = self.vertical_align {
            fmt = fmt.set_align(v.into());
        }
        if self.wrap_text == Some(true) {
            fmt = fmt.set_text_wrap();
        }
        if let Some(angle) = self.rotation {
            fmt = fmt.set_rotation(angle);
        }
        if let Some(indent) = self.indent {
            if indent > 250 {
                return Err(XlsxError::InvalidArgument(format!(
                    "indent {indent} must be within 0..=250"
                )));
            }
            fmt = fmt.set_indent(indent as u8);
        }
        if self.shrink == Some(true) {
            fmt = fmt.set_shrink();
        }
        if let Some(ref nf) = self.num_format {
            fmt = fmt.set_num_format(nf);
        }

        if let Some(b) = self.border {
            fmt = fmt.set_border(b.into());
        }
        if let Some(b) = self.border_top {
            fmt = fmt.set_border_top(b.into());
        }
        if let Some(b) = self.border_right {
            fmt = fmt.set_border_right(b.into());
        }
        if let Some(b) = self.border_bottom {
            fmt = fmt.set_border_bottom(b.into());
        }
        if let Some(b) = self.border_left {
            fmt = fmt.set_border_left(b.into());
        }
        if let Some(ref c) = self.border_color {
            fmt = fmt.set_border_color(parse_color(c)?);
        }

        match self.locked {
            Some(true) => fmt = fmt.set_locked(),
            Some(false) => fmt = fmt.set_unlocked(),
            None => {}
        }
        if self.hidden == Some(true) {
            fmt = fmt.set_hidden();
        }

        Ok(fmt)
    }
}

/// Parses `#RRGGBB`, `#RGB`, `0xRRGGBB`, or common color names into `rust_xlsxwriter::Color`.
#[cfg(feature = "write")]
pub fn parse_color(input: &str) -> Result<Color, XlsxError> {
    let raw = input.trim();
    if raw.is_empty() {
        return Err(XlsxError::InvalidArgument("color cannot be empty".into()));
    }

    if let Some(named) = match raw.to_ascii_lowercase().as_str() {
        "black" => Some(Color::Black),
        "white" => Some(Color::White),
        "red" => Some(Color::Red),
        "green" => Some(Color::Green),
        "blue" => Some(Color::Blue),
        "yellow" => Some(Color::Yellow),
        "orange" => Some(Color::Orange),
        "purple" => Some(Color::Purple),
        "gray" | "grey" => Some(Color::Gray),
        "silver" => Some(Color::Silver),
        "cyan" => Some(Color::Cyan),
        "navy" => Some(Color::Navy),
        "pink" => Some(Color::Pink),
        "brown" => Some(Color::Brown),
        "lime" => Some(Color::Lime),
        "magenta" => Some(Color::Magenta),
        _ => None,
    } {
        return Ok(named);
    }

    let hex = raw
        .strip_prefix('#')
        .or_else(|| raw.strip_prefix("0x"))
        .or_else(|| raw.strip_prefix("0X"))
        .unwrap_or(raw);

    let rgb = match hex.len() {
        3 => {
            let bytes = hex.as_bytes();
            let expand = |b: u8| -> Result<u32, XlsxError> {
                let d = (b as char).to_digit(16).ok_or_else(|| {
                    XlsxError::InvalidArgument(format!("invalid hex color: '{input}'"))
                })?;
                Ok((d << 4) | d)
            };
            let r = expand(bytes[0])?;
            let g = expand(bytes[1])?;
            let b = expand(bytes[2])?;
            (r << 16) | (g << 8) | b
        }
        6 => u32::from_str_radix(hex, 16).map_err(|_| {
            XlsxError::InvalidArgument(format!("invalid hex color: '{input}'"))
        })?,
        _ => {
            return Err(XlsxError::InvalidArgument(format!(
                "invalid color '{input}': expected #RRGGBB, #RGB, or a named color"
            )));
        }
    };

    Ok(Color::RGB(rgb))
}

#[cfg(all(test, feature = "write"))]
mod tests {
    use super::*;

    #[test]
    fn parses_hex_and_named_colors() {
        assert_eq!(parse_color("#1e293b").unwrap(), Color::RGB(0x1E293B));
        assert_eq!(parse_color("#abc").unwrap(), Color::RGB(0xAABBCC));
        assert_eq!(parse_color("0xFF00AA").unwrap(), Color::RGB(0xFF00AA));
        assert_eq!(parse_color("Navy").unwrap(), Color::Navy);
        assert!(parse_color("#12345").is_err());
        assert!(parse_color("not-a-color").is_err());
    }

    #[test]
    fn builds_format_without_errors() {
        let style = CellStyle {
            bold: Some(true),
            italic: Some(true),
            font_size: Some(12.0),
            font_color: Some("#FFFFFF".into()),
            bg_color: Some("#2563EB".into()),
            align: Some(HorizontalAlign::Center),
            vertical_align: Some(VerticalAlign::Center),
            border: Some(BorderStyle::Thin),
            num_format: Some("#,##0.00".into()),
            wrap_text: Some(true),
            ..Default::default()
        };
        assert!(style.to_format().is_ok());
    }
}