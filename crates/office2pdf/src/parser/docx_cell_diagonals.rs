//! The diagonal rules of a table cell, `w:tl2br` and `w:tr2bl`.
//!
//! They differ from the rules at the sides of a cell in what `none` means, in the line
//! styles that Word has for them and in what a table style adds up to
//! ([`super::contexts::ResolvedTableStyle::cell_style`]). Measured in exports of Word 16.118
//! for Mac (issue #2167).

use crate::ir::{BorderLineStyle, BorderSide, Color, LineCap, LineJoin};

use super::tables::BorderSideSpec;
use super::text::parse_hex_color;

/// Word gives a diagonal a whole number of steps of its graphics grid, 1/300 inch.
const STEP_PT: f64 = 72.0 / 300.0;

/// The diagonal that an element with these attributes states. `size` is in eighths of a point.
///
/// `nil` states no line. `none` does so only without a size and a colour: with either Word
/// draws a solid line.
pub(super) fn diagonal_side(val: &str, size: Option<f64>, color: Option<&str>) -> BorderSideSpec {
    let size: f64 = size.unwrap_or(0.0);
    let color: Option<Color> = color.and_then(parse_hex_color);
    // 25 steps are 48 eighths of a point.
    let steps: f64 = (size * 25.0 / 48.0).floor().max(1.0);
    let (style, steps): (BorderLineStyle, f64) = match val {
        "" => return BorderSideSpec::Unstated,
        "nil" => return BorderSideSpec::Suppressed,
        "none" if size <= 0.0 && color.is_none() => return BorderSideSpec::Suppressed,
        "dotted" => (BorderLineStyle::Dotted, 1.0),
        "dashed" | "dashSmallGap" => (BorderLineStyle::Dashed, 1.0),
        "dotDash" => (BorderLineStyle::DashDot, 1.0),
        "dotDotDash" => (BorderLineStyle::DashDotDot, 1.0),
        "thick" => (BorderLineStyle::Solid, 2.0 * steps),
        // Microsoft documents two lines (MS-OE376 2.1.174), but Word for Mac prints the gap
        // between them in their colour.
        "double" => (BorderLineStyle::Solid, 3.0 * steps),
        _ => (BorderLineStyle::Solid, steps),
    };
    BorderSideSpec::Stated(BorderSide {
        width: steps * STEP_PT,
        color: color.unwrap_or(Color::black()),
        style,
        join: LineJoin::Miter,
        cap: LineCap::Flat,
    })
}

/// The diagonal of a `w:tcBorders` as docx-rs serializes it.
///
/// It gives an attribute that the file leaves out the value 4 for the size and `000000` for
/// the colour, so a `none` with these values counts as one without them.
pub(super) fn diagonal_side_from_json(borders: &serde_json::Value, name: &str) -> BorderSideSpec {
    let Some(side) = borders.get(name).filter(|side| !side.is_null()) else {
        return BorderSideSpec::Unstated;
    };
    let text = |name: &str| side.get(name).and_then(serde_json::Value::as_str);
    let val: &str = text("borderType").unwrap_or_default();
    let is_left_out = |is_default: bool| val == "none" && is_default;
    diagonal_side(
        val,
        side.get("size")
            .and_then(serde_json::Value::as_f64)
            .filter(|size| !is_left_out(*size == 4.0)),
        text("color").filter(|color| !is_left_out(*color == "000000")),
    )
}
