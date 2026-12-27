//! The colour that a `w:shd` paints, for paragraphs, runs, cells and table styles.
//!
//! The shares were read from the pattern tiles of exports of Word 16.118 for Mac.

use crate::ir::Color;

use super::text::parse_hex_color;

/// The colour of a `w:shd` with these attributes, or `None` when it paints nothing.
///
/// A pattern is `w:color` over `w:fill`, where `auto` stands for black and white.
// TODO(stripes and crosses are pictures in Word): they are painted in the color that they
// have on average, as the IR has one color for a shading.
pub(super) fn shading_color(
    pattern: Option<&str>,
    color: Option<&str>,
    fill: Option<&str>,
) -> Option<Color> {
    let fill: Option<Color> = fill.and_then(parse_hex_color);
    let share: f64 = match pattern.unwrap_or("clear") {
        "nil" => return None,
        "solid" => 1.0,
        "horzStripe" | "vertStripe" | "diagStripe" | "reverseDiagStripe" | "horzCross" => 0.5,
        "diagCross" => 0.75,
        "thinHorzStripe" | "thinVertStripe" | "thinDiagStripe" | "thinReverseDiagStripe" => 0.25,
        "thinHorzCross" | "thinDiagCross" => 0.4375,
        pattern => match pattern
            .strip_prefix("pct")
            .and_then(|percent| percent.parse::<f64>().ok())
        {
            Some(percent) => (percent / 100.0).clamp(0.0, 1.0),
            None => return fill,
        },
    };
    // Word mixes with whole steps of 1/255.
    let share: f64 = (share * 255.0).round() / 255.0;
    let color: Color = color.and_then(parse_hex_color).unwrap_or(Color::black());
    let fill: Color = fill.unwrap_or(Color::white());
    let mix = |color: u8, fill: u8| -> u8 {
        (f64::from(color) * share + f64::from(fill) * (1.0 - share)).round() as u8
    };
    Some(Color::new(
        mix(color.r, fill.r),
        mix(color.g, fill.g),
        mix(color.b, fill.b),
    ))
}

/// The colour of a shading as docx-rs serializes it.
pub(super) fn shading_color_from_json(shading: &serde_json::Value) -> Option<Color> {
    let text = |name: &str| shading.get(name).and_then(serde_json::Value::as_str);
    shading_color(text("shdType"), text("color"), text("fill"))
}

#[cfg(test)]
mod tests {
    use super::*;

    fn hex(color: Option<Color>) -> String {
        color.map_or_else(
            || "none".to_string(),
            |color| format!("{:02X}{:02X}{:02X}", color.r, color.g, color.b),
        )
    }

    #[test]
    fn a_clear_shading_is_its_fill() {
        for (pattern, fill, expected) in [
            (Some("clear"), Some("C6E0B4"), "C6E0B4"),
            (None, Some("C6E0B4"), "C6E0B4"),
            (Some("clear"), Some("auto"), "none"),
            (Some("clear"), None, "none"),
            (Some("nil"), Some("C6E0B4"), "none"),
        ] {
            assert_eq!(
                hex(shading_color(pattern, Some("0000C0"), fill)),
                expected,
                "{pattern:?} {fill:?}"
            );
        }
    }

    #[test]
    fn a_pattern_mixes_its_color_into_the_fill() {
        for (pattern, color, fill, expected) in [
            ("pct5", "000000", "FFFFFF", "F2F2F2"),
            ("pct12", "000000", "FFFFFF", "E0E0E0"),
            ("pct25", "auto", "auto", "BFBFBF"),
            ("pct50", "FF0000", "FFFFFF", "FF7F7F"),
            ("pct95", "0000C0", "FFE000", "0D0BB6"),
            ("solid", "C00000", "auto", "C00000"),
            ("solid", "auto", "FFFF00", "000000"),
            ("horzStripe", "000000", "FFFFFF", "7F7F7F"),
            ("thinDiagStripe", "0000C0", "FFE000", "BFA830"),
        ] {
            assert_eq!(
                hex(shading_color(Some(pattern), Some(color), Some(fill))),
                expected,
                "{pattern} {color} {fill}"
            );
        }
    }
}
