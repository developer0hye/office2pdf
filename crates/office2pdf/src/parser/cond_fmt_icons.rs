//! The icons of each icon set, as Excel for Mac 16.118 prints them.

use crate::ir::{
    self, Color, ICON_ARROW_DOWN, ICON_ARROW_DOWN_RIGHT, ICON_ARROW_RIGHT, ICON_ARROW_UP,
    ICON_ARROW_UP_RIGHT, ICON_BOXES, ICON_CHECK, ICON_CIRCLE, ICON_CROSS, ICON_DASH, ICON_DIAMOND,
    ICON_DISC_CHECK, ICON_DISC_CROSS, ICON_DISC_MARK, ICON_FLAG, ICON_HALF_STAR, ICON_LIGHT,
    ICON_MARK, ICON_QUARTERS, ICON_RATINGS, ICON_STAR, ICON_TRIANGLE_DOWN, ICON_TRIANGLE_UP,
    ICON_WARNING, IconShading,
};

/// One icon: its shape, and what the shape is painted with.
#[derive(Debug, Clone, Copy, PartialEq)]
pub(super) struct Icon {
    pub(super) glyph: &'static str,
    /// The mean of the ramp, for a shape that has none.
    pub(super) color: Option<Color>,
    pub(super) shading: Option<IconShading>,
}

const fn rgb(value: u32) -> Color {
    Color {
        r: (value >> 16) as u8,
        g: (value >> 8) as u8,
        b: value as u8,
    }
}

/// A mean colour, and the ramp under an outline that it stands for.
type Hue = (Color, IconShading);

/// The colours were read from the sprites of native exports.
///
/// Every interior pixel of a sprite is a function of `x + y`, so its ramp runs
/// along the diagonal. The ends are a least-squares fit per channel, which
/// holds to under one level for the arrows. They lie at the corners of the
/// sprite, where nothing is painted. The outline has one colour, which is not
/// a darkening of the interior (issues #651 and #1134).
const fn hue(mean: u32, start: u32, end: u32, outline: u32) -> Hue {
    let shading = IconShading {
        fill_start: rgb(start),
        fill_end: rgb(end),
        outline: rgb(outline),
    };
    (rgb(mean), shading)
}

const RED: Hue = hue(0xE77979, 0xFCD1D2, 0xF0393C, 0x90271B);
const YELLOW: Hue = hue(0xF9D06A, 0xFEFCF3, 0xFEC500, 0xD87103);
const GREEN: Hue = hue(0x59B06D, 0x9FD8AE, 0x28A54A, 0x255E1B);
const GRAY: Hue = hue(0xA5A5A5, 0xD6D6D6, 0x777777, 0x404040);
const BLACK: Hue = hue(0x3F3F3F, 0x838383, 0x000000, 0x000000);
/// The disc behind a white mark is deeper than that of the lights.
const AMBER: Hue = hue(0xEFB956, 0xFBE3A8, 0xEDA838, 0xD87103);
const GOLD: Hue = hue(0xFAD93A, 0xFFF9B0, 0xF0BE00, 0xB8903E);
const SILVER: Hue = hue(0xDFDFDF, 0xF4F4F4, 0xCCCCCC, 0x9E9E9E);

/// The balls in the black boxes of `3TrafficLights2`.
const RED_LIGHT: Hue = hue(0xF0544A, 0xFFD8D5, 0xEA2A20, 0xC63C30);
const YELLOW_LIGHT: Hue = hue(0xF7B74B, 0xFDE8C0, 0xF2960E, 0xDC9324);
const GREEN_LIGHT: Hue = hue(0x59AE4D, 0xCDE8C6, 0x35993D, 0x3F9045);

const RED_FLAG: Hue = hue(0xF8605B, 0xFBA09D, 0xF93A30, 0xE0382E);
const YELLOW_FLAG: Hue = hue(0xFEC445, 0xFDE08E, 0xFFAE12, 0xF0A41C);
const GREEN_FLAG: Hue = hue(0x67B94F, 0xA4D987, 0x40A030, 0x43A033);

/// Filled bars and boxes. The empty ones are the renderer's own.
const BLUE: Hue = hue(0x5D82A8, 0x7A98B7, 0x406B97, 0x002E5F);
const STEEL: Hue = hue(0x668CB0, 0x7F9FBE, 0x5577A2, 0x446A92);

fn shaded(glyph: &'static str, (color, shading): Hue) -> Icon {
    Icon {
        glyph,
        color: Some(color),
        shading: Some(shading),
    }
}

/// A disc of one colour without an outline.
fn flat_disc(color: u32) -> Icon {
    Icon {
        glyph: ICON_CIRCLE,
        color: Some(rgb(color)),
        shading: None,
    }
}

/// The icons of a set, the one for the lowest numbers first.
///
/// A set that is not stated is `3TrafficLights1`, and one that Excel does not
/// have falls back to arrows without a colour.
pub(super) fn icons_of_set(set: &str, count: usize) -> Vec<Icon> {
    let arrows = |glyphs: &[&'static str], hues: &[Hue]| -> Vec<Icon> {
        glyphs
            .iter()
            .zip(hues)
            .map(|(glyph, hue)| shaded(glyph, *hue))
            .collect()
    };
    let three = [ICON_ARROW_DOWN, ICON_ARROW_RIGHT, ICON_ARROW_UP];
    let four = [
        ICON_ARROW_DOWN,
        ICON_ARROW_DOWN_RIGHT,
        ICON_ARROW_UP_RIGHT,
        ICON_ARROW_UP,
    ];
    let five = [
        ICON_ARROW_DOWN,
        ICON_ARROW_DOWN_RIGHT,
        ICON_ARROW_RIGHT,
        ICON_ARROW_UP_RIGHT,
        ICON_ARROW_UP,
    ];
    let lights = [RED, YELLOW, GREEN];
    match set {
        "" | "3TrafficLights1" => arrows(&[ICON_CIRCLE; 3], &lights),
        "3TrafficLights2" => arrows(&[ICON_LIGHT; 3], &[RED_LIGHT, YELLOW_LIGHT, GREEN_LIGHT]),
        "4TrafficLights" => arrows(&[ICON_CIRCLE; 4], &[BLACK, RED, YELLOW, GREEN]),
        "3Signs" => arrows(&[ICON_DIAMOND, ICON_WARNING, ICON_CIRCLE], &lights),
        "3Symbols" => arrows(
            &[ICON_DISC_CROSS, ICON_DISC_MARK, ICON_DISC_CHECK],
            &[RED, AMBER, GREEN],
        ),
        "3Symbols2" => arrows(&[ICON_CROSS, ICON_MARK, ICON_CHECK], &lights),
        "3Flags" => arrows(&[ICON_FLAG; 3], &[RED_FLAG, YELLOW_FLAG, GREEN_FLAG]),
        "3Stars" => arrows(
            &[ICON_STAR, ICON_HALF_STAR, ICON_STAR],
            &[SILVER, GOLD, GOLD],
        ),
        "3Triangles" => arrows(&[ICON_TRIANGLE_DOWN, ICON_DASH, ICON_TRIANGLE_UP], &lights),
        "3Arrows" => arrows(&three, &lights),
        "3ArrowsGray" => arrows(&three, &[GRAY; 3]),
        "4Arrows" => arrows(&four, &[RED, YELLOW, YELLOW, GREEN]),
        "4ArrowsGray" => arrows(&four, &[GRAY; 4]),
        "5Arrows" => arrows(&five, &[RED, YELLOW, YELLOW, YELLOW, GREEN]),
        "5ArrowsGray" => arrows(&five, &[GRAY; 5]),
        "4RedToBlack" => [0x000000, 0xBFBFBF, 0xFF8D89, 0xFF0000]
            .map(flat_disc)
            .to_vec(),
        "4Rating" => arrows(&ICON_RATINGS[1..], &[BLUE; 4]),
        "5Rating" => arrows(&ICON_RATINGS, &[BLUE; 5]),
        "5Quarters" => ICON_QUARTERS
            .iter()
            .map(|glyph| Icon {
                glyph,
                color: Some(rgb(0x000000)),
                shading: None,
            })
            .collect(),
        "5Boxes" => arrows(&ICON_BOXES, &[STEEL; 5]),
        _ => {
            let glyphs: &[&'static str] = if count >= 5 { &five } else { &three };
            glyphs
                .iter()
                .map(|glyph| Icon {
                    glyph,
                    color: None,
                    shading: None,
                })
                .collect()
        }
    }
}

/// How much farther from its left edge a cell keeps its value because of an
/// icon.
///
/// Excel gives the value the room beside the icon, which a value at the right
/// edge does not notice. A centred one it still centres in the whole cell
/// unless its text wraps (issue #652).
pub(crate) fn value_inset(font_size: f64, is_centered: bool, wraps: bool) -> f64 {
    let size: f64 = ir::icon_size_pt(font_size);
    match (is_centered, wraps) {
        (true, false) => 0.0,
        // Half of it moves the text, by a whole number of points.
        (true, true) => 2.0 * (size / 2.0).floor(),
        (false, _) => size,
    }
}
