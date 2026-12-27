//! The text of a worksheet cell, and how its number format seats that text in
//! the column.
//!
//! [`NumberFormats`] says what a value prints. What the column does with it is
//! here: a number that is too wide turns into `#`, `*x` repeats a character
//! over the free width, and `_x` keeps the width of a character empty on one
//! side. All of it was measured with Excel for Mac 16.118.

use umya_spreadsheet::CellRawValue;

use crate::ir::{Alignment, Color, TextStyle};
use crate::parser::number_format::{Fit, Formatted, NumberFormats, SectionInk};

use super::xlsx_cells::{NormalFont, estimate_line_width_pt, round_half_up_pt};

/// What `cell` prints for its value under its number format. An error prints
/// as it is under every format, `;;;` included; a boolean is formatted as the
/// text `TRUE` or `FALSE`.
pub(crate) fn formatted_cell(
    cell: &umya_spreadsheet::Cell,
    number_formats: &NumberFormats,
) -> Formatted {
    let code = || {
        cell.get_style().get_number_format().map_or(
            umya_spreadsheet::NumberingFormat::FORMAT_GENERAL,
            |format| format.get_format_code(),
        )
    };
    match cell.get_cell_value().get_raw_value() {
        CellRawValue::Numeric(value) => number_formats.number(code(), *value),
        CellRawValue::Empty => Formatted::verbatim(String::new()),
        CellRawValue::Error(error) => Formatted::verbatim(error.to_string()),
        _ => number_formats.text(code(), &cell.get_value()),
    }
}

/// A cell's text laid into its column.
#[derive(Debug, Default, PartialEq)]
pub(super) struct SeatedText {
    /// The text. A `*x` in the format parts it in two: the first piece, with
    /// the repeated characters, stands at the left edge of the cell and the
    /// second one at the right edge.
    pub(super) pieces: Vec<String>,
    /// The alignment that the format forces on the cell. A format with a fill
    /// takes the whole width, so that the cell's own alignment has no effect.
    pub(super) alignment: Option<Alignment>,
    /// The characters whose width stays empty before and behind the text.
    pub(super) leading_reserve: String,
    pub(super) trailing_reserve: String,
    /// Whether a number or a fill leaves less than a digit of the column free.
    /// The renderer paces its glyphs on whole points, which could move the
    /// last word to a second line, and Excel never wraps a number.
    pub(super) fills_column: bool,
}

impl SeatedText {
    /// Lay `formatted` into a column that leaves `usable_width_pt` for it.
    pub(super) fn new(
        formatted: Formatted,
        style: &TextStyle,
        normal_font: Option<&NormalFont>,
        usable_width_pt: f64,
    ) -> Self {
        let width_of = |text: &str| excel_numeric_text_width_pt(text, style, normal_font);
        let is_unprintable: bool = formatted.fit == Fit::Unprintable;
        if formatted.text.is_empty() && !is_unprintable {
            return Self::default();
        }
        // Text without a fill needs no measuring, and most cells are that.
        let free_width_pt: f64 = if formatted.fit == Fit::Fixed || formatted.fill.is_some() {
            usable_width_pt
                - width_of(&format!(
                    "{}{}{}",
                    formatted.leading_reserve, formatted.text, formatted.trailing_reserve
                ))
        } else {
            0.0
        };
        if is_unprintable || (formatted.fit == Fit::Fixed && free_width_pt < 0.0) {
            // Whole hashes, as many as the usable width holds: the 35pt cell
            // of issue #1263 holds five of 6pt.
            let count: f64 = (usable_width_pt / width_of("#").max(0.01)).floor().max(1.0);
            return Self {
                pieces: vec!["#".repeat(count as usize)],
                fills_column: true,
                ..Self::default()
            };
        }

        let Formatted {
            mut text,
            fill,
            leading_reserve,
            trailing_reserve,
            fit,
            ..
        } = formatted;
        let mut fills_column: bool = fit == Fit::Fixed && free_width_pt < width_of("0");
        let mut alignment: Option<Alignment> = None;
        let mut pieces: Vec<String> = Vec::with_capacity(1);
        match fill {
            Some(fill) => {
                let value: String = text.split_off(fill.offset);
                if fill.character != ' ' {
                    let mut character: [u8; 4] = [0; 4];
                    let character: &str = fill.character.encode_utf8(&mut character);
                    let count: f64 = (free_width_pt / width_of(character).max(0.01)).floor();
                    text.push_str(&character.repeat(count.max(0.0) as usize));
                    fills_column = free_width_pt >= 0.0;
                }
                if value.trim().is_empty() {
                    alignment = (fill.character == ' ').then_some(Alignment::Left);
                    pieces.push(text);
                } else {
                    alignment = Some(Alignment::Right);
                    if !text.trim().is_empty() {
                        fills_column = false;
                        pieces.push(text);
                    }
                    pieces.push(value);
                }
            }
            None => pieces.push(text),
        }
        Self {
            pieces,
            alignment,
            leading_reserve,
            trailing_reserve,
            fills_column,
        }
    }
}

/// The colour a section names, which wins over the cell's own font (issue
/// #1776). `[Color N]` counts the workbook's palette from its ninth entry; a
/// palette that the workbook states replaces the whole default one (issue
/// #1923).
pub(super) fn section_color(
    ink: SectionInk,
    indexed_colors: Option<&[Option<Color>]>,
) -> Option<Color> {
    match ink {
        SectionInk::Named(red, green, blue) => Some(Color::new(red, green, blue)),
        SectionInk::Palette(number) => match indexed_colors {
            Some(colors) => colors.get(number + 7).copied().flatten(),
            None => DEFAULT_INDEXED_COLORS
                .get(number.checked_sub(1)?)
                .map(|(red, green, blue)| Color::new(*red, *green, *blue)),
        },
    }
}

/// Default OOXML indexed palette entries 8–63. Entries 0–7 duplicate the
/// eight compatibility colors; `Color N` starts at entry 8 (issue #1923).
/// The zero-based slots match Apache POI's compatibility table, the RGB values
/// follow openpyxl's `COLOR_INDEX`, and indexes 10, 17, 53, and 63 were also
/// measured against native Excel.
const DEFAULT_INDEXED_COLORS: [(u8, u8, u8); 56] = [
    (0, 0, 0),
    (255, 255, 255),
    (255, 0, 0),
    (0, 255, 0),
    (0, 0, 255),
    (255, 255, 0),
    (255, 0, 255),
    (0, 255, 255),
    (128, 0, 0),
    (0, 128, 0),
    (0, 0, 128),
    (128, 128, 0),
    (128, 0, 128),
    (0, 128, 128),
    (192, 192, 192),
    (128, 128, 128),
    (153, 153, 255),
    (153, 51, 102),
    (255, 255, 204),
    (204, 255, 255),
    (102, 0, 102),
    (255, 128, 128),
    (0, 102, 204),
    (204, 204, 255),
    (0, 0, 128),
    (255, 0, 255),
    (255, 255, 0),
    (0, 255, 255),
    (128, 0, 128),
    (128, 0, 0),
    (0, 128, 128),
    (0, 0, 255),
    (0, 204, 255),
    (204, 255, 255),
    (204, 255, 204),
    (255, 255, 153),
    (153, 204, 255),
    (255, 153, 204),
    (204, 153, 255),
    (255, 204, 153),
    (51, 102, 255),
    (51, 204, 204),
    (153, 204, 0),
    (255, 204, 0),
    (255, 153, 0),
    (255, 102, 0),
    (102, 102, 153),
    (150, 150, 150),
    (0, 51, 102),
    (51, 153, 102),
    (0, 51, 0),
    (51, 51, 0),
    (153, 51, 0),
    (153, 51, 102),
    (51, 51, 153),
    (51, 51, 51),
];

/// Reference advances for the issue #1263 face, from the macOS-shipped
/// Trebuchet MS `hmtx` tables. This keeps the width gate deterministic on
/// wasm and hosts without that Office face; other strings use the resolved
/// rendering face when available, then the existing width estimator.
fn reference_numeric_glyph_advance_em(family: &str, bold: bool, glyph: char) -> Option<f64> {
    if !family.eq_ignore_ascii_case("Trebuchet MS") {
        return None;
    }
    match glyph {
        '0'..='9' | '#' => Some(if bold {
            1200.0 / 2048.0
        } else {
            1074.0 / 2048.0
        }),
        ',' | '(' | ')' => Some(752.0 / 2048.0),
        ' ' => Some(617.0 / 2048.0),
        _ => None,
    }
}

/// Width Excel assigns a formatted numeric run before deciding whether it
/// fits. Each glyph advance is snapped to a whole unscaled sheet point: the
/// native #1263 trace advances Trebuchet MS Bold 10 digits and hashes by 6pt,
/// and commas/parentheses by 4pt.
pub(super) fn excel_numeric_text_width_pt(
    text: &str,
    style: &TextStyle,
    normal_font: Option<&NormalFont>,
) -> f64 {
    let family: &str = style
        .font_family
        .as_deref()
        .or_else(|| normal_font.map(NormalFont::resolved_family))
        .unwrap_or("Calibri");
    let size_pt: f64 = style
        .font_size
        .or_else(|| normal_font.map(|font| font.size_pt))
        .unwrap_or(11.0);
    let bold: bool = style.bold.unwrap_or(false);
    let reference_advances: Option<Vec<f64>> = text
        .chars()
        .map(|glyph| reference_numeric_glyph_advance_em(family, bold, glyph))
        .collect();
    let advances =
        reference_advances.or_else(|| crate::render::pdf::glyph_advances_em(family, bold, text));
    advances.map_or_else(
        || estimate_line_width_pt(text, Some(family), size_pt),
        |advances| {
            advances
                .into_iter()
                .map(|advance| round_half_up_pt(advance * size_pt))
                .sum()
        },
    )
}

#[cfg(test)]
#[path = "xlsx_cell_text_tests.rs"]
mod tests;
