use crate::config::XlsxUiScript;
use crate::parser::xml_util::OOXML_XML_VERSION;
use std::collections::{HashMap, HashSet};

use crate::ir::{Block, Paragraph, ParagraphStyle, Run, TableRow};
use crate::parser::cond_fmt::build_cond_fmt_overrides;

use super::xlsx_style::{
    apply_rich_run_font, extract_cell_alignment, extract_cell_background, extract_cell_borders,
    extract_cell_text_style, extract_style_background, resolve_style_color,
};
use crate::ir::{
    BorderSide, CellBorder, Color, Insets, SheetLineExtent, StyleSheet, TableCell, TextStyle,
};

/// The last addressable spreadsheet column (XFD), bounding how far a text
/// overflow may extend the printed range.
const MAX_XLSX_COLUMNS: u32 = 16384;

/// Return a cell's displayed text, correcting a few narrow number-format
/// differences in `umya-spreadsheet`.
///
/// The workspace patch can select `\-\ \ ` instead of falling back to the
/// positive section, but its width-independent string formatter returns `-`.
/// Excel keeps both escaped spaces; they matter when the text is right-aligned.
/// Keep this narrow compatibility layer until a released dependency carries
/// the complete behavior (issue #1262).
///
/// For a single-section format, Excel prefixes a negative sign to the whole
/// formatted result. `umya-spreadsheet` places that sign beside the digits,
/// after a leading quoted literal (issue #1925).
fn formatted_cell_value(cell: &umya_spreadsheet::Cell) -> String {
    if cell.get_value_number().is_some_and(|value| value == 0.0)
        && let Some(number_format) = cell.get_style().get_number_format()
        && let Some(literal) = literal_zero_section_text(number_format.get_format_code())
    {
        return literal;
    }

    let formatted: String = cell.get_formatted_value();
    if let Some(value) = cell.get_value_number()
        && let Some(number_format) = cell.get_style().get_number_format()
        && let Some(corrected) = single_section_negative_sign_before_literal(
            &formatted,
            number_format.get_format_code(),
            value,
        )
    {
        return corrected;
    }
    if let Some(value) = cell.get_value_number()
        && let Some(number_format) = cell.get_style().get_number_format()
        && let Some(corrected) =
            selected_section_leading_literal(&formatted, number_format.get_format_code(), value)
    {
        return corrected;
    }
    formatted
}

/// Split a number format into its one-to-four value sections.
///
/// Semicolons inside quoted literals and escaped/control arguments are not
/// separators. Returning `None` for an unterminated construct keeps callers
/// from guessing which section Excel would select.
fn number_format_sections(format: &str) -> Option<Vec<&str>> {
    let mut sections: Vec<&str> = Vec::with_capacity(4);
    let mut section_start: usize = 0;
    let mut in_quotes = false;
    let mut skips_next = false;

    for (index, ch) in format.char_indices() {
        if skips_next {
            skips_next = false;
            continue;
        }
        match ch {
            '\\' | '_' | '*' if !in_quotes => skips_next = true,
            '"' => in_quotes = !in_quotes,
            ';' if !in_quotes => {
                sections.push(&format[section_start..index]);
                section_start = index + ch.len_utf8();
            }
            _ => {}
        }
    }
    if in_quotes || skips_next {
        return None;
    }
    sections.push(&format[section_start..]);
    (sections.len() <= 4).then_some(sections)
}

/// The ordinary positive/negative/zero section Excel uses for `value`.
/// Conditional formats are left to the dependency because selecting their
/// first matching predicate needs a complete number-format evaluator.
fn selected_number_format_section(format: &str, value: f64) -> Option<&str> {
    let sections = number_format_sections(format)?;
    if sections
        .iter()
        .any(|section| section_has_condition(section))
    {
        return None;
    }
    match sections.len() {
        1 => sections.first().copied(),
        2 => sections.get(usize::from(value < 0.0)).copied(),
        3 | 4 if value > 0.0 => sections.first().copied(),
        3 | 4 if value < 0.0 => sections.get(1).copied(),
        3 | 4 => sections.get(2).copied(),
        _ => None,
    }
}

/// Relocate the sign before a leading literal when a one-section number
/// format applies the same section to a negative value.
fn single_section_negative_sign_before_literal(
    formatted: &str,
    format: &str,
    value: f64,
) -> Option<String> {
    if value >= 0.0 || number_format_sections(format)?.len() != 1 {
        return None;
    }
    let section: &str = selected_number_format_section(format, value)?;
    let prefix: String = number_format_leading_literal(section)?;
    if prefix.is_empty() {
        return None;
    }

    let after_prefix: &str = formatted.strip_prefix(&prefix)?;
    let unsigned_value: &str = after_prefix.strip_prefix('-')?;
    unsigned_value
        .chars()
        .next()
        .is_some_and(|character| character.is_ascii_digit())
        .then(|| format!("-{prefix}{unsigned_value}"))
}

/// Read a quoted or escaped literal prefix before the first numeric
/// placeholder. Other section shapes stay with the dependency formatter.
fn number_format_leading_literal(section: &str) -> Option<String> {
    let mut characters: std::iter::Peekable<std::str::Chars<'_>> = section.chars().peekable();
    let mut literal: String = String::new();
    loop {
        match characters.peek().copied()? {
            '"' => {
                characters.next();
                let mut closed: bool = false;
                for character in characters.by_ref() {
                    if character == '"' {
                        closed = true;
                        break;
                    }
                    literal.push(character);
                }
                if !closed {
                    return None;
                }
            }
            '\\' => {
                characters.next();
                literal.push(characters.next()?);
            }
            '0' | '#' | '?' => return (!literal.is_empty()).then_some(literal),
            _ => return None,
        }
    }
}

/// Restore a leading quoted or escaped literal omitted from the selected
/// section's formatted value by `umya-spreadsheet` (issue #1924).
fn selected_section_leading_literal(formatted: &str, format: &str, value: f64) -> Option<String> {
    let section: &str = selected_number_format_section(format, value)?;
    let prefix: String = number_format_leading_literal(section)?;
    let value_after_sign: &str = formatted.strip_prefix('-').unwrap_or(formatted);
    (!prefix.is_empty() && !value_after_sign.starts_with(&prefix))
        .then(|| format!("{prefix}{formatted}"))
}

/// Glyphs whose advance an Excel `_x` number-format control reserves.
///
/// The formatter intentionally drops this paint-free width: built-in format
/// 38's positive section is `#,##0_)`, but its returned string is just
/// `19,150`. Excel still measures the hidden closing parenthesis before it
/// decides whether the value fits (issue #1263).
fn number_format_skip_width_glyphs(section: &str) -> String {
    let mut reserved = String::new();
    let mut chars = section.chars();
    let mut in_quotes = false;
    while let Some(ch) = chars.next() {
        if in_quotes {
            if ch == '"' {
                in_quotes = false;
            }
            continue;
        }
        match ch {
            '"' => in_quotes = true,
            '\\' | '*' => {
                chars.next();
            }
            '_' => {
                if let Some(glyph) = chars.next() {
                    reserved.push(glyph);
                }
            }
            '[' => {
                for control in chars.by_ref() {
                    if control == ']' {
                        break;
                    }
                }
            }
            _ => {}
        }
    }
    reserved
}

/// The glyphs a right-aligned cell's selected number-format section reserves
/// without painting them, or `None` when the section carries no underscore
/// padding control.
///
/// Excel seats the visible text left of this reserve — a `_)` positive
/// section holds room for the closing parenthesis its paired negative section
/// prints, without printing one itself (issue #1631). The caller must not
/// apply this to a cell [`numeric_overflow_replacement`] already replaced
/// with hashes: that replacement already fills the cell's usable width.
fn right_aligned_number_format_reserve_glyphs(format_code: &str, value: f64) -> Option<String> {
    let section = selected_number_format_section(format_code, value)?;
    let reserved = number_format_skip_width_glyphs(section);
    (!reserved.is_empty()).then_some(reserved)
}

/// The left prefix and hidden edge advances of a whitespace-filled accounting
/// section such as `_("$"* #,##0.00_)`.
#[derive(Debug, Clone, PartialEq, Eq)]
struct AccountingNumberFormatFill {
    prefix: String,
    fill_character: char,
    leading_reserved_glyphs: String,
    trailing_reserved_glyphs: String,
}

/// Recognize a prefix, space repeat-fill, and numeric placeholder in one
/// selected number-format section. Other repeat-fill patterns stay on the
/// existing formatter path because their repeated glyphs are visible.
fn accounting_number_format_fill(section: &str) -> Option<AccountingNumberFormatFill> {
    let mut prefix: String = String::new();
    let mut leading_reserved_glyphs: String = String::new();
    let mut trailing_reserved_glyphs: String = String::new();
    let mut fill_character: Option<char> = None;
    let mut has_numeric_placeholder: bool = false;
    let mut is_inside_quoted_literal: bool = false;
    let mut characters: std::iter::Peekable<std::str::Chars<'_>> = section.chars().peekable();

    while let Some(character) = characters.next() {
        if is_inside_quoted_literal {
            if character == '"' {
                is_inside_quoted_literal = false;
            } else if fill_character.is_none() {
                prefix.push(character);
            }
            continue;
        }

        match character {
            '"' => is_inside_quoted_literal = true,
            '\\' => {
                let literal: char = characters.next()?;
                if fill_character.is_none() {
                    prefix.push(literal);
                }
            }
            '_' => {
                let reserved_glyph: char = characters.next()?;
                if fill_character.is_some() {
                    trailing_reserved_glyphs.push(reserved_glyph);
                } else {
                    leading_reserved_glyphs.push(reserved_glyph);
                }
            }
            '*' => {
                let repeated_glyph: char = characters.next()?;
                if fill_character.is_some()
                    || has_numeric_placeholder
                    || repeated_glyph != ' '
                    || prefix.trim().is_empty()
                {
                    return None;
                }
                fill_character = Some(repeated_glyph);
            }
            '[' => {
                for control_character in characters.by_ref() {
                    if control_character == ']' {
                        break;
                    }
                }
            }
            '0' | '#' | '?' => {
                fill_character?;
                has_numeric_placeholder = true;
            }
            _ if fill_character.is_none() => prefix.push(character),
            _ => {}
        }
    }

    if is_inside_quoted_literal || !has_numeric_placeholder {
        return None;
    }
    Some(AccountingNumberFormatFill {
        prefix,
        fill_character: fill_character?,
        leading_reserved_glyphs,
        trailing_reserved_glyphs,
    })
}

/// Return the selected section's accounting fill when it matches the narrow
/// left-prefix/right-value shape handled by the worksheet renderer.
fn selected_accounting_number_format_fill(
    format_code: &str,
    value: f64,
) -> Option<AccountingNumberFormatFill> {
    let section: &str = selected_number_format_section(format_code, value)?;
    accounting_number_format_fill(section)
}

/// Split the dependency's width-independent result at its one retained fill
/// character, leaving the repeat-fill gap to the cell's full width.
fn split_accounting_formatted_value(
    formatted: &str,
    fill: &AccountingNumberFormatFill,
) -> Option<(String, String)> {
    let after_prefix: &str = formatted.strip_prefix(&fill.prefix)?;
    let value: &str = after_prefix.strip_prefix(fill.fill_character)?;
    (!value.is_empty()).then(|| (fill.prefix.clone(), value.to_string()))
}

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
fn excel_numeric_text_width_pt(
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

/// Replacement hashes for a fixed-format numeric value that does not fit its
/// usable cell width. `General` and text formats stay on Excel's adaptive/text
/// behavior rather than this fixed-format gate.
#[allow(clippy::too_many_arguments)]
fn numeric_overflow_replacement(
    formatted: &str,
    value: f64,
    format_code: &str,
    style: &TextStyle,
    normal_font: Option<&NormalFont>,
    cell_width_pt: f64,
    cell_padding: Insets,
    indent_pt: f64,
) -> Option<String> {
    if formatted.is_empty()
        || format_code.eq_ignore_ascii_case(umya_spreadsheet::NumberingFormat::FORMAT_GENERAL)
        || format_code == umya_spreadsheet::NumberingFormat::FORMAT_TEXT
    {
        return None;
    }
    let section = selected_number_format_section(format_code, value)?;
    let mut measured = formatted.to_string();
    measured.push_str(&number_format_skip_width_glyphs(section));
    let usable_width_pt =
        (cell_width_pt - cell_padding.left - cell_padding.right - indent_pt).max(0.0);
    if excel_numeric_text_width_pt(&measured, style, normal_font) <= usable_width_pt {
        return None;
    }

    // Native Excel fills the same usable box with whole hash advances: the
    // 35pt issue cell therefore holds five 6pt hashes, not a clipped value.
    let hash_width_pt = excel_numeric_text_width_pt("#", style, normal_font).max(0.01);
    let count = (usable_width_pt / hash_width_pt).floor().max(1.0) as usize;
    Some("#".repeat(count))
}

/// Decode a conventional three- or four-section format's zero section when it
/// contains only quoted or escaped literal text (plus bracketed controls).
/// Value-dependent sections stay on the dependency's normal formatter path.
fn literal_zero_section_text(format: &str) -> Option<String> {
    let sections = number_format_sections(format)?;
    if !matches!(sections.len(), 3 | 4) {
        return None;
    }
    literal_number_format_text(format, 0.0)
}

/// Decode a literal-only numeric section without relying on unreleased
/// umya-spreadsheet fixes (upstream #361). Cells and chart axes share Excel's
/// section selection; a blank section means no label, not the raw number.
pub(crate) fn literal_number_format_text(format: &str, value: f64) -> Option<String> {
    let section = selected_number_format_section(format, value)?;
    let mut literal = String::with_capacity(section.len());
    let mut chars = section.chars();
    let mut in_quotes = false;
    while let Some(ch) = chars.next() {
        if in_quotes {
            if ch == '"' {
                in_quotes = false;
            } else {
                literal.push(ch);
            }
            continue;
        }

        match ch {
            '"' => in_quotes = true,
            '\\' => literal.push(chars.next()?),
            '[' => {
                let mut control = String::new();
                let mut closed = false;
                for control_char in chars.by_ref() {
                    if control_char == ']' {
                        closed = true;
                        break;
                    }
                    control.push(control_char);
                }
                if !closed || !is_non_rendering_number_format_control(&control) {
                    return None;
                }
            }
            ch if ch.is_whitespace() => literal.push(ch),
            _ => return None,
        }
    }

    (!in_quotes).then_some(literal)
}

/// The ink a number-format section's bracketed colour control names.
///
/// Excel's number-format grammar lets each section name one of eight colours,
/// or select a legacy palette entry with `Color N`; either wins over the
/// colour the cell's own font declares. Measured on
/// a native Excel 16 for Mac export (2026-09-28) of a one-factor probe
/// workbook — ten cells differing only in their selected section's colour
/// control — whose traces print every name as the fully saturated primary and
/// not a palette tint: Red `1 0 0`, Green `0 1 0`, Blue `0 0 1`, Cyan
/// `0 1 1`, Magenta `1 0 1`, Yellow `1 1 0`, White `1 1 1`, Black `0 0 0`.
/// The same probe prints `[Red]` over an explicit `FF0000FF` font as `1 0 0`
/// and `[Black]` over it as `0 0 0`, so `[Black]` sets black outright rather
/// than deferring to the font (issue #1776).
///
/// Quoted text and escaped/skip-width arguments are literal, matching
/// [`number_format_skip_width_glyphs`]: a `"[Red]"` section prints the name
/// and names no colour. Excel also accepts `[Color N]`, which indexes the
/// legacy palette at `N + 7`; Apache POI documents that a modified workbook
/// palette replaces the whole implicit default table.
fn number_format_section_color(
    section: &str,
    indexed_colors: Option<&[Option<Color>]>,
) -> Option<Color> {
    let mut chars = section.chars();
    let mut in_quotes = false;
    while let Some(ch) = chars.next() {
        if in_quotes {
            if ch == '"' {
                in_quotes = false;
            }
            continue;
        }
        match ch {
            '"' => in_quotes = true,
            '\\' | '_' | '*' => {
                chars.next();
            }
            '[' => {
                let control: String = chars.by_ref().take_while(|ch| *ch != ']').collect();
                if let Some(color) = named_number_format_color(&control)
                    .or_else(|| indexed_number_format_color(&control, indexed_colors))
                {
                    return Some(color);
                }
            }
            _ => {}
        }
    }
    None
}

/// Resolve a `Color1`–`Color56` control through the workbook palette, or the
/// implied Office palette when the workbook has no custom table.
fn indexed_number_format_color(
    control: &str,
    indexed_colors: Option<&[Option<Color>]>,
) -> Option<Color> {
    let control = control.trim().to_ascii_lowercase();
    let number: usize = control.strip_prefix("color")?.trim().parse().ok()?;
    if !(1..=56).contains(&number) {
        return None;
    }

    match indexed_colors {
        Some(colors) => colors.get(number + 7).copied().flatten(),
        None => DEFAULT_INDEXED_COLORS
            .get(number - 1)
            .map(|(red, green, blue)| Color::new(*red, *green, *blue)),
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

/// The primary a number-format colour name paints, or `None` for any other
/// bracketed control (a locale, a condition, an elapsed-time unit).
fn named_number_format_color(control: &str) -> Option<Color> {
    match control.to_ascii_lowercase().as_str() {
        "black" => Some(Color::new(0, 0, 0)),
        "blue" => Some(Color::new(0, 0, 255)),
        "cyan" => Some(Color::new(0, 255, 255)),
        "green" => Some(Color::new(0, 255, 0)),
        "magenta" => Some(Color::new(255, 0, 255)),
        "red" => Some(Color::new(255, 0, 0)),
        "white" => Some(Color::new(255, 255, 255)),
        "yellow" => Some(Color::new(255, 255, 0)),
        _ => None,
    }
}

/// The ink the section Excel selects for `value` paints, or `None` when that
/// section names no colour.
///
/// A format carrying a conditional section stays on the cell's own ink:
/// [`selected_number_format_section`] cannot pick one without a complete
/// predicate evaluator, and guessing the wrong section would paint the wrong
/// colour rather than merely mis-measure a width.
#[cfg(test)]
fn number_format_text_color(format_code: &str, value: f64) -> Option<Color> {
    number_format_text_color_with_palette(format_code, value, None)
}

fn number_format_text_color_with_palette(
    format_code: &str,
    value: f64,
    indexed_colors: Option<&[Option<Color>]>,
) -> Option<Color> {
    number_format_section_color(
        selected_number_format_section(format_code, value)?,
        indexed_colors,
    )
}

fn section_has_condition(section: &str) -> bool {
    let mut chars = section.chars();
    let mut in_quotes = false;
    while let Some(ch) = chars.next() {
        match ch {
            '"' => in_quotes = !in_quotes,
            '\\' | '_' | '*' if !in_quotes => {
                chars.next();
            }
            '[' if !in_quotes => {
                let control: String = chars.by_ref().take_while(|ch| *ch != ']').collect();
                if matches!(control.chars().next(), Some('<' | '>' | '=')) {
                    return true;
                }
            }
            _ => {}
        }
    }
    false
}

fn is_non_rendering_number_format_control(control: &str) -> bool {
    const COLORS: &[&str] = &[
        "black", "blue", "cyan", "green", "magenta", "red", "white", "yellow",
    ];
    let lowercase = control.to_ascii_lowercase();
    COLORS.contains(&lowercase.as_str())
        || lowercase
            .strip_prefix("color")
            .is_some_and(|index| !index.is_empty() && index.chars().all(|ch| ch.is_ascii_digit()))
        || lowercase
            .strip_prefix("$-")
            .is_some_and(|locale| !locale.is_empty())
}

/// A cell range within a sheet (1-indexed, inclusive).
#[derive(Debug, Clone, Copy)]
pub(crate) struct CellRange {
    pub(crate) start_col: u32,
    pub(crate) start_row: u32,
    pub(crate) end_col: u32,
    pub(crate) end_row: u32,
}

/// A (column, row) coordinate pair (1-indexed).
pub(crate) type CellPos = (u32, u32);

/// Info about a merged cell region, keyed by its top-left coordinate.
pub(super) struct MergeInfo {
    pub(super) col_span: u32,
    pub(super) row_span: u32,
}

/// Convert Excel column width (character units) to points.
/// OOXML widths are expressed relative to the Normal font's column unit. The
/// stored width already incorporates Excel's cell padding adjustment, so
/// print geometry must not add padding again. Excel prints each declared
/// column at an integer point count: probe calibri11frac (issue #621) shows
/// width 10.6 at the 6pt Calibri-11 unit printing 64pt, not 63.6pt.
pub(super) fn column_width_to_pt(char_width: f64, column_unit_pt: f64) -> f64 {
    round_half_up_pt(char_width * column_unit_pt)
}

/// Round to the nearest integer point, halves upward. Excel's column metric
/// rounds half UP, not half-even: the Times New Roman 13 probe lands exactly
/// on 6.500pt and prints a 7pt unit (issue #621). Inputs are non-negative.
fn round_half_up_pt(value: f64) -> f64 {
    (value + 0.5).floor()
}

/// Read the workbook's Normal font (the first `<font>` in `xl/styles.xml`)
/// straight from the archive; umya does not expose the stylesheet. Excel
/// derives all column print metrics from this font, not from cell fonts.
///
/// The first `<font>` is the Normal font as Excel reads it, not the one the
/// `Normal` cell style's `cellStyleXfs` entry points at: repointing that
/// entry at another `fontId`, one factor with a byte-identical re-zip control,
/// left both the probe workbook of issue #1094 and `03_inventory_en.xlsx`
/// exporting identically, while editing the first `<font>` moved every track.
///
/// `ui_script` is the user-interface script of the Excel being reproduced; it
/// picks the theme face a `<scheme>` font resolves to.
pub(super) fn extract_normal_font(
    data: &[u8],
    theme: Option<&umya_spreadsheet::structs::drawing::Theme>,
    ui_script: XlsxUiScript,
) -> Option<NormalFont> {
    use quick_xml::events::Event;
    use std::io::Read;

    let mut archive = zip::ZipArchive::new(std::io::Cursor::new(data)).ok()?;
    let theme_ui_script_faces: ThemeUiScriptFaces =
        read_theme_ui_script_faces(&mut archive, ui_script);
    let mut file = archive.by_name("xl/styles.xml").ok()?;
    let mut xml = String::new();
    file.read_to_string(&mut xml).ok()?;

    let mut reader = quick_xml::Reader::from_str(&xml);
    let mut in_first_font = false;
    let mut name: Option<String> = None;
    let mut size: Option<f64> = None;
    let mut font_color: Option<Color> = None;
    let mut theme_scheme: Option<ThemeFontSlot> = None;
    loop {
        match reader.read_event() {
            Ok(Event::Start(ref e)) if e.local_name().as_ref() == b"font" => {
                in_first_font = true;
            }
            Ok(Event::End(ref e)) if e.local_name().as_ref() == b"font" => break,
            Ok(Event::Empty(ref e)) if in_first_font => {
                let val = e
                    .try_get_attribute("val")
                    .ok()
                    .flatten()
                    .and_then(|a| String::from_utf8(a.value.into_owned()).ok());
                match e.local_name().as_ref() {
                    b"name" => name = val,
                    b"sz" => size = val.and_then(|v| v.parse::<f64>().ok()),
                    b"color" => font_color = normal_font_color(e, theme),
                    b"scheme" => theme_scheme = val.as_deref().and_then(ThemeFontSlot::parse),
                    _ => {}
                }
            }
            Ok(Event::Eof) | Err(_) => break,
            _ => {}
        }
    }
    let declared_family: String = name?;
    let (family, theme_scheme): (String, Option<ThemeFontSlot>) = match ui_script {
        XlsxUiScript::Hangul => (declared_family, theme_scheme),
        // A Latin UI resolves the scheme to the theme's Latin face, and that
        // face then behaves like one the font names outright: the issue #1094
        // probe prints the grid of a named Calibri once its theme points the
        // UI-script entry at Calibri. Folding it into `family` keeps every
        // measured named-face rule (row series, grid compaction, descent
        // floor) on the resolved face instead of the Hang face's series.
        XlsxUiScript::Latin => (
            theme_scheme
                .and_then(|slot| theme_ui_script_faces.face(slot))
                .map_or(declared_family, str::to_string),
            None,
        ),
    };
    Some(NormalFont {
        family,
        size_pt: size.unwrap_or(11.0),
        color: font_color,
        theme_scheme,
        theme_ui_script_faces,
    })
}

/// What Excel for Mac 16.118 prints in place of a missing font of the East Asian
/// character set `charset`.
fn excel_face_of_charset(charset: u8) -> Option<&'static str> {
    match charset {
        128 => Some("MS Mincho"),
        129 => Some("Malgun Gothic"),
        134 => Some("SimSun"),
        136 => Some("PMingLiU"),
        _ => None,
    }
}

/// What the workbook says about its fonts: the face that Excel takes for the
/// character set of each `<font>` in `xl/styles.xml`.
pub(super) fn extract_declared_fonts(data: &[u8]) -> StyleSheet {
    use quick_xml::events::Event;
    use std::io::Read;

    let mut alternate_font_names: HashMap<String, String> = HashMap::new();
    let mut xml = String::new();
    let is_read: bool =
        zip::ZipArchive::new(std::io::Cursor::new(data)).is_ok_and(|mut archive| {
            archive
                .by_name("xl/styles.xml")
                .is_ok_and(|mut file| file.read_to_string(&mut xml).is_ok())
        });
    let mut reader = quick_xml::Reader::from_str(if is_read { &xml } else { "" });
    let mut name: Option<String> = None;
    let mut face: Option<&'static str> = None;
    loop {
        match reader.read_event() {
            Ok(Event::Start(ref e)) if e.local_name().as_ref() == b"font" => {
                (name, face) = (None, None);
            }
            Ok(Event::Empty(ref e)) => match e.local_name().as_ref() {
                b"name" => name = crate::parser::xml_util::get_attr_str(e, b"val"),
                b"charset" => {
                    face = crate::parser::xml_util::get_attr_str(e, b"val")
                        .and_then(|charset| charset.trim().parse().ok())
                        .and_then(excel_face_of_charset);
                }
                _ => {}
            },
            Ok(Event::End(ref e)) => match e.local_name().as_ref() {
                b"font" => {
                    if let (Some(name), Some(face)) = (name.take(), face.take()) {
                        alternate_font_names
                            .entry(name.trim().to_ascii_lowercase())
                            .or_insert_with(|| face.to_string());
                    }
                }
                b"fonts" => break,
                _ => {}
            },
            Ok(Event::Eof) | Err(_) => break,
            _ => {}
        }
    }
    StyleSheet {
        alternate_font_names,
        ..StyleSheet::default()
    }
}

/// Read an explicit workbook indexed-colour palette. With no such table,
/// Excel uses the legacy default palette encoded below; once the table exists,
/// its complete indexed sequence is authoritative (issue #1923).
pub(super) fn extract_indexed_colors(data: &[u8]) -> Option<Vec<Option<Color>>> {
    use quick_xml::events::Event;
    use std::io::Read;

    let mut archive = zip::ZipArchive::new(std::io::Cursor::new(data)).ok()?;
    let mut file = archive.by_name("xl/styles.xml").ok()?;
    let mut xml = String::new();
    file.read_to_string(&mut xml).ok()?;

    let mut reader = quick_xml::Reader::from_str(&xml);
    let mut in_indexed_colors: bool = false;
    let mut indexed_colors: Vec<Option<Color>> = Vec::new();
    loop {
        match reader.read_event() {
            Ok(Event::Start(ref element)) if element.local_name().as_ref() == b"indexedColors" => {
                in_indexed_colors = true;
            }
            Ok(Event::End(ref element))
                if element.local_name().as_ref() == b"indexedColors" && in_indexed_colors =>
            {
                return Some(indexed_colors);
            }
            Ok(Event::Empty(ref element)) if element.local_name().as_ref() == b"indexedColors" => {
                return Some(Vec::new());
            }
            Ok(Event::Empty(ref element)) | Ok(Event::Start(ref element))
                if in_indexed_colors && element.local_name().as_ref() == b"rgbColor" =>
            {
                let color = element
                    .try_get_attribute("rgb")
                    .ok()
                    .flatten()
                    .and_then(|attribute| String::from_utf8(attribute.value.into_owned()).ok())
                    .and_then(|argb| crate::parser::xml_util::parse_argb_color(&argb));
                indexed_colors.push(color);
            }
            Ok(Event::Eof) | Err(_) => return None,
            _ => {}
        }
    }
}

/// Match umya's ordinary style-color precedence without invoking its mutually
/// clearing setters in XML attribute order. Some exporters retain RGB beside
/// a theme selector; that fallback must not turn a black themed header white.
fn normal_font_color(
    element: &quick_xml::events::BytesStart<'_>,
    theme: Option<&umya_spreadsheet::structs::drawing::Theme>,
) -> Option<Color> {
    let attribute = |name: &str| -> Option<String> {
        let attribute = element.try_get_attribute(name).ok().flatten()?;
        String::from_utf8(attribute.value.into_owned()).ok()
    };
    let tint: Option<f64> = attribute("tint").and_then(|value| value.parse().ok());
    for name in ["indexed", "theme", "rgb"] {
        let Some(value) = attribute(name) else {
            continue;
        };
        let mut color = umya_spreadsheet::Color::default();
        match name {
            "indexed" | "theme" => {
                let Ok(index) = value.parse::<u32>() else {
                    continue;
                };
                if name == "indexed" {
                    color.set_indexed(index);
                } else {
                    color.set_theme_index(index);
                }
            }
            _ => {
                color.set_argb(value);
            }
        }
        if let Some(tint) = tint {
            color.set_tint(tint);
        }
        if let Some(resolved) = resolve_style_color(&color, theme) {
            return Some(resolved);
        }
    }
    None
}

/// The theme script tag of a Korean user interface. Excel resolves a
/// `<scheme>` font through the theme's per-script face list by the *UI*
/// script, not by the text's own script: the reference Mac runs a Korean UI,
/// so even ASCII cells of a scheme font paint and lay out in the `Hang` face
/// (issues #1047, #1094, #1380). The historical XLSX ground truths
/// were exported there, which is why [`XlsxUiScript::Hangul`] is the default;
/// a Latin-script UI resolves to the theme's `<a:latin>` face instead.
const HANGUL_SCRIPT_TAG: &str = "Hang";

/// Which of the theme's two font schemes a `<scheme val="..."/>` defers to.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(super) enum ThemeFontSlot {
    /// `<a:majorFont>`, the headings scheme.
    Major,
    /// `<a:minorFont>`, the body scheme every Normal font defers to.
    Minor,
}

impl ThemeFontSlot {
    /// The slot a stylesheet or rich-run `scheme` value names; `none` and
    /// anything unknown name no slot.
    pub(super) fn parse(scheme_value: &str) -> Option<Self> {
        match scheme_value {
            "major" => Some(Self::Major),
            "minor" => Some(Self::Minor),
            _ => None,
        }
    }
}

/// The resolved UI-script face in each of the workbook's two font schemes.
/// Under a Korean UI, Excel uses the `<a:font script="Hang" .../>` face when
/// present; if it is absent, it uses the scheme's `<a:ea typeface="..."/>`
/// face before falling back to the font's declared family. Under a Latin UI
/// it uses the scheme's `<a:latin typeface="..."/>` face.
///
/// Excel resolves a `<scheme>` font's face through these theme entries rather
/// than always using its declared family, which is what makes the same Calibri
/// lay out, paint and price its columns against different faces in different
/// workbooks (issues #1094, #1380, #1711).
#[derive(Debug, Clone, PartialEq, Eq, Default)]
pub(super) struct ThemeUiScriptFaces {
    pub(super) major: Option<String>,
    pub(super) minor: Option<String>,
}

impl ThemeUiScriptFaces {
    /// The UI-script face of `slot`, when the theme names one.
    pub(super) fn face(&self, slot: ThemeFontSlot) -> Option<&str> {
        match slot {
            ThemeFontSlot::Major => self.major.as_deref(),
            ThemeFontSlot::Minor => self.minor.as_deref(),
        }
    }
}

/// Read each scheme's face for `ui_script`: for Hangul its Hang face, falling
/// back to its nonempty East Asian face; for Latin its nonempty Latin face.
fn read_theme_ui_script_faces(
    archive: &mut zip::ZipArchive<std::io::Cursor<&[u8]>>,
    ui_script: XlsxUiScript,
) -> ThemeUiScriptFaces {
    use quick_xml::events::Event;
    use std::io::Read;

    // Some exported packages retain obsolete theme parts. The workbook
    // relationship is authoritative; archive order is only a malformed-
    // package fallback.
    let related_part: Option<String> = read_related_theme_part_name(archive);
    let part: Option<String> = match related_part {
        Some(part) if archive.by_name(&part).is_ok() => Some(part),
        Some(_) => None,
        None => archive
            .file_names()
            .filter_map(Result::ok)
            .find(|name| name.starts_with("xl/theme/") && name.ends_with(".xml"))
            .map(|name| name.into_owned()),
    };
    let Some(part): Option<String> = part else {
        return ThemeUiScriptFaces::default();
    };
    let mut xml = String::new();
    if archive
        .by_name(&part)
        .ok()
        .and_then(|mut file| file.read_to_string(&mut xml).ok())
        .is_none()
    {
        return ThemeUiScriptFaces::default();
    }

    let mut hang_faces = ThemeUiScriptFaces::default();
    let mut east_asian_faces = ThemeUiScriptFaces::default();
    let mut latin_faces = ThemeUiScriptFaces::default();
    let mut reader = quick_xml::Reader::from_str(&xml);
    let mut open_slot: Option<ThemeFontSlot> = None;
    loop {
        match reader.read_event() {
            Ok(Event::Start(ref e)) => match e.local_name().as_ref() {
                b"majorFont" => open_slot = Some(ThemeFontSlot::Major),
                b"minorFont" => open_slot = Some(ThemeFontSlot::Minor),
                b"font" => {
                    if theme_font_names_hangul_script(e)
                        && let Some(slot) = open_slot
                    {
                        set_theme_font_face(&mut hang_faces, slot, theme_font_typeface(e));
                    }
                }
                b"ea" => {
                    if let Some(slot) = open_slot {
                        set_theme_font_face(&mut east_asian_faces, slot, theme_font_typeface(e));
                    }
                }
                b"latin" => {
                    if let Some(slot) = open_slot {
                        set_theme_font_face(&mut latin_faces, slot, theme_font_typeface(e));
                    }
                }
                _ => {}
            },
            Ok(Event::End(ref e))
                if matches!(e.local_name().as_ref(), b"majorFont" | b"minorFont") =>
            {
                open_slot = None;
            }
            Ok(Event::Empty(ref e)) => match e.local_name().as_ref() {
                b"font" => {
                    if theme_font_names_hangul_script(e)
                        && let Some(slot) = open_slot
                    {
                        set_theme_font_face(&mut hang_faces, slot, theme_font_typeface(e));
                    }
                }
                b"ea" => {
                    if let Some(slot) = open_slot {
                        set_theme_font_face(&mut east_asian_faces, slot, theme_font_typeface(e));
                    }
                }
                b"latin" => {
                    if let Some(slot) = open_slot {
                        set_theme_font_face(&mut latin_faces, slot, theme_font_typeface(e));
                    }
                }
                _ => {}
            },
            Ok(Event::Eof) | Err(_) => break,
            _ => {}
        }
    }
    match ui_script {
        XlsxUiScript::Hangul => ThemeUiScriptFaces {
            major: hang_faces.major.or(east_asian_faces.major),
            minor: hang_faces.minor.or(east_asian_faces.minor),
        },
        XlsxUiScript::Latin => latin_faces,
    }
}

/// Resolve the theme part selected by the workbook's internal relationship.
fn read_related_theme_part_name(
    archive: &mut zip::ZipArchive<std::io::Cursor<&[u8]>>,
) -> Option<String> {
    use quick_xml::events::Event;
    use std::io::Read;

    let mut xml = String::new();
    archive
        .by_name("xl/_rels/workbook.xml.rels")
        .ok()?
        .read_to_string(&mut xml)
        .ok()?;

    let mut reader = quick_xml::Reader::from_str(&xml);
    loop {
        match reader.read_event() {
            Ok(Event::Start(ref element) | Event::Empty(ref element))
                if element.local_name().as_ref() == b"Relationship" =>
            {
                let relationship_type: String = relationship_attribute(element, "Type")?;
                if !relationship_type.ends_with("/theme") {
                    continue;
                }
                if relationship_attribute(element, "TargetMode")
                    .is_some_and(|mode| mode.eq_ignore_ascii_case("external"))
                {
                    return None;
                }
                let target: String = relationship_attribute(element, "Target")?;
                return package_part_path("xl/workbook.xml", &target);
            }
            Ok(Event::Eof) | Err(_) => return None,
            _ => {}
        }
    }
}

/// Decode one relationship attribute with XML character references applied.
fn relationship_attribute(
    element: &quick_xml::events::BytesStart<'_>,
    name: &str,
) -> Option<String> {
    let attribute = element.try_get_attribute(name).ok()??;
    attribute
        .normalized_value(OOXML_XML_VERSION)
        .ok()
        .map(|value| value.into_owned())
}

/// Resolve an OPC relationship target against its source part's directory.
fn package_part_path(source_part: &str, target: &str) -> Option<String> {
    let is_absolute: bool = target.starts_with('/');
    let mut segments: Vec<String> = if is_absolute {
        Vec::new()
    } else {
        source_part
            .rsplit_once('/')?
            .0
            .split('/')
            .map(str::to_string)
            .collect()
    };

    for segment in target.trim_start_matches('/').split('/') {
        match segment {
            "" | "." => {}
            ".." => {
                segments.pop()?;
            }
            _ => segments.push(segment.to_string()),
        }
    }
    (!segments.is_empty()).then(|| segments.join("/"))
}

/// Whether a theme `<a:font>` entry supplies the Korean UI's face.
fn theme_font_names_hangul_script(element: &quick_xml::events::BytesStart<'_>) -> bool {
    element
        .try_get_attribute("script")
        .ok()
        .flatten()
        .is_some_and(|script| script.value.as_ref() == HANGUL_SCRIPT_TAG.as_bytes())
}

/// Decode a nonempty theme typeface name, including numeric XML references.
fn theme_font_typeface(element: &quick_xml::events::BytesStart<'_>) -> Option<String> {
    element
        .try_get_attribute("typeface")
        .ok()
        .flatten()
        .and_then(|attribute| attribute.normalized_value(OOXML_XML_VERSION).ok())
        .map(|face| face.trim().to_string())
        .filter(|face| !face.is_empty())
}

/// Record the face for one of the theme's two font schemes.
fn set_theme_font_face(
    faces: &mut ThemeUiScriptFaces,
    slot: ThemeFontSlot,
    typeface: Option<String>,
) {
    match slot {
        ThemeFontSlot::Major => faces.major = typeface,
        ThemeFontSlot::Minor => faces.minor = typeface,
    }
}

/// The workbook's Normal font: the `xl/styles.xml` font that cells and
/// header/footer prefixes with no style of their own inherit, and the font
/// Excel derives every column print metric from.
#[derive(Debug, Clone, PartialEq)]
pub(super) struct NormalFont {
    /// The family the font declares — or, under a Latin UI script, the
    /// theme's Latin face its `<scheme>` resolves to (see `theme_scheme`).
    pub(super) family: String,
    pub(super) size_pt: f64,
    pub(super) color: Option<Color>,
    /// The theme font scheme the font defers its face to
    /// (`<scheme val="minor"/>`), or `None` when it names the face outright.
    /// Under a Latin UI script it is always `None`: the scheme's Latin face
    /// is already folded into `family` and lays out as a named face would.
    ///
    /// Excel then lays rows out, paints cells and prices columns against
    /// whatever the scheme resolves to, which is not necessarily `family`:
    /// on the reference machine the minor scheme of the standard Office
    /// theme resolves to the locale UI face (Malgun Gothic), so the same
    /// declared Calibri 11 gives a 17pt default row against a scheme-less
    /// 15pt (issue #1047), and a declared Calibri 12 embeds Malgun Gothic and
    /// prices a 7pt column unit against Calibri's 6pt (issue #1380).
    pub(super) theme_scheme: Option<ThemeFontSlot>,
    /// The theme-resolved UI-script faces: under a Korean UI the Hang face,
    /// else the nonempty East Asian face; under a Latin UI the Latin face.
    /// Only bears on a font with a `<scheme>`: that is the list Excel
    /// resolves such a font through (issues #1094, #1711), including cell
    /// fonts carrying a `<scheme>` of their own.
    pub(super) theme_ui_script_faces: ThemeUiScriptFaces,
}

impl NormalFont {
    /// Whether the font defers its face to a theme font scheme at all.
    pub(super) fn uses_theme_scheme(&self) -> bool {
        self.theme_scheme.is_some()
    }

    /// The face Excel resolves this font to on the reference machine: the
    /// theme's Hang face, then its nonempty East Asian face, else the family
    /// it declares. A scheme font over a theme with neither usable face stays
    /// on its declared family, exactly as issue #1141 measured it. Under a
    /// Latin UI script this is `family`, which already holds the Latin face.
    pub(super) fn resolved_family(&self) -> &str {
        self.theme_scheme
            .and_then(|slot| self.theme_ui_script_faces.face(slot))
            .unwrap_or(&self.family)
    }

    /// Whether the face is the theme's UI-script face rather than the
    /// declared family — the fonts Excel does not remap or compact on the
    /// printed grid (issue #1094).
    pub(super) fn resolves_through_theme_script_faces(&self) -> bool {
        self.theme_scheme
            .and_then(|slot| self.theme_ui_script_faces.face(slot))
            .is_some()
    }
}

/// Max digit advance of Calibri (and metrically identical Carlito), Excel's
/// default Normal font — the last-resort metric when a family is unknown to
/// the reference table and no real face resolves.
const CALIBRI_DIGIT_ADVANCE_EM: f64 = 0.506836;

/// Reference maximum digit advances (em over U+0030..=U+0039) of the faces
/// Excel prints with, read from their `hmtx` tables: most by the issue #621
/// probe tooling from the faces Excel ships, Tahoma from the subsets a Word
/// export embeds (issue #2235). These outrank live font resolution on
/// purpose: the converting machine may substitute a digit-incompatible face
/// (Calibri → Liberation Sans advances 0.556em against Calibri's 0.5068),
/// which would shift column geometry per machine, while Excel's own print
/// metric always comes from the face Excel resolves. The table also keeps
/// wasm and font-less environments on the exact native-Excel numbers.
///
/// `bold` selects the cell's own weight. Calibri/Carlito, Arial/Helvetica/
/// Liberation Sans, Times New Roman, and Courier New are read directly from
/// Excel's own `arial.ttf`/`arialbd.ttf`, `times.ttf`/`timesbd.ttf`, and the
/// system `Courier New.ttf`/`Courier New Bold.ttf` with `fontTools`: all four
/// keep the identical digit width at both weights, so `bold` is a no-op for
/// them. Cambria, Verdana, Segoe UI/Selawik, and Malgun Gothic are each
/// measured to widen their digits when bold (issue #1623), and so is Tahoma,
/// read from the subsets a Word export embeds (issue #2235); each gets its
/// own bold entry. Do not add a family here without measuring both weights
/// first — the four no-op families are the exception, not the default.
pub(super) fn reference_digit_advance_em(family: &str, bold: bool) -> Option<f64> {
    match family.to_ascii_lowercase().as_str() {
        "calibri" | "carlito" => Some(CALIBRI_DIGIT_ADVANCE_EM),
        // Segoe UI and its OFL fallback Selawik both advance every regular
        // decimal digit by 1104/2048em (issue #1472); their line metrics
        // differ. Selawik's bold digits (1178/2048em) are read directly from
        // this crate's own bundled `Selawik-Bold.ttf`; Segoe UI itself is not
        // shipped on this platform to check, but shares Selawik's design and
        // regular-weight figure, so the same bold/regular split is applied
        // (issue #1623).
        "segoe ui" | "selawik" => Some(if bold { 0.575195312500 } else { 0.5390625 }),
        "arial" | "helvetica" | "liberation sans" => Some(0.556152),
        // Verdana's bold digits (1456/2048em) are ~12% wider than regular
        // (1302/2048em), read from Excel's own `Verdana Bold.ttf` (#1623).
        "verdana" => Some(if bold { 0.7109375 } else { 0.635742 }),
        // Tahoma's bold digits (1304/2048em) are ~17% wider than regular
        // (1118/2048em), read from the Tahoma and Tahoma Bold subsets a
        // Microsoft Word export embeds. Without these a host lacking Tahoma
        // priced its columns on Liberation Sans, its paint substitute, and
        // a 10pt column unit rounded to 6pt where Tahoma gives 5pt (issue
        // #2235).
        "tahoma" => Some(if bold { 0.63671875 } else { 0.5458984375 }),
        "courier new" => Some(0.600098),
        "times new roman" => Some(0.500000),
        // Malgun Gothic's bold digits (1187/2048em) are ~5% wider than
        // regular (1128/2048em), read from Excel's own `malgunbd.ttf`
        // (issue #1623) — this family was already known not to share every
        // metric across weight (issues #1097, #1199, #1208, #1627).
        "malgun gothic" | "맑은 고딕" => Some(if bold { 0.579589843750 } else { 0.550781 }),
        // Cambria's bold digits (1213/2048em) are ~7% wider than regular
        // (1134/2048em), read from Excel's own `Cambriab.ttf`. A 42pt bold
        // title priced on the regular figure undershot its whole-point left
        // inset by a full step against a native Excel for Mac export
        // (issue #1623).
        "cambria" => Some(if bold { 0.59228515625 } else { 0.5537109375 }),
        _ => None,
    }
}

/// The maximum digit advance, in em, of the face `family` names at `bold`'s
/// weight: the reference table first, then the live face, then Excel's
/// default Normal font.
///
/// Shared by the column metric and the single-line width estimate, but not
/// necessarily at the same `bold`: [`estimate_line_width_pt`] always passes
/// `false`, since a single-line width estimate does not model bold's effect
/// on digit advance, while the per-cell inset callers below pass the cell's
/// real weight. Both callers still resolve the same family through the same
/// lookup order.
pub(super) fn digit_advance_em(family: &str, bold: bool) -> f64 {
    reference_digit_advance_em(family, bold)
        .or_else(|| crate::render::pdf::max_digit_advance_em(family, bold))
        .unwrap_or(CALIBRI_DIGIT_ADVANCE_EM)
}

/// Points Excel allots to one column character unit for the given font:
/// `round_half_up(max digit advance × size)` — an INTEGER point count.
/// Measured on 17 one-factor native Excel-for-Mac probes (issue #621); the
/// probe set discriminates this model from every integer-96dpi-pixel model
/// (Calibri 10 → 5pt, where pixel-ceiling gave 7px = 5.25pt) and from other
/// rounding modes (Times New Roman 13 = 6.500 → 7 kills half-even; Calibri 9
/// and Verdana 11 kill truncation; Calibri 10 and Verdana 10 kill ceiling).
///
/// `bold` matters only for the per-cell inset callers below: the column
/// width itself is always priced off the workbook Normal font, which this
/// crate does not model as bold (issue #366 already excludes cell fonts from
/// column width entirely).
pub(super) fn column_unit_pt(family: &str, size_pt: f64, bold: bool) -> f64 {
    round_half_up_pt(digit_advance_em(family, bold) * size_pt)
}

/// Points Excel ends a cell's text left of the cell's own right gridline.
///
/// The inset is a quarter of the cell font's whole-point column unit, rounded
/// up. Issue #1232 measured both sides over 48 native Excel-for-Mac probe rows:
/// this right side is one point behind [`cell_left_inset_pt`] at every family
/// and size. [`aligned_cell_padding`] rebalances that asymmetric pair into
/// equal sides for a centred cell while preserving its total width.
pub(super) fn cell_right_inset_pt(family: &str, size_pt: f64, bold: bool) -> f64 {
    right_inset_for_unit_pt(column_unit_pt(family, size_pt, bold))
}

/// [`cell_right_inset_pt`] priced straight on a column unit, for the callers
/// that hold the unit rather than the font that produced it.
fn right_inset_for_unit_pt(column_unit_pt: f64) -> f64 {
    (column_unit_pt / 4.0).ceil()
}

/// [`cell_left_inset_pt`] priced straight on a column unit.
fn left_inset_for_unit_pt(column_unit_pt: f64) -> f64 {
    right_inset_for_unit_pt(column_unit_pt) + 1.0
}

/// Points Excel starts a cell's text right of the cell's own left gridline.
///
/// The inset is not the constant [`XLSX_CELL_PADDING`] states: it is a whole
/// point that steps with the *cell* font's own column unit, so a title starts
/// further in than the body line under it in the same column.
///
/// One native Excel for Mac export of a one-factor probe (issue #1165): 37
/// rows of one left-aligned `8` in a 65pt column, one (family, size) each,
/// boxed ruler cells printing the column gridlines as border fills so the
/// boundary is drawn rather than inferred. Pen origins from
/// `mutool draw -F trace`, every one a whole point off the ruled boundary:
///
/// | family | size | inset |
/// | --- | --- | ---: |
/// | Calibri | 6, 7, 8 | 2 |
/// | Calibri | 9 - 16 | 3 |
/// | Calibri | 17 - 24 | 4 |
/// | Calibri | 25 - 32 | 5 |
/// | Calibri | 33, 36 | 6 |
/// | Arial | 8 | 2 |
/// | Arial | 10 - 14 | 3 |
/// | Arial | 16 - 20 | 4 |
/// | Arial | 24 | 5 |
/// | Arial | 32 | 6 |
/// | Times New Roman | 11, 16 | 3 |
/// | Times New Roman | 18 | 4 |
/// | Verdana | 10, 11 | 3 |
/// | Century Gothic | 14 | 3 |
/// | Century Gothic | 24 | 5 |
/// | Century Gothic | 30 | 6 |
/// | Segoe UI | 11, 14 | 3 |
///
/// The step is not at the same size in each family — Calibri 16 takes 3 where
/// Arial 16 takes 4 — so the driver is not the point size. It is the
/// whole-point digit advance the column-width model already carries, a
/// quarter of it: `ceil(unit / 4) + 1`. All 37 rows fit exactly, and the
/// Calibri 11 controls that bracket the sweep both read 3.
///
/// The same rule accounts for the corpus residual that filed the issue: the
/// reported workbook's column B steps 3pt from a Segoe UI 14 body line
/// (unit 8, inset 3) to a Century Gothic 30 title (unit 17, inset 6), and its
/// column F steps 2pt from Segoe UI 11 (unit 6, inset 3) to Century Gothic 24
/// (unit 13, inset 5) — the 3.0pt and 2.0pt the native export was measured to
/// carry.
///
/// This probe read the left inset only. Issue #1232's own probe, which read
/// both sides of the same step, has the right inset one point behind it at
/// every size. [`aligned_cell_padding`] rebalances that asymmetric pair for a
/// centred cell, preserving its total width while centring on the column.
///
/// `bold` must be the cell's own weight: Calibri, Arial and Times New Roman
/// keep the same digit width at every weight, but Cambria and Verdana do not
/// (see [`reference_digit_advance_em`]), so a bold cell in one of those two
/// prices a wider unit and can take a whole point more inset than a regular
/// cell of the same family and size — measured on a 12-row native Excel for
/// Mac probe of Cambria 11/24/36/42/48 regular vs bold (issue #1623): the
/// step lands at 36 (6 vs 7) and 42 (7 vs 8), and coincides at 11, 24 and 48
/// where the rounded whole-point unit happens to land in the same
/// `ceil(unit / 4)` bracket either way.
pub(super) fn cell_left_inset_pt(family: &str, size_pt: f64, bold: bool) -> f64 {
    left_inset_for_unit_pt(column_unit_pt(family, size_pt, bold))
}

/// The box of a cell laid out in `style`: the font the cell states, else the
/// workbook Normal font it inherits, else Excel's own Calibri 11 default — the
/// same fallback order the cell's runs resolve through. The vertical sides do
/// not vary with the font; only the horizontal pair does (issues #1165, #1232),
/// and the horizontal pair also varies with the cell's own bold flag for a
/// family whose digit advance changes with weight (issue #1623).
fn styled_cell_padding(style: &TextStyle, normal_font: Option<&NormalFont>) -> Insets {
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
    Insets {
        left: cell_left_inset_pt(family, size_pt, bold),
        right: cell_right_inset_pt(family, size_pt, bold),
        ..XLSX_CELL_PADDING
    }
}

/// The table-level cell box inherited by cells in the workbook Normal font.
/// The Normal font's own weight is not modelled — [`resolve_column_unit_pt`]
/// already excludes cell fonts from column pricing entirely (issue #366),
/// and no probe has measured a bold Normal font's column unit.
pub(super) fn default_cell_padding(normal_font: Option<&NormalFont>) -> Insets {
    styled_cell_padding(&TextStyle::default(), normal_font)
}

/// Space advance of Calibri (and metrically identical Carlito), Excel's
/// default Normal font — the last-resort metric when a family is unknown to
/// the reference table and no real face resolves.
const CALIBRI_SPACE_ADVANCE_EM: f64 = 0.226074;

/// Reference space advances (U+0020, in em) of the faces Excel itself ships,
/// read from their `hmtx` tables. Reference-first for the same reason the
/// digit table above is: the converting machine may substitute a metrically
/// different face, while Excel's own indent comes from the face Excel
/// resolves. The family set is kept in step with that table.
fn reference_space_advance_em(family: &str) -> Option<f64> {
    match family.to_ascii_lowercase().as_str() {
        "calibri" | "carlito" => Some(CALIBRI_SPACE_ADVANCE_EM),
        // The issue #982 workbook's two-level instruction-panel indent is
        // measured before document-scoped fallback faces are materialized.
        // Pin Segoe UI and its Selawik fallback to their
        // shared 561/2048em space so parsing cannot fall back to Calibri's
        // narrower 0.226074em space (issue #1472).
        "segoe ui" | "selawik" => Some(0.27392578125),
        "arial" | "helvetica" | "liberation sans" => Some(0.277832),
        "verdana" => Some(0.351562),
        "courier new" => Some(0.600098),
        "times new roman" => Some(0.250000),
        "malgun gothic" | "맑은 고딕" => Some(0.351562),
        _ => None,
    }
}

/// The space advance, in em, of the face `family` names: the reference table
/// first, then the live face, then Excel's default Normal font.
fn space_advance_em(family: &str) -> f64 {
    reference_space_advance_em(family)
        .or_else(|| crate::render::pdf::space_advance_em(family))
        .unwrap_or(CALIBRI_SPACE_ADVANCE_EM)
}

/// One indent level is three spaces (ECMA-376 §18.8.1, `indent`: "an
/// increment of 1 represents 3 spaces").
const SPACES_PER_INDENT_LEVEL: f64 = 3.0;

/// Points Excel insets an indented cell's text per `<alignment indent="N"/>`
/// level: three spaces of the workbook **Normal** font, each rounded to the
/// whole-point advance grid the column unit already sits on.
///
/// Measured over ten Normal fonts in eleven one-factor native Excel-for-Mac
/// exports, each workbook holding indent-0/indent-N pairs whose only
/// difference is the level (issue #1109):
///
/// | Normal font | space | rounded | unit |
/// | --- | ---: | ---: | ---: |
/// | Calibri 6 | 1.36 | 1 | 3 |
/// | Calibri 8 | 1.81 | 2 | 6 |
/// | Calibri 11 | 2.49 | 2 | 6 |
/// | Calibri 14 | 3.17 | 3 | 9 |
/// | Calibri 16 | 3.62 | 4 | 12 |
/// | Arial 9 | 2.50 | 3 | 9 |
/// | Arial 11 | 3.06 | 3 | 9 |
/// | Arial 20 | 5.56 | 6 | 18 |
/// | Times New Roman 11 | 2.75 | 3 | 9 |
/// | Courier New 11 | 6.60 | 7 | 21 |
///
/// The rounding is what makes this three *whole-point* spaces rather than
/// three fractional ones: Calibri 11 prints 6pt where `3 × 2.49` is 7.46,
/// and Courier New 11 prints 21pt where `3 × 6.60` is 19.8. Cell fonts do
/// not participate — 8pt, 11pt and 22pt cells in one workbook all moved by
/// the same unit, as they do for the column metric (issue #366).
pub(super) fn indent_unit_pt(family: &str, size_pt: f64) -> f64 {
    SPACES_PER_INDENT_LEVEL * round_half_up_pt(space_advance_em(family) * size_pt)
}

/// The indent unit for a sheet whose Normal font is `normal_font`, priced
/// on the face that font resolves to.
///
/// The fallback is Excel's own default Normal font rather than the dominant
/// cell font `resolve_column_unit_pt` falls back to: a workbook with no
/// readable `xl/styles.xml` has no `cellXfs` to carry an indent either, so
/// nothing reaches this with a level to scale.
pub(super) fn resolve_indent_unit_pt(normal_font: Option<&NormalFont>) -> f64 {
    match normal_font {
        Some(font) => indent_unit_pt(font.resolved_family(), font.size_pt),
        None => indent_unit_pt("Calibri", 11.0),
    }
}

/// ECMA-376 §18.3.1.81's default for `sheetFormatPr@baseColWidth`, which
/// Excel for Mac applies when the sheet writes the element without the
/// attribute (the issue #621 probes, all of which declared the element).
const ECMA_BASE_COLUMN_WIDTH_CHARS: u32 = 8;

/// Excel for Mac's own default column ("10.83" in its UI), applied when the
/// sheet writes no `<sheetFormatPr>` element at all (issue #1656).
const EXCEL_MAC_BASE_COLUMN_WIDTH_CHARS: u32 = 10;

/// The character base a sheet's default columns are priced on.
///
/// A declared `baseColWidth` wins. Otherwise the base depends on whether the
/// worksheet wrote `<sheetFormatPr>` at all, which umya's model cannot tell
/// apart. Measured one factor per native Excel-for-Mac export of
/// `100-customers.xlsx` (issue #1656): with no element the default column
/// prints 75pt on a 7pt unit, adding `<sheetFormatPr defaultRowHeight="15"/>`
/// alone drops it to 61pt, and `baseColWidth="10"` restores 75pt; the 6pt and
/// 8pt units answered 65 and 85pt. Those readings all sit in the bracket
/// where the padding [`default_column_width_pt`] adds is 5pt, so they
/// identify the base and not the padding — that function's doc comment
/// carries the padding rule.
pub(super) fn base_column_width_chars(
    declared_base_col_width_chars: Option<u32>,
    has_sheet_format_properties: bool,
) -> u32 {
    declared_base_col_width_chars.unwrap_or(if has_sheet_format_properties {
        ECMA_BASE_COLUMN_WIDTH_CHARS
    } else {
        EXCEL_MAC_BASE_COLUMN_WIDTH_CHARS
    })
}

/// Width in points of a column with no `<col>` entry.
///
/// With no declared `defaultColWidth` either, Excel prints
/// `baseColWidth × unit` points — not 8.43 character units — with the base
/// from `base_column_width_chars`, plus the Normal font's own horizontal
/// inset pair ([`cell_left_inset_pt`] + [`cell_right_inset_pt`], i.e.
/// `2 × ceil(unit / 4) + 1`). Measured by the issue #621 probes: base-8
/// workbooks print 45/53/61pt at unit 5/6/7, and the round-3 probes
/// calibri11base10/calibri11base12 (`<sheetFormatPr baseColWidth="10|12"/>`,
/// no defaultColWidth, 6pt Calibri-11 unit) print 65pt and 77pt default
/// columns — killing the ignore-baseColWidth model (53pt). When the sheet
/// does declare `defaultColWidth`, it outranks `baseColWidth` (ECMA-376
/// §18.3.1.81) and quantizes like any declared width: the issue #1656 probe
/// declaring `defaultColWidth="8.43"` printed `round_half_up(8.43 × 7) = 59pt`.
///
/// The padding reads as a constant 5pt only between the 5pt and 8pt units,
/// which is all the #621 probes covered. The issue #1657 sweep — 17
/// one-factor native Excel-for-Mac exports of
/// `issue_1657_default_column_padding_probe.xlsx`, a base-8 sheet with no
/// `<cols>` varying only the Normal font, each column pitch read from the
/// five row-1 pen origins and identical across the page — carries it over
/// all three brackets:
///
/// | Normal font | unit | default column | `8 × unit` | padding |
/// | --- | ---: | ---: | ---: | ---: |
/// | Arial 6 | 3 | 27 | 24 | 3 |
/// | Arial 7, Calibri 8 | 4 | 35 | 32 | 3 |
/// | Arial 9, Calibri 9 | 5 | 45 | 40 | 5 |
/// | Arial 10, Arial 11 | 6 | 53 | 48 | 5 |
/// | Arial 12, Courier New 11 | 7 | 61 | 56 | 5 |
/// | Arial 14, Calibri 16 | 8 | 69 | 64 | 5 |
/// | Arial 16, Malgun Gothic 16 | 9 | 79 | 72 | 7 |
/// | Arial 18 | 10 | 87 | 80 | 7 |
/// | Arial 20 | 11 | 95 | 88 | 7 |
/// | Arial 22 | 12 | 103 | 96 | 7 |
/// | Arial 24 | 13 | 113 | 104 | 9 |
/// | Courier New 24 | 14 | 121 | 112 | 9 |
///
/// The unit drives it, not the point size: Calibri 16 and Arial 14 share the
/// 8pt unit and both print 69pt, while Arial 16 and Malgun Gothic 16 share
/// the 9pt unit and both print 79pt. The same exports step the first
/// column's own text origin 52 → 53 → 54 → 55pt across the three bracket
/// boundaries, which is [`cell_left_inset_pt`] itself (2 → 3 → 4 → 5) on a
/// 50pt grid origin.
pub(super) fn default_column_width_pt(
    declared_width_chars: Option<f64>,
    base_col_width_chars: u32,
    column_unit_pt: f64,
) -> f64 {
    match declared_width_chars {
        Some(width_chars) => round_half_up_pt(width_chars * column_unit_pt),
        None => {
            f64::from(base_col_width_chars) * column_unit_pt
                + left_inset_for_unit_pt(column_unit_pt)
                + right_inset_for_unit_pt(column_unit_pt)
        }
    }
}

/// The sheet's `defaultColWidth`, only when the file actually declares one.
/// umya reports 0.0 for an absent attribute, a width Excel never writes.
pub(super) fn declared_default_column_width(sheet: &umya_spreadsheet::Worksheet) -> Option<f64> {
    let width_chars: f64 = *sheet
        .get_sheet_format_properties()
        .get_default_column_width();
    (width_chars > 0.0).then_some(width_chars)
}

/// The sheet's `sheetFormatPr@baseColWidth`, only when the file declares
/// one. umya reports 0 for an absent attribute, a base width Excel never
/// writes.
pub(super) fn declared_base_column_width(sheet: &umya_spreadsheet::Worksheet) -> Option<u32> {
    let base_width_chars: u32 = *sheet.get_sheet_format_properties().get_base_column_width();
    (base_width_chars > 0).then_some(base_width_chars)
}

/// Fallback when `xl/styles.xml` is unreadable: infer the column unit from
/// the dominant cell font. umya resolves each cell's effective style while
/// reading, so the dominant family is a stable approximation. The Normal
/// size is unknown too, so Excel's default of 11pt is assumed.
pub(super) fn sheet_column_unit_pt(sheet: &umya_spreadsheet::Worksheet) -> f64 {
    let mut family_counts: HashMap<String, usize> = HashMap::new();
    for cell in sheet.get_cell_collection() {
        let Some(font) = cell.get_style().get_font() else {
            continue;
        };
        let family = font.get_name().trim();
        if !family.is_empty() {
            *family_counts
                .entry(family.to_ascii_lowercase())
                .or_default() += 1;
        }
    }

    let dominant_family: Option<String> = family_counts
        .into_iter()
        .max_by(|(family_a, count_a), (family_b, count_b)| {
            count_a.cmp(count_b).then_with(|| family_b.cmp(family_a))
        })
        .map(|(family, _)| family);

    match dominant_family {
        // Bold is not modelled for this fallback: it approximates the
        // workbook Normal font, which column pricing never treats as bold
        // (see `resolve_column_unit_pt`).
        Some(family) => column_unit_pt(&family, 11.0, false),
        // No fonts at all: keep the legacy 7px × 0.75 = 5.25pt UNIT (issue
        // #716). Only the unit survives from the old model — the widths built
        // on it still change under #621: default columns move from 44.2575pt
        // (8.43 × 5.25) to 8 × 5.25 + 5 = 47pt, and declared widths now
        // quantize to integer points. Those surrounding changes are
        // extrapolated from the probed model, not measured: the #621 probes
        // never covered a workbook without a readable stylesheet.
        None => 5.25,
    }
}

/// Parse an Excel column letter string (e.g., "A", "B", "AA") into a 1-indexed column number.
pub(super) fn parse_column_letters(s: &str) -> Option<u32> {
    if s.is_empty() {
        return None;
    }
    let mut col: u32 = 0;
    for c in s.chars() {
        if !c.is_ascii_uppercase() {
            return None;
        }
        col = col * 26 + (c as u32 - b'A' as u32 + 1);
    }
    Some(col)
}

/// Parse a cell reference like "$A$1", "A1", "$B$10" into (col, row), both 1-indexed.
pub(crate) fn parse_cell_ref(s: &str) -> Option<(u32, u32)> {
    // Strip dollar signs
    let s = s.replace('$', "");
    // Split into letter part and number part
    let split_pos = s.find(|c: char| c.is_ascii_digit())?;
    let col_str = &s[..split_pos];
    let row_str = &s[split_pos..];
    let col = parse_column_letters(col_str)?;
    let row: u32 = row_str.parse().ok()?;
    Some((col, row))
}

/// Parse a print area address string (e.g., "Sheet1!$A$1:$C$10") into a CellRange.
pub(super) fn parse_print_area_range(address: &str) -> Option<CellRange> {
    // Strip optional sheet prefix (everything up to and including '!')
    let range_part = if let Some(pos) = address.rfind('!') {
        &address[pos + 1..]
    } else {
        address
    };

    let (start_str, end_str) = range_part.split_once(':')?;
    let (start_col, start_row) = parse_cell_ref(start_str)?;
    let (end_col, end_row) = parse_cell_ref(end_str)?;
    Some(CellRange {
        start_col,
        start_row,
        end_col,
        end_row,
    })
}

/// Look up the print area for a given sheet from its defined names.
pub(super) fn find_print_area(sheet: &umya_spreadsheet::Worksheet) -> Option<CellRange> {
    for dn in sheet.get_defined_names() {
        if dn.get_name() == "_xlnm.Print_Area" {
            let addr = dn.get_address();
            if let Some(range) = parse_print_area_range(&addr) {
                return Some(range);
            }
        }
    }
    None
}

/// Print-title ranges from `_xlnm.Print_Titles`: rows and/or columns that
/// Excel repeats on every printed page (1-indexed, inclusive).
#[derive(Debug, Clone, Copy, Default)]
pub(super) struct PrintTitles {
    pub(super) rows: Option<(u32, u32)>,
    pub(super) cols: Option<(u32, u32)>,
}

/// Look up the sheet's print titles. The defined name holds one or two
/// comma-separated parts like `Sheet4!$A:$B,Sheet4!$2:$3`. Sheet-scoped
/// names (localSheetId) land on the worksheet; names the reader could not
/// scope stay at the workbook level, so both are consulted.
pub(super) fn find_print_titles(
    book: &umya_spreadsheet::Spreadsheet,
    sheet: &umya_spreadsheet::Worksheet,
) -> PrintTitles {
    let mut titles = PrintTitles::default();
    for dn in sheet.get_defined_names() {
        if dn.get_name() == "_xlnm.Print_Titles" {
            parse_print_title_address(&dn.get_address(), &mut titles);
        }
    }
    if titles.rows.is_none() && titles.cols.is_none() {
        let plain_prefix: String = format!("{}!", sheet.get_name());
        let quoted_prefix: String = format!("'{}'!", sheet.get_name());
        for dn in book.get_defined_names() {
            let address: String = dn.get_address();
            if dn.get_name() == "_xlnm.Print_Titles"
                && (address.contains(&plain_prefix) || address.contains(&quoted_prefix))
            {
                parse_print_title_address(&address, &mut titles);
            }
        }
    }
    titles
}

fn parse_print_title_address(address: &str, titles: &mut PrintTitles) {
    for part in address.split(',') {
        let range_part: String = part
            .rsplit('!')
            .next()
            .unwrap_or(part)
            .replace('$', "")
            .trim()
            .to_string();
        let Some((start_str, end_str)) = range_part.split_once(':') else {
            continue;
        };
        if let (Ok(row_start), Ok(row_end)) = (start_str.parse::<u32>(), end_str.parse::<u32>()) {
            titles.rows = Some((row_start.min(row_end), row_start.max(row_end)));
        } else if let (Some(col_start), Some(col_end)) = (
            parse_column_letters(start_str),
            parse_column_letters(end_str),
        ) {
            titles.cols = Some((col_start.min(col_end), col_start.max(col_end)));
        }
    }
}

/// Collect sorted manual row page break positions from a sheet.
pub(super) fn collect_row_breaks(sheet: &umya_spreadsheet::Worksheet) -> Vec<u32> {
    let mut breaks: Vec<u32> = sheet
        .get_row_breaks()
        .get_break_list()
        .iter()
        .filter(|b| *b.get_manual_page_break())
        .map(|b| *b.get_id())
        .collect();
    breaks.sort_unstable();
    breaks.dedup();
    breaks
}

/// Build a lookup of merge info from the sheet's merged cell ranges.
///
/// Returns two structures:
/// - `top_left_map`: top-left coordinate → MergeInfo for each merge
/// - `skip_set`: set of coordinates that are inside a merge but NOT the top-left
pub(super) fn build_merge_maps(
    sheet: &umya_spreadsheet::Worksheet,
) -> (HashMap<CellPos, MergeInfo>, HashSet<CellPos>) {
    let mut top_left_map: HashMap<CellPos, MergeInfo> = HashMap::new();
    let mut skip_set: HashSet<CellPos> = HashSet::new();

    for range in sheet.get_merge_cells() {
        let start_col = range
            .get_coordinate_start_col()
            .map(|c| *c.get_num())
            .unwrap_or(1);
        let start_row = range
            .get_coordinate_start_row()
            .map(|r| *r.get_num())
            .unwrap_or(1);
        let end_col = range
            .get_coordinate_end_col()
            .map(|c| *c.get_num())
            .unwrap_or(start_col);
        let end_row = range
            .get_coordinate_end_row()
            .map(|r| *r.get_num())
            .unwrap_or(start_row);

        let col_span = end_col.saturating_sub(start_col) + 1;
        let row_span = end_row.saturating_sub(start_row) + 1;

        top_left_map.insert((start_col, start_row), MergeInfo { col_span, row_span });

        // Mark all other cells in the range as skip
        for r in start_row..=end_row {
            for c in start_col..=end_col {
                if r != start_row || c != start_col {
                    skip_set.insert((c, r));
                }
            }
        }
    }

    (top_left_map, skip_set)
}

/// Shared context for processing a single XLSX sheet.
pub(super) struct SheetContext {
    pub(super) col_start: u32,
    pub(super) col_end: u32,
    pub(super) num_cols: usize,
    pub(super) column_widths: Vec<f64>,
    /// Printed width of a column with no `<col>` entry, honouring a declared
    /// `defaultColWidth` (issue #621).
    pub(super) default_column_width_pt: f64,
    /// Points that one character of a `<col>` entry's width prints as.
    pub(super) column_unit_pt: f64,
    pub(super) merge_tops: HashMap<(u32, u32), MergeInfo>,
    pub(super) merge_skips: HashSet<(u32, u32)>,
    pub(super) cond_fmt_overrides: HashMap<(u32, u32), crate::parser::cond_fmt::CondFmtOverride>,
    /// Render-ready x14 line sparklines keyed by their destination cell.
    pub(super) sparklines: HashMap<(u32, u32), crate::ir::SparklineInfo>,
    /// The workbook Normal font, which every cell without its own font
    /// inherits (issue #462). `None` when `styles.xml` is unreadable.
    pub(super) normal_font: Option<NormalFont>,
    /// The paint the sheet's tables take from their built-in style: banded-row
    /// shading (issue #532), header and foot rules, and a bold header row
    /// (issue #1080).
    pub(super) table_styles: Vec<crate::parser::xlsx::tables::TableStyleRange>,
    /// The workbook's colour scheme, which `<color theme="N"/>` indexes into
    /// (issue #853). Cloned rather than borrowed so the context stays free of
    /// the workbook's lifetime; it is twelve colours and a font scheme.
    pub(super) theme: Option<umya_spreadsheet::structs::drawing::Theme>,
    /// An explicit legacy indexed palette from `styles.xml`; `None` means the
    /// workbook uses Excel's implicit default table (issue #1923).
    pub(super) indexed_colors: Option<Vec<Option<Color>>>,
    /// The alignment indent level of every cell that declares one, read from
    /// the raw package because umya drops the attribute (issue #1109).
    pub(super) cell_indents: super::indent::CellIndentLevels,
    /// Fixed printed points reserved by automatic-row `thickTop` and
    /// `thickBot` flags, read from the raw package because the crates.io v2
    /// umya release drops `thickTop` (issue #1228).
    pub(super) row_boundary_points: super::row_boundaries::RowBoundaryPoints,
    /// Points one indent level insets a cell's text by, from the workbook
    /// Normal font.
    pub(super) indent_unit_pt: f64,
    /// The rows and columns the sheet hides and the caller leaves out.
    pub(super) hidden: HiddenTracks,
}

/// The 1-based rows and columns a sheet hides (`<row hidden="1">`,
/// AutoFilter-hidden rows among them, and `<col hidden="1">`) that the caller
/// leaves out, as Excel and LibreOffice print. Each keeps its track at zero
/// height or width with nothing in it, so merges, drawing anchors and page
/// breaks keep their row and column numbers (issue #2527).
#[derive(Debug, Clone)]
pub(super) struct HiddenTracks {
    pub(super) rows: HashSet<u32>,
    pub(super) columns: HashSet<u32>,
    /// The rightmost worksheet column that prints; 0 when none does. A sheet
    /// hiding everything right of its data ends at the data's last column.
    last_shown_column: u32,
}

impl Default for HiddenTracks {
    fn default() -> Self {
        Self::new(HashSet::new(), HashSet::new())
    }
}

impl HiddenTracks {
    /// The tracks `sheet` hides, less those the caller includes.
    pub(super) fn of(
        sheet: &umya_spreadsheet::Worksheet,
        include_hidden_rows: bool,
        include_hidden_columns: bool,
    ) -> Self {
        let rows: HashSet<u32> = if include_hidden_rows {
            HashSet::new()
        } else {
            sheet
                .get_row_dimensions()
                .into_iter()
                .filter(|row| *row.get_hidden())
                .map(|row| *row.get_row_num())
                .collect()
        };
        let columns: HashSet<u32> = if include_hidden_columns {
            HashSet::new()
        } else {
            sheet
                .get_column_dimensions()
                .iter()
                .filter(|column| *column.get_hidden())
                .map(|column| *column.get_col_num())
                .collect()
        };
        Self::new(rows, columns)
    }

    fn new(rows: HashSet<u32>, columns: HashSet<u32>) -> Self {
        let last_shown_column: u32 = (1..=MAX_XLSX_COLUMNS)
            .rev()
            .find(|col| !columns.contains(col))
            .unwrap_or(0);
        Self {
            rows,
            columns,
            last_shown_column,
        }
    }

    fn is_empty(&self) -> bool {
        self.rows.is_empty() && self.columns.is_empty()
    }

    /// The first printed column right of `col`, or `None` when the sheet hides
    /// every one of them (the usual "hide the rest of the sheet").
    fn next_shown_column(&self, col: u32) -> Option<u32> {
        (col + 1..=self.last_shown_column).find(|col| !self.columns.contains(col))
    }
}

impl SheetContext {
    /// The printed width of worksheet column `col`: its track inside the
    /// cell window, and outside it zero for a hidden column, else the width
    /// its `<col>` entry declares, or the default (issue #3019).
    pub(super) fn column_width_pt(&self, sheet: &umya_spreadsheet::Worksheet, col: u32) -> f64 {
        if col >= self.col_start && col <= self.col_end {
            self.column_widths
                .get((col - self.col_start) as usize)
                .copied()
                .unwrap_or(0.0)
        } else if self.hidden.columns.contains(&col) {
            0.0
        } else {
            sheet
                .get_column_dimension_by_number(&col)
                .map_or(self.default_column_width_pt, |column| {
                    column_width_to_pt(*column.get_width(), self.column_unit_pt)
                })
        }
    }

    /// Whether the cell at `(col, row)` prints nothing: every row or every
    /// column it covers is left out. A merge reaching a printed row and a
    /// printed column keeps its text, as Excel shows it there.
    pub(super) fn leaves_out_cell(&self, col: u32, row: u32) -> bool {
        if self.hidden.is_empty() {
            return false;
        }
        let (col_span, row_span) = self
            .merge_tops
            .get(&(col, row))
            .map_or((1, 1), |info| (info.col_span, info.row_span));
        (row..row + row_span).all(|row| self.hidden.rows.contains(&row))
            || (col..col + col_span).all(|col| self.hidden.columns.contains(&col))
    }

    /// The printed height of `row`'s grid track: zero for a row left out.
    pub(super) fn printed_row_track_pt(
        &self,
        sheet: &umya_spreadsheet::Worksheet,
        row: u32,
        round_up_near_whole_point: bool,
    ) -> f64 {
        if self.hidden.rows.contains(&row) {
            return 0.0;
        }
        printed_grid_row_height_pt(
            sheet,
            row,
            self.normal_font.as_ref(),
            Some(&self.row_boundary_points),
            round_up_near_whole_point,
        )
    }

    /// Points the cell at `(col, row)` insets its text by for its alignment
    /// indent level: nothing for the cells that declare none.
    pub(super) fn cell_indent_pt(&self, col: u32, row: u32) -> f64 {
        f64::from(self.cell_indents.get(&(col, row)).copied().unwrap_or(0)) * self.indent_unit_pt
    }
}

/// The insets a cell is laid out with before any indent, for the way its text
/// aligns horizontally.
///
/// `box_insets` is Excel's text box for this cell's own font, and a left- or
/// right-aligned run sits against one of its two edges, so it takes the box as
/// it stands. A centred run does not centre in that box: Excel centres it on
/// the column itself. Over the ten business mocks the 570 centred runs match a
/// symmetric split of the same total to a mean of +0.012pt and the asymmetric
/// box to +0.512pt — exactly the half point the asymmetry would move them by
/// (issue #1157).
///
/// Splitting the total rather than dropping the inset keeps the width the cell
/// has for wrapping unchanged, so only the centre moves.
fn aligned_cell_padding(box_insets: Insets, alignment: Option<crate::ir::Alignment>) -> Insets {
    match alignment {
        Some(crate::ir::Alignment::Center) => {
            let half: f64 = (box_insets.left + box_insets.right) / 2.0;
            Insets {
                left: half,
                right: half,
                ..box_insets
            }
        }
        _ => box_insets,
    }
}

/// The extra inset an indented cell's text takes, on the side its alignment
/// anchors to.
///
/// Excel takes the indent off the left for a left- or general-aligned text
/// cell and off the right for a right-aligned one — a general-aligned number
/// right-aligns, so its indent comes off the right too (probe-measured for
/// issue #1109).
///
/// A centred cell is left alone: its native behaviour splits on whether the
/// text wraps — an unwrapped centred line moves a whole unit left per level
/// while a wrapped one stays centred — and Excel's own UI switches alignment
/// to left rather than let the two combine. Nothing in the reported workbook
/// carries a centred indent to measure the split on.
fn indented_cell_padding(
    base: Insets,
    indent_pt: f64,
    alignment: Option<crate::ir::Alignment>,
) -> Insets {
    if indent_pt <= 0.0 {
        return base;
    }
    match alignment {
        Some(crate::ir::Alignment::Center) => base,
        Some(crate::ir::Alignment::Right) => Insets {
            right: base.right + indent_pt,
            ..base
        },
        _ => Insets {
            left: base.left + indent_pt,
            ..base
        },
    }
}

/// First strong bidi direction of a character: Some(true) for right-to-left
/// scripts (Hebrew, Arabic and its supplements), Some(false) for Latin-like
/// letters, None for neutral characters (digits, punctuation, spaces).
fn strong_direction(c: char) -> Option<bool> {
    match c as u32 {
        // Hebrew, Arabic, Syriac, Thaana, and Arabic presentation forms.
        0x0590..=0x08FF | 0xFB1D..=0xFDFF | 0xFE70..=0xFEFF => Some(true),
        _ if c.is_alphabetic() => Some(false),
        _ => None,
    }
}

/// Map ASCII digits (and separators) to Arabic-Indic digits, as Excel does
/// for number formats carrying a native-digit locale prefix like
/// `[$-3000401]`.
fn to_arabic_indic_digits(value: &str) -> String {
    value
        .chars()
        .map(|c| match c {
            '0'..='9' => char::from_u32(0x0660 + (c as u32 - '0' as u32)).unwrap_or(c),
            '.' => '\u{066B}',
            ',' => '\u{066C}',
            _ => c,
        })
        .collect()
}

/// Excel number formats may carry a locale prefix `[$-XXXXXXXX]` whose high
/// byte selects digit shaping (>= 2 substitutes national digits). Arabic
/// primary language (low byte 0x01) then prints Arabic-Indic digits.
fn uses_native_arabic_digits(format_code: &str) -> bool {
    let Some(rest) = format_code.strip_prefix("[$-") else {
        return false;
    };
    let Some(end) = rest.find(']') else {
        return false;
    };
    let Ok(locale) = u64::from_str_radix(&rest[..end], 16) else {
        return false;
    };
    let digit_substitution: u64 = locale >> 24;
    let language_id: u64 = locale & 0xFF;
    digit_substitution >= 2 && language_id == 0x01
}

/// Advance of each printable ASCII character, in multiples of its face's own
/// maximum digit advance.
///
/// A proportional face prices its glyphs nearly proportionally to that digit
/// advance — the same number every column width already scales by, see
/// [`reference_digit_advance_em`] — so one table plus that per-family number
/// reproduces a line's real `hmtx` advance sum closely. The entries are the
/// mean over the `hmtx` tables of Arial, Calibri, Verdana and Tahoma; measured
/// against those four faces' own sums over realistic cell strings the mean
/// error is 0.9–1.6%, and 3.3% on Times New Roman.
///
/// It replaced a flat half-em per ASCII character, which cost a realistic
/// sentence a third more than its glyphs really advance (issue #1054) and
/// priced `iiiiiiiiii` like `WWWWWWWWWW`. Fixed-pitch families are the
/// remaining miss: Courier New advances every glyph by its digit advance, so
/// proportional ratios misprice its lines by 13.7% on average and up to 23%
/// — where the flat rule was a uniform 8.4% under-count.
///
/// The table is static rather than read from the resolved face for the reason
/// [`reference_digit_advance_em`] gives: a machine substituting a metrically
/// different face must not move the printed range, and wasm resolves no face
/// at all.
const ASCII_ADVANCE_RATIO: [f64; 95] = [
    0.5178, // U+0020 space
    0.5924, // U+0021 '!'
    0.7216, // U+0022 '"'
    1.1507, // U+0023 '#'
    1.0000, // U+0024 '$'
    1.6227, // U+0025 '%'
    1.2306, // U+0026 '&'
    0.3969, // U+0027 '\''
    0.6531, // U+0028 '('
    0.6531, // U+0029 ')'
    0.9206, // U+002A '*'
    1.1632, // U+002B '+'
    0.5297, // U+002C ','
    0.6456, // U+002D '-'
    0.5311, // U+002E '.'
    0.6691, // U+002F '/'
    1.0000, // U+0030 '0'
    1.0000, // U+0031 '1'
    1.0000, // U+0032 '2'
    1.0000, // U+0033 '3'
    1.0000, // U+0034 '4'
    1.0000, // U+0035 '5'
    1.0000, // U+0036 '6'
    1.0000, // U+0037 '7'
    1.0000, // U+0038 '8'
    1.0000, // U+0039 '9'
    0.5973, // U+003A ':'
    0.5973, // U+003B ';'
    1.1632, // U+003C '<'
    1.1632, // U+003D '='
    1.1632, // U+003E '>'
    0.9099, // U+003F '?'
    1.7069, // U+0040 '@'
    1.1286, // U+0041 'A'
    1.1076, // U+0042 'B'
    1.1373, // U+0043 'C'
    1.2417, // U+0044 'D'
    1.0463, // U+0045 'E'
    0.9660, // U+0046 'F'
    1.2714, // U+0047 'G'
    1.2367, // U+0048 'H'
    0.5855, // U+0049 'I'
    0.7515, // U+004A 'J'
    1.0978, // U+004B 'K'
    0.9041, // U+004C 'L'
    1.4805, // U+004D 'M'
    1.2429, // U+004E 'N'
    1.3098, // U+004F 'O'
    1.0442, // U+0050 'P'
    1.3151, // U+0051 'Q'
    1.1501, // U+0052 'R'
    1.0504, // U+0053 'S'
    1.0247, // U+0054 'T'
    1.2292, // U+0055 'U'
    1.1218, // U+0056 'V'
    1.6649, // U+0057 'W'
    1.0911, // U+0058 'X'
    1.0460, // U+0059 'Y'
    1.0310, // U+005A 'Z'
    0.6300, // U+005B '['
    0.6691, // U+005C '\\'
    0.6300, // U+005D ']'
    1.1116, // U+005E '^'
    0.9957, // U+005F '_'
    0.7932, // U+0060 '`'
    0.9628, // U+0061 'a'
    1.0073, // U+0062 'b'
    0.8495, // U+0063 'c'
    1.0073, // U+0064 'd'
    0.9707, // U+0065 'e'
    0.5595, // U+0066 'f'
    0.9803, // U+0067 'g'
    1.0134, // U+0068 'h'
    0.4256, // U+0069 'i'
    0.4823, // U+006A 'j'
    0.9098, // U+006B 'k'
    0.4256, // U+006C 'l'
    1.5356, // U+006D 'm'
    1.0134, // U+006E 'n'
    0.9974, // U+006F 'o'
    1.0073, // U+0070 'p'
    1.0073, // U+0071 'q'
    0.6545, // U+0072 'r'
    0.8269, // U+0073 's'
    0.5982, // U+0074 't'
    1.0134, // U+0075 'u'
    0.9083, // U+0076 'v'
    1.3389, // U+0077 'w'
    0.8979, // U+0078 'x'
    0.9088, // U+0079 'y'
    0.8297, // U+007A 'z'
    0.7749, // U+007B '{'
    0.6975, // U+007C '|'
    0.7749, // U+007D '}'
    1.1632, // U+007E '~'
];

/// How far an unwrapped sheet line reaches from its cell's own left gridline,
/// `start_pt` being the inset and indent its text begins after.
///
/// Excel paces a sheet glyph on a whole point, so the line ends at the sum of
/// its glyph advances each rounded to one — the quantity that decides whether
/// it crosses a page-column boundary. `Customer Group Developer` in
/// `tests/fixtures/xlsx/customers_overflow_strip.xlsx` is the case that needs
/// the exact figure: its whole-point advances sum to 147.0pt against the
/// 147.0pt its page-column leaves, and the native Excel for Mac export stops
/// it there while continuing every longer line of the same column (issue
/// #1659).
///
/// A run whose face this host cannot resolve leaves nothing to round, so the
/// line falls back to the face-independent estimate for the whole line rather
/// than mixing the two: the estimate runs under the real advances, and the
/// reader grants it slack for that (issue #1714).
pub(super) fn sheet_line_extent(
    runs: &[Run],
    normal_font: Option<&NormalFont>,
    start_pt: f64,
) -> SheetLineExtent {
    measured_text_width_pt(runs, normal_font).map_or_else(
        || SheetLineExtent::Estimated(start_pt + estimate_text_width_pt(runs)),
        |width_pt| SheetLineExtent::Measured(start_pt + width_pt),
    )
}

/// The runs' width on Excel's whole-point advance grid, or `None` when any
/// run's face does not resolve here.
///
/// The advances come from the same lookup codegen reserves the run's rounding
/// against, so the decision this feeds and the line the renderer paints agree
/// on where the text ends.
fn measured_text_width_pt(runs: &[Run], normal_font: Option<&NormalFont>) -> Option<f64> {
    runs.iter()
        .map(|run| measured_run_width_pt(run, normal_font))
        .sum()
}

/// One run's width on the whole-point advance grid, at the family and size it
/// prints with.
fn measured_run_width_pt(run: &Run, normal_font: Option<&NormalFont>) -> Option<f64> {
    let style: &TextStyle = &run.style;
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
    let advances: Vec<f64> = crate::render::font_subst::run_glyph_advances_em(
        family,
        style.east_asian_font_family.as_deref(),
        bold,
        &run.text,
    )?;
    Some(
        advances
            .into_iter()
            .map(|advance_em| round_half_up_pt(advance_em * size_pt))
            .sum(),
    )
}

/// The width the widest unwrapped line of `cell` needs, in points: its runs
/// (rich text keeps each run's own font and size) plus the cell's padding
/// and indent, the same pieces [`compute_spill_width`] prices. `None` when
/// the cell shows no text.
pub(super) fn cell_line_width_pt(
    cell: &umya_spreadsheet::Cell,
    ctx: &SheetContext,
    col: u32,
    row: u32,
) -> Option<f64> {
    let theme = ctx.theme.as_ref();
    let normal_font = ctx.normal_font.as_ref();
    let style: TextStyle = extract_cell_text_style(cell, normal_font, theme);
    let runs: Vec<Run> = match cell.get_cell_value().get_raw_value().get_rich_text() {
        Some(rich_text) => rich_text
            .get_rich_text_elements()
            .iter()
            .filter(|element| !element.get_text().is_empty())
            .map(|element| Run {
                text: element.get_text().to_string(),
                style: element
                    .get_run_properties()
                    .map(|font| apply_rich_run_font(&style, font, theme, normal_font))
                    .unwrap_or_else(|| style.clone()),
                href: None,
                footnote: None,
                inline_box: None,
            })
            .collect(),
        None => vec![Run {
            text: cell.get_cell_value().get_value().to_string(),
            style: style.clone(),
            href: None,
            footnote: None,
            inline_box: None,
        }],
    };
    let whole: f64 = widest_logical_line_pt(&runs);
    if whole <= 0.0 {
        return None;
    }
    let padding: Insets = styled_cell_padding(&style, normal_font);
    Some(whole + padding.left + padding.right + ctx.cell_indent_pt(col, row))
}

/// The width of the widest line of `runs`, in points. A line runs from one
/// newline to the next across run boundaries, so a line that ends one run
/// and starts the next is priced whole, each piece in its own run's font.
/// Trailing whitespace before a newline paints nothing and is not counted.
fn widest_logical_line_pt(runs: &[Run]) -> f64 {
    let mut widest: f64 = 0.0;
    let mut line: f64 = 0.0;
    for run in runs {
        let family: Option<&str> = run.style.font_family.as_deref();
        let size_pt: f64 = run.style.font_size.unwrap_or(11.0);
        let mut pieces = run.text.split('\n').peekable();
        while let Some(piece) = pieces.next() {
            let ends_line: bool = pieces.peek().is_some();
            let piece: &str = if ends_line { piece.trim_end() } else { piece };
            line += estimate_line_width_pt(piece, family, size_pt);
            if ends_line {
                widest = widest.max(line);
                line = 0.0;
            }
        }
    }
    widest.max(line)
}

/// Single-line text width estimate in points, summed over the runs' own
/// families and sizes.
fn estimate_text_width_pt(runs: &[Run]) -> f64 {
    runs.iter()
        .map(|run| {
            estimate_line_width_pt(
                &run.text,
                run.style.font_family.as_deref(),
                run.style.font_size.unwrap_or(11.0),
            )
        })
        .sum()
}

/// The single-run form of [`estimate_text_width_pt`], for callers that have a
/// bare string, family and font size rather than IR runs.
///
/// When the face resolves, each glyph uses its own fractional advance so the
/// clip box contains the text Typst paints. [`sheet_line_extent`] separately
/// applies Excel's per-glyph whole-point grid when deciding whether a line
/// continues onto another page-column. Otherwise printable ASCII costs its
/// [`ASCII_ADVANCE_RATIO`] share of the family's digit advance; CJK and other
/// non-Latin glyphs are priced full-width, and ASCII control characters draw
/// nothing. A cell naming no family uses Excel's default Normal font, the same
/// last resort [`column_unit_pt`] takes.
pub(super) fn estimate_line_width_pt(text: &str, family: Option<&str>, font_size: f64) -> f64 {
    let resolved_family: &str = family.unwrap_or("Calibri");
    if let Some(advances_em) = crate::render::pdf::glyph_advances_em(resolved_family, false, text) {
        return advances_em
            .into_iter()
            .map(|advance_em| advance_em * font_size)
            .sum();
    }

    // A single-line width estimate, not the cell inset: bold's effect on
    // digit advance (issue #1623) is not modelled here.
    let digit_advance_em: f64 = family.map_or(CALIBRI_DIGIT_ADVANCE_EM, |family| {
        digit_advance_em(family, false)
    });
    text.chars()
        .map(|c| match c {
            ' '..='~' => {
                ASCII_ADVANCE_RATIO[c as usize - ' ' as usize] * digit_advance_em * font_size
            }
            _ if c.is_ascii() => 0.0,
            _ => 1.05 * font_size,
        })
        .sum::<f64>()
}

/// Whether a worksheet cell carries Excel's `wrapText="1"` alignment flag.
pub(super) fn cell_wraps_text(umya_cell: Option<&umya_spreadsheet::Cell>) -> bool {
    umya_cell
        .and_then(|cell| cell.get_style().get_alignment())
        .is_some_and(|alignment| *alignment.get_wrap_text())
}

/// The width an unwrapped cell's single line may paint across, or `None` when
/// the text fits its own column and needs no special handling.
///
/// `wrapText="false"` means exactly that in Excel: the text never moves to a
/// second line. What varies is only how far it may paint before being clipped —
/// a general/left cell paints on across consecutive empty neighbours to its
/// right, and a cell with nowhere to go is clipped at its own edge. Probed
/// against Excel 16.0: a centred cell whose text runs well past its column,
/// with occupied cells on both sides, prints one clipped line; it does not
/// wrap.
///
/// Restricting this to left alignment made every overflowing centred or
/// right-aligned cell fall through to wrapping, which grew the row and, once
/// rows take the height Excel recorded, overflowed it (issue #615).
#[allow(clippy::too_many_arguments)]
fn compute_spill_width(
    sheet: &umya_spreadsheet::Worksheet,
    ctx: &SheetContext,
    col_idx: u32,
    row_idx: u32,
    runs: &[Run],
    cell_alignment: Option<crate::ir::Alignment>,
    col_span: u32,
    umya_cell: Option<&umya_spreadsheet::Cell>,
    cell_padding: Insets,
) -> Option<f64> {
    if runs.is_empty() {
        return None;
    }
    // Explicit wrapText wraps inside the cell instead.
    if cell_wraps_text(umya_cell) {
        return None;
    }
    // Embedded line breaks always wrap.
    if runs.iter().any(|run| run.text.contains('\n')) {
        return None;
    }

    // A merged cell never paints past the merge edge: Excel keeps unwrapped
    // text on one line and clips it at the merged width. Apply this even when
    // the text fits — column pagination may clamp the merge to fewer columns
    // on a page, and the line is still not wrapped there.
    //
    // Two caveats this width alone does not carry. The line is clipped at the
    // page-column edge and its remainder is redrawn on the next page-column;
    // we blank that continuation instead (#631). And the renderer lays this
    // width out as a wrapping box rather than a one-line clip, so the fragment
    // left visible is the tail of the text, not its head (#811).
    if col_span > 1 {
        let merged_width: f64 = (col_idx..col_idx + col_span)
            .map(|c| {
                ctx.column_widths
                    .get((c - ctx.col_start) as usize)
                    .copied()
                    .unwrap_or(0.0)
            })
            .sum();
        return Some(merged_width);
    }

    let own_width: f64 = *ctx.column_widths.get((col_idx - ctx.col_start) as usize)?;
    // Leave room for the horizontal cell inset. Passed in rather than written
    // out, so the threshold cannot drift from the padding the cell is actually
    // laid out with (it did when the sides moved to 3pt for issue #657), and
    // so a large-font cell prices the wider inset its own font takes
    // (issue #1165). An alignment indent comes out of the same width, so a
    // line that fits flush may still reach its column edge indented
    // (issue #1109).
    let horizontal_inset: f64 =
        cell_padding.left + cell_padding.right + ctx.cell_indent_pt(col_idx, row_idx);
    if estimate_text_width_pt(runs) <= own_width - horizontal_inset {
        return None;
    }

    // Only a general/left cell paints on into what lies to its right. A centred
    // or right-aligned one is clipped at its own edge — but still on one line.
    let spills_right: bool = matches!(cell_alignment, None | Some(crate::ir::Alignment::Left));
    if !spills_right {
        return Some(own_width);
    }

    let mut total_width: f64 = own_width;
    let mut has_empty_neighbor = false;
    let mut blocked = false;
    for neighbor_col in (col_idx + 1)..=ctx.col_end {
        // A column left out prints nothing, so its cells do not block the
        // spill either, values included: Excel paints on past them.
        if ctx.hidden.columns.contains(&neighbor_col) {
            continue;
        }
        // Merged regions block the spill like occupied cells do.
        if ctx.merge_skips.contains(&(neighbor_col, row_idx))
            || ctx.merge_tops.contains_key(&(neighbor_col, row_idx))
        {
            blocked = true;
            break;
        }
        let neighbor_is_empty: bool = sheet
            .get_cell((neighbor_col, row_idx))
            .map(|cell| formatted_cell_value(cell).is_empty())
            .unwrap_or(true);
        if !neighbor_is_empty {
            blocked = true;
            break;
        }
        total_width += *ctx
            .column_widths
            .get((neighbor_col - ctx.col_start) as usize)
            .unwrap_or(&0.0);
        has_empty_neighbor = true;
    }

    // Every used cell to the right is empty: Excel keeps painting across
    // the virtual empty cells beyond the used range toward the page edge.
    // Give the text the width it needs; the page boundary clips the rest.
    // With every column further right hidden there is nothing to paint across,
    // and Excel clips the line at the last printed column.
    if !blocked && ctx.col_end < ctx.hidden.last_shown_column {
        let needed_width: f64 = estimate_text_width_pt(runs) + 4.0;
        if needed_width > total_width {
            total_width = needed_width;
            has_empty_neighbor = true;
        }
    }

    // Nowhere to spill: the line is clipped at the cell's own edge rather than
    // wrapped onto a second line, which is what Excel prints.
    if !has_empty_neighbor {
        return Some(own_width);
    }
    Some(total_width)
}

/// The stored-value fallback when the sheet declares no `defaultRowHeight`.
const EXCEL_DEFAULT_ROW_HEIGHT_PT: f64 = 15.0;

/// The height Excel recomputes for a row that records none, when the model
/// for this Normal font is measured. `None` leaves the caller on the
/// declared `defaultRowHeight`.
///
/// Excel does not honour that declared hint for such rows unless the sheet
/// marks it `customHeight`; it lays them out from the workbook's Normal font
/// instead. Probe-measured against native Excel-for-Mac exports of a
/// 20-row workbook whose rows carry no `ht` (issue #1047): declaring 9, 15,
/// 20 or 30 exports byte-identical 17pt rows, and only adding
/// `customHeight="1"` brings the declared value back (30 → 30pt rows). The
/// same probe read the heights back through AppleScript, which reports 15.0
/// for a declared 30 — the hint never reaches the row.
///
/// Keyed on size within the resolved face, not on `family`: with
/// `<scheme val="minor"/>` Excel resolves the Normal font through the
/// theme's font scheme, which on the reference machine renders even ASCII
/// text in the locale UI face. Both an 11pt "Calibri" and a 10pt "Arial"
/// scheme font exported as Malgun Gothic there, at 17pt and 15pt rows —
/// while removing `scheme` from the same package, changing nothing else,
/// dropped the 11pt rows to 15pt. So scheme fonts over a theme naming a
/// UI-script face share one table. A scheme font over a theme naming none
/// stays on its declared family and takes that face's series, as a
/// scheme-less font does: Trebuchet MS 10 over such a theme prints 13pt, not
/// the UI face's 15pt (issue #1723). A size none of those tables measures
/// keeps the declared hint.
///
/// | scheme font size | recomputed row | printed track |
/// | ---: | ---: | ---: |
/// | 8 | 13 | 13 |
/// | 9 | 14 | 14 |
/// | 10 | 15 | 15 |
/// | 11 | 17 | 17 |
/// | 12 | 18 | 18 |
/// | 13 | 19 | 19 |
/// | 14 | 20 | 20 |
/// | 15 | 22 | 22 |
/// | 16 | 23 | 23 |
/// | 17 | 26 | 26 |
/// | 18 | 27 | 27 |
/// | 20 | 30 | 30 |
/// | 22 | 32 | 32 |
/// | 24 | 35 | 35 |
pub(super) fn recomputed_default_row_height_pt(
    sheet: &umya_spreadsheet::Worksheet,
    normal_font: Option<&NormalFont>,
) -> Option<f64> {
    if *sheet.get_sheet_format_properties().get_custom_height() {
        return None;
    }
    let font: &NormalFont = normal_font?;
    measured_row_height_pt(font, font.size_pt)
}

/// The row this workbook's recompute gives a `size_pt` line, or `None` where
/// its Normal font's face has no measured series or the size sits between
/// the measured points.
///
/// The series belongs to the face, so this answers only for the face the
/// Normal font resolves to. A row sized by a cell font of its own goes
/// through [`cell_font_row_height_pt`], which looks up the face that cell
/// *names* (issue #1550); only a cell font naming no family inherits the
/// Normal font's series here.
fn measured_row_height_pt(font: &NormalFont, size_pt: f64) -> Option<f64> {
    if font.resolves_through_theme_script_faces() {
        return measured_series_row_height_pt(&UI_SCRIPT_FACE_ROW_HEIGHTS, size_pt);
    }
    measured_family_row_height_pt(font.resolved_family(), size_pt)
}

/// The row a face named outright recomputes for a `size_pt` line, or `None`
/// where the family has no measured series or the size sits between its
/// points. A cell font is looked up here by the family it declares; the
/// Normal font goes through [`measured_row_height_pt`], which also knows
/// whether a theme scheme resolves it to the UI face.
fn measured_family_row_height_pt(family: &str, size_pt: f64) -> Option<f64> {
    let measured: &[(f64, f64)] = if family.eq_ignore_ascii_case("Calibri") {
        &CALIBRI_RECOMPUTED_ROW_HEIGHTS
    } else if family.eq_ignore_ascii_case("Aptos") {
        &APTOS_RECOMPUTED_ROW_HEIGHTS
    } else {
        named_face_row_heights(family)?
    };
    measured_series_row_height_pt(measured, size_pt)
}

/// The entry of one measured `(size, row)` series at exactly `size_pt`.
/// Nothing interpolates: the measured points step too irregularly.
fn measured_series_row_height_pt(measured: &[(f64, f64)], size_pt: f64) -> Option<f64> {
    measured
        .iter()
        .find(|(measured_size_pt, _)| (size_pt - measured_size_pt).abs() < 0.01)
        .map(|(_, height_pt)| *height_pt)
}

/// The series measured for a Normal font that resolves to `family` — named
/// outright, or a scheme font over a theme naming no script face (issue
/// #1723) — and that a cell font naming the same face takes (issue #1550),
/// or `None` where no sweep has covered it.
///
/// Matched on the whole name, case-insensitively — never as a prefix. The
/// Calibri and Aptos recompute tables above follow the same rule; prefix
/// matching belongs only to the separately measured printed-grid remap below.
/// `Arial Narrow`, `Arial Black` and `Arial Unicode MS` are separate faces
/// with row heights of their own, and lending them Arial's would be a guess
/// wearing a measurement's clothes.
fn named_face_row_heights(family: &str) -> Option<&'static [(f64, f64)]> {
    NAMED_FACE_ROW_HEIGHTS
        .iter()
        .find(|face| {
            face.families
                .iter()
                .any(|candidate| candidate.eq_ignore_ascii_case(family))
        })
        .map(|face| face.heights)
}

/// The row a dimension-less row takes under a Normal font that resolves
/// through the theme's per-script face list — Malgun Gothic on the reference
/// machine, whose measurement the doc comment above records.
///
/// The original scheme sweep covered six points. Issue #1150 swept the same
/// resolved face, Malgun Gothic, across fourteen sizes: its six overlapping
/// readings agree exactly, which identifies one series, and issue #1226 adds
/// the remaining eight. The native customer-workbook exports captured before
/// that change exercise its 12pt entry over 101 and 1001 dimension-less rows.
const UI_SCRIPT_FACE_ROW_HEIGHTS: [(f64, f64); 14] = [
    (8.0, 13.0),
    (9.0, 14.0),
    (10.0, 15.0),
    (11.0, 17.0),
    (12.0, 18.0),
    (13.0, 19.0),
    (14.0, 20.0),
    (15.0, 22.0),
    (16.0, 23.0),
    (17.0, 26.0),
    (18.0, 27.0),
    (20.0, 30.0),
    (22.0, 32.0),
    (24.0, 35.0),
];

/// The recompute under a Normal font that names Calibri outright, a face the
/// reference machine substitutes.
///
/// Swept one size per export on `issue_1066_blip_effect_picture.xlsx`, which
/// declares `defaultRowHeight="18"`, reading `standard height` and every
/// row's `height` back through AppleScript. Not one size answered 18, so the
/// hint reaches none of them; re-running the sweep with the hint rewritten to
/// 30 returned the same column of numbers.
///
/// Issue #1225 extended the sweep to fourteen sizes and repeated both the
/// Calibri and Aptos columns. The no-patch re-zip control kept the same
/// reading, and both runs reproduced this column exactly.
///
/// | size | 8 | 9 | 10 | 11 | 12 | 13 | 14 | 15 | 16 | 17 | 18 | 20 | 22 | 24 |
/// | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: |
/// | row | 11 | 12 | 14 | 15 | 16 | 17 | 19 | 20 | 21 | 23 | 24 | 26 | 29 | 31 |
///
/// This is the *worksheet* height, not the printed track: unlike the scheme
/// faces above, these compact on the way to the PDF, so 12pt Calibri prints a
/// `round(16 x 0.92) = 15pt` row. Callers map it through
/// `native_excel_pdf_row_height`.
///
/// Every other family the sweep reached has a column of its own, none of them
/// following this one; `NAMED_FACE_ROW_HEIGHTS` carries them (issue #1150).
const CALIBRI_RECOMPUTED_ROW_HEIGHTS: [(f64, f64); 14] = [
    (8.0, 11.0),
    (9.0, 12.0),
    (10.0, 14.0),
    (11.0, 15.0),
    (12.0, 16.0),
    (13.0, 17.0),
    (14.0, 19.0),
    (15.0, 20.0),
    (16.0, 21.0),
    (17.0, 23.0),
    (18.0, 24.0),
    (20.0, 26.0),
    (22.0, 29.0),
    (24.0, 31.0),
];

/// The corresponding Aptos recompute. One shared 11pt reading in issue #1102
/// originally paired it with Calibri, but the full issue #1225 sweep separates
/// the faces at 9, 13, 16, 20 and 24pt. This exact table therefore stays
/// independent of the broader `REMAPPED_NORMAL_FAMILIES` printed-grid rule.
///
/// | size | 8 | 9 | 10 | 11 | 12 | 13 | 14 | 15 | 16 | 17 | 18 | 20 | 22 | 24 |
/// | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: |
/// | row | 11 | 13 | 14 | 15 | 16 | 18 | 19 | 20 | 22 | 23 | 24 | 27 | 29 | 32 |
const APTOS_RECOMPUTED_ROW_HEIGHTS: [(f64, f64); 14] = [
    (8.0, 11.0),
    (9.0, 13.0),
    (10.0, 14.0),
    (11.0, 15.0),
    (12.0, 16.0),
    (13.0, 18.0),
    (14.0, 19.0),
    (15.0, 20.0),
    (16.0, 22.0),
    (17.0, 23.0),
    (18.0, 24.0),
    (20.0, 27.0),
    (22.0, 29.0),
    (24.0, 32.0),
];

/// One face's measured recompute, and the Normal-font family names that
/// select it.
struct NamedFaceRowHeights {
    /// Matched whole and case-insensitively by `named_face_row_heights`.
    families: &'static [&'static str],
    /// `(Normal font size, recomputed worksheet row height)`, both in points.
    heights: &'static [(f64, f64)],
}

/// What Excel recomputes for a dimension-less row under a Normal font that
/// resolves to the face it names, for every family swept in issues #1150 and
/// #1723.
///
/// Same method as the two tables above and the same base package
/// (`issue_1066_blip_effect_picture.xlsx`, which declares
/// `defaultRowHeight="18"`): one `xl/styles.xml` `<font>` per variant with
/// nothing else touched, reading `standard height of worksheet 1` back
/// through AppleScript. `scripts/measure_excel_row_height.py` drives it, and
/// re-running the whole matrix reproduced every column exactly.
///
/// The declaration reaches none of these faces, which is the same control
/// #1047 and #1102 ran and not an inference from theirs: rebuilding the base
/// with `defaultRowHeight="30"` and re-sweeping Arial, Courier New, Segoe UI
/// and `나눔명조` returned all four columns unchanged. Individual readings do
/// land on 18 — four of the six series below read exactly that at 14pt — so a
/// column agreeing with the declaration at one size says nothing either way.
///
/// | family | 8 | 9 | 10 | 11 | 12 | 13 | 14 | 15 | 16 | 17 | 18 | 20 | 22 | 24 |
/// | --- | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: |
/// | Arial, Times New Roman, Verdana | 11 | 12 | 13 | 14 | 16 | 17 | 18 | 19 | 20 | 22 | 23 | 25 | 28 | 30 |
/// | Tahoma | 11 | 12 | 13 | 14 | 15 | 17 | 18 | 19 | 20 | 22 | 23 | 25 | 28 | 30 |
/// | Georgia, Trebuchet MS | 11 | 12 | 13 | 14 | 16 | 17 | 18 | 19 | 21 | 22 | 23 | 25 | 28 | 30 |
/// | Helvetica, 나눔명조 | 11 | 12 | 13 | 15 | 16 | 17 | 18 | 19 | 21 | 22 | 23 | 26 | 28 | 31 |
/// | Courier New | 11 | 13 | 14 | 15 | 17 | 18 | 19 | 21 | 22 | 23 | 24 | 27 | 30 | 32 |
/// | Segoe UI | 11 | 13 | 14 | 16 | 16 | 20 | 21 | 23 | 23 | 25 | 26 | 28 | 31 | 33 |
///
/// Segoe UI really does answer the same row at 11 and 12, and again at 15 and
/// 16; both sweeps read it that way.
///
/// Families share a series here only where their columns came back identical
/// at all fourteen sizes, which is a measurement and not a claim that they
/// resolve to one face. **Do not extrapolate between the sizes listed, and do
/// not derive a missing family from its metrics**: read out of the installed
/// `hhea` tables, Arial and Times New Roman do share a line of 2355 units per
/// 2048 em, but Verdana's 2489 answers their column all the same, Georgia's
/// 2327 sits *under* Arial's and prints a taller row at 16, and Courier New's
/// 2320 is the shortest line of those six faces and gives the tallest column
/// of the six. Whatever Excel measures here, it is not the face's line box.
///
/// `맑은 고딕` and `Malgun Gothic` name the face the theme's per-script list
/// resolves to on this machine, so a font naming it outright takes the
/// scheme's own `UI_SCRIPT_FACE_ROW_HEIGHTS`. Its six original scheme points
/// agree with the named-face sweep exactly, which identifies the series, and
/// issue #1226 folds in that sweep's other eight sizes after capturing native
/// Excel exports of the two customer workbooks that exercise 12pt. Their 18pt
/// row pitch now agrees, the theme-face column unit (#1380) and the pristine
/// sheet's paper (#1382) are settled, and the final-column overflow strip is
/// continued (#1381); what still keeps those workbooks a page-column short of
/// the native export is their undeclared default column width (#1656).
///
/// A spelling is only aliased once it has been swept as its own variant.
/// `NanumMyeongjo` is not `나눔명조` here: it answers a column of its own that
/// falls at 13pt (16 at 12, 15 at 13) and at 18pt, reproducibly, so it is left
/// to the declared hint rather than lent the Korean spelling's series.
///
/// Trebuchet MS was swept later, for issue #1723, with Arial beside it as the
/// control. The series holds for a scheme font over a theme naming no script
/// face too: `issue_1181_fit_to_height.xlsx` (Trebuchet MS 10 Normal, such a
/// theme) reads the same fourteen heights when only the size of its Normal
/// font changes and its `<scheme val="minor"/>` stays.
///
/// A size a family's series skips keeps the declared hint: nothing here
/// interpolates.
const NAMED_FACE_ROW_HEIGHTS: [NamedFaceRowHeights; 7] = [
    NamedFaceRowHeights {
        families: &["Arial", "Times New Roman", "Verdana"],
        heights: &[
            (8.0, 11.0),
            (9.0, 12.0),
            (10.0, 13.0),
            (11.0, 14.0),
            (12.0, 16.0),
            (13.0, 17.0),
            (14.0, 18.0),
            (15.0, 19.0),
            (16.0, 20.0),
            (17.0, 22.0),
            (18.0, 23.0),
            (20.0, 25.0),
            (22.0, 28.0),
            (24.0, 30.0),
        ],
    },
    NamedFaceRowHeights {
        families: &["Tahoma"],
        heights: &[
            (8.0, 11.0),
            (9.0, 12.0),
            (10.0, 13.0),
            (11.0, 14.0),
            (12.0, 15.0),
            (13.0, 17.0),
            (14.0, 18.0),
            (15.0, 19.0),
            (16.0, 20.0),
            (17.0, 22.0),
            (18.0, 23.0),
            (20.0, 25.0),
            (22.0, 28.0),
            (24.0, 30.0),
        ],
    },
    NamedFaceRowHeights {
        families: &["Georgia", "Trebuchet MS"],
        heights: &[
            (8.0, 11.0),
            (9.0, 12.0),
            (10.0, 13.0),
            (11.0, 14.0),
            (12.0, 16.0),
            (13.0, 17.0),
            (14.0, 18.0),
            (15.0, 19.0),
            (16.0, 21.0),
            (17.0, 22.0),
            (18.0, 23.0),
            (20.0, 25.0),
            (22.0, 28.0),
            (24.0, 30.0),
        ],
    },
    NamedFaceRowHeights {
        families: &["Helvetica", "나눔명조"],
        heights: &[
            (8.0, 11.0),
            (9.0, 12.0),
            (10.0, 13.0),
            (11.0, 15.0),
            (12.0, 16.0),
            (13.0, 17.0),
            (14.0, 18.0),
            (15.0, 19.0),
            (16.0, 21.0),
            (17.0, 22.0),
            (18.0, 23.0),
            (20.0, 26.0),
            (22.0, 28.0),
            (24.0, 31.0),
        ],
    },
    NamedFaceRowHeights {
        families: &["Courier New"],
        heights: &[
            (8.0, 11.0),
            (9.0, 13.0),
            (10.0, 14.0),
            (11.0, 15.0),
            (12.0, 17.0),
            (13.0, 18.0),
            (14.0, 19.0),
            (15.0, 21.0),
            (16.0, 22.0),
            (17.0, 23.0),
            (18.0, 24.0),
            (20.0, 27.0),
            (22.0, 30.0),
            (24.0, 32.0),
        ],
    },
    NamedFaceRowHeights {
        families: &["Segoe UI"],
        heights: &[
            (8.0, 11.0),
            (9.0, 13.0),
            (10.0, 14.0),
            (11.0, 16.0),
            (12.0, 16.0),
            (13.0, 20.0),
            (14.0, 21.0),
            (15.0, 23.0),
            (16.0, 23.0),
            (17.0, 25.0),
            (18.0, 26.0),
            (20.0, 28.0),
            (22.0, 31.0),
            (24.0, 33.0),
        ],
    },
    NamedFaceRowHeights {
        families: &["맑은 고딕", "Malgun Gothic"],
        heights: &UI_SCRIPT_FACE_ROW_HEIGHTS,
    },
];

/// Whether this Normal font names one of the families Excel substitutes a
/// face for on the reference machine.
fn names_a_substituted_family(font: &NormalFont) -> bool {
    let family: String = font.family.to_ascii_lowercase();
    REMAPPED_NORMAL_FAMILIES
        .iter()
        .any(|remapped| family.starts_with(remapped))
}

/// The sheet's `defaultRowHeight`, or Excel's stored default when it
/// declares none.
pub(super) fn declared_default_row_height_pt(sheet: &umya_spreadsheet::Worksheet) -> f64 {
    let declared: f64 = *sheet.get_sheet_format_properties().get_default_row_height();
    if declared > 0.0 {
        declared
    } else {
        EXCEL_DEFAULT_ROW_HEIGHT_PT
    }
}

/// Families the standard Office theme resolves to, and the ones the
/// reference machine has no face of its own for. This printed-grid rule is
/// matched as a prefix so the whole Aptos family — `Aptos`, `Aptos Narrow`,
/// `Aptos Display` — and `Calibri Light` come along. The recomputed worksheet
/// row tables above are narrower exact-face measurements.
const REMAPPED_NORMAL_FAMILIES: [&str; 2] = ["calibri", "aptos"];

/// Below this the remap leaves the printed grid alone: the same declared
/// `ht=40` exports a 40pt track under Calibri 9 and Calibri 10, and a 37pt
/// one from 11pt up.
const REMAPPED_NORMAL_MIN_SIZE_PT: f64 = 11.0;

/// The measured whole-point tracks Excel's printed grid gives an Arial 12
/// worksheet row. Inputs not listed here are deliberately not interpolated.
///
/// Issue #1224 first measured both the 16pt dimension-less row and a 36pt
/// fixed row. A follow-up native PDF sweep then used three equal fixed rows
/// per package and read their two baseline pitches. Its no-patch re-zip
/// control was layout-identical. The coarse sweep covered the eleven selected
/// points listed below; a 0.5pt sweep supplied every point from 10 through 24
/// and showed that the output is a staircase, not `round(height * factor)`.
const ARIAL_12_PRINTED_GRID_ROW_HEIGHTS: [(f64, f64); 34] = [
    (10.0, 9.0),
    (10.5, 9.0),
    (11.0, 10.0),
    (11.5, 10.0),
    (12.0, 11.0),
    (12.5, 11.0),
    (13.0, 12.0),
    (13.5, 12.0),
    (14.0, 13.0),
    (14.5, 13.0),
    (15.0, 14.0),
    (15.5, 14.0),
    (16.0, 15.0),
    (16.5, 15.0),
    (17.0, 16.0),
    (17.5, 16.0),
    (18.0, 17.0),
    (18.5, 17.0),
    (19.0, 17.0),
    (19.5, 18.0),
    (20.0, 18.0),
    (20.5, 19.0),
    (21.0, 19.0),
    (21.5, 20.0),
    (22.0, 20.0),
    (22.5, 21.0),
    (23.0, 21.0),
    (23.5, 22.0),
    (24.0, 22.0),
    (25.5, 24.0),
    (30.0, 28.0),
    (36.0, 33.0),
    (40.0, 37.0),
    (49.5, 46.0),
];

/// The corresponding measured points for Courier New 12. Its staircase is
/// different from Arial's: for example, the same 36pt row prints at 31pt
/// here and 33pt in Arial. That is why this is a face table rather than a
/// broader "compacts" boolean or a shared scale.
const COURIER_NEW_12_PRINTED_GRID_ROW_HEIGHTS: [(f64, f64); 11] = [
    (12.0, 10.0),
    (15.0, 13.0),
    (16.0, 14.0),
    (17.0, 15.0),
    (18.0, 16.0),
    (20.0, 17.0),
    (25.5, 22.0),
    (30.0, 26.0),
    (36.0, 31.0),
    (40.0, 35.0),
    (49.5, 43.0),
];

/// A measured printed track for a Normal font that names its face outright.
///
/// The issue #1224 sweep also measured Verdana 12 and Malgun Gothic 12 over
/// the same eleven heights. Both keep the worksheet height whole, so they
/// need no table. Only 12pt was covered for Arial and Courier New; other font
/// sizes likewise stay on the conservative whole-height path. Family names
/// match exactly, so Arial Narrow/Black/Unicode MS borrow nothing from Arial.
fn measured_named_face_printed_grid_row_height(
    height: f64,
    normal_font: &NormalFont,
) -> Option<f64> {
    if normal_font.uses_theme_scheme() || (normal_font.size_pt - 12.0).abs() >= 0.01 {
        return None;
    }
    let measured: &[(f64, f64)] = if normal_font.family.eq_ignore_ascii_case("Arial") {
        &ARIAL_12_PRINTED_GRID_ROW_HEIGHTS
    } else if normal_font.family.eq_ignore_ascii_case("Courier New") {
        &COURIER_NEW_12_PRINTED_GRID_ROW_HEIGHTS
    } else {
        return None;
    };
    measured
        .iter()
        .find(|(worksheet_height, _)| (height - worksheet_height).abs() < 0.01)
        .map(|(_, printed_height)| *printed_height)
}

/// How Excel's printed grid maps this workbook's worksheet row height. This
/// belongs to the resolved Normal face rather than to the row or to the
/// Calibri/Aptos substitution set.
///
/// One factor per export, sweeping only the first `<font>` of `xl/styles.xml`
/// on `03_inventory_en.xlsx` with `ht=40 customHeight="true"` data rows and a
/// byte-identical re-zip as the control:
///
/// | Normal font | printed track |
/// | --- | ---: |
/// | Calibri 9, Calibri 10 | 40 |
/// | Calibri 11, 12, 13 | 37 |
/// | Calibri 14, 16 | 38 |
/// | Aptos 11, Aptos Narrow 11, Aptos Narrow 12 | 37 |
/// | Segoe UI 10, Segoe UI 11 | 40 |
/// | Arial 10, Arial 11 | 40 |
/// | Times New Roman 11, Century Gothic 10 | 40 |
///
/// Nothing else moved it: `defaultRowHeight`, `sheetFormatPr@customHeight`,
/// the frozen pane, the sheet zoom, the paper size and the fit-to-page scale
/// were each swapped on their own and all left the track where it was.
/// Declaring that workbook's same Calibri 11 through `<scheme val="minor"/>`
/// instead of by name also left it at 37 — but that is a property of *its*
/// theme, not of the scheme flag, as the sweep below shows.
///
/// Calibri and Aptos are the faces the standard theme's minor scheme
/// resolves to, and the two this reference machine has no face of its own
/// for — issue #1047 measures the same substitution on the dimension-less
/// path — but that is the reading, not the measurement.
///
/// What a `<scheme>` font resolves to is the *theme's* business, and the two
/// corpora write two different themes. Sweeping the probe workbook of issue
/// #1094 one factor at a time, byte-identical re-zip control each time:
///
/// | fonts\[0\] | theme minor scheme | printed track for `ht=36` |
/// | --- | --- | ---: |
/// | Calibri 11, `<scheme val="minor"/>` | Office theme with Hang face | 36 |
/// | Calibri 11, no `scheme` | Office theme with Hang face | 33 |
/// | Calibri 11, `<scheme val="minor"/>` | no usable Hang or `ea` face | 33 |
/// | Calibri 11, `<scheme val="minor"/>` | `script="Hang"` -> Calibri | 33 |
///
/// So the scheme flag alone decides nothing. An Office theme names a face per
/// script and Excel resolves the UI script's — Malgun Gothic on this machine,
/// the face issue #1047 measures the dimension-less path against — and that
/// face keeps the grid. A theme with neither a usable Hang nor `ea` face
/// leaves the scheme on the font's declared Calibri family, which compacts
/// exactly as a font naming Calibri outright does. `03_inventory_en.xlsx`
/// carries a theme with neither usable face, which is why adding
/// `<scheme val="minor"/>` to *its* Normal font leaves the track at 37 while
/// the same edit on the probe leaves it at 36.
///
/// Two limits are known and unmodelled: the step to 0.95 from 14pt up (no
/// tracked workbook declares one, so those compact at 0.92, a point short at
/// `ht=40`), and a scheme font naming no face at all, which resolves to the UI
/// face whatever the theme lists — that workbook has no `<name>` for
/// `extract_normal_font` to return, so it lands on the `None` arm here and
/// compacts. No tracked workbook writes one.
///
fn measured_printed_grid_row_height(height: f64, normal_font: Option<&NormalFont>) -> Option<f64> {
    let font = match normal_font {
        // Excel's own Normal font is Calibri/Aptos 11; a workbook we cannot
        // read a stylesheet from is laid out against it.
        None => return Some((height * 0.92).round()),
        // Resolved by script to the UI face, which is not one Excel remaps.
        Some(font) if font.resolves_through_theme_script_faces() => return None,
        Some(font) => font,
    };

    if font.size_pt >= REMAPPED_NORMAL_MIN_SIZE_PT && names_a_substituted_family(font) {
        return Some((height * 0.92).round());
    }
    measured_named_face_printed_grid_row_height(height, font)
}

/// How close a truncating-path row height must sit below the next whole
/// point before Excel's printed grid rounds it up rather than down, measured
/// on `issue_1181_fit_to_height.xlsx`: `61.9 -> 62` while `61.8 -> 61`
/// (issue #1632). See [`native_excel_pdf_row_height`] for the full table and
/// for why only some callers apply it.
const TRUNCATING_ROW_HEIGHT_ROUND_UP_EPSILON_PT: f64 = 0.1;

/// Convert an OOXML row height to the whole-point track emitted by native
/// Excel's macOS PDF path. Excel exposes the stored value in points in the
/// worksheet UI, and its PDF grid snaps that to whole PDF points — after
/// compacting it, for the Normal fonts that compact at all.
///
/// Where Calibri/Aptos compacts, the ten XLSX audit workbooks (Calibri 11
/// Normal) map
/// their two repeated fixed heights consistently: 15pt -> 14pt and
/// 25.5pt -> 23pt. "Consistently" is measured, not assumed: reading the
/// golden exports' horizontal rules with `mutool draw -F trace` gives 23.00pt
/// for every `ht=25.5 customHeight="true"` header in all ten, and 14.00pt for
/// every `ht=15 customHeight="true"` row. Issue #658 reports two of them at
/// 24.00pt ("50 px @150 DPI"); that reads the band's *outer* extent — a 23pt
/// track plus the 1pt rule bounding each end is 24pt, or 50px at 150 DPI —
/// where this maps rule centre to rule centre. Sweeping that same workbook
/// over eight declared heights pins the factor at 0.92 rather than the 0.925
/// a single sample allows: 20 -> 18 and 49.5 -> 46 both need it.
///
/// Where it does not, the height simply truncates: the reported fit-to-page
/// workbook of issue #1068 (Segoe UI 10 Normal) exports 12/15/18/25/30/40/49
/// for declared 12/15/18/25.5/30/40/49.5, and its nine row boundaries down
/// the page all land within 0.12pt of that model.
///
/// It is not a bare `floor` for the row's own cell grid, though.
/// Issue #1632 measured `issue_1181_fit_to_height.xlsx` row 1 (`ht="61.9"`), whose
/// cell fills and rules print on a 62pt track where a bare `floor` gives 61.
/// Four rounds of one-factor exports across 18.5-25pt and 61.5-61.9pt (row 1
/// and the empty row 25 re-declared, byte-identical no-patch re-zip control)
/// pin the cell-grid rule to `floor(height + 0.1)`, with the boundary itself
/// only sampled between 19.85 (stays down) and 19.9 (rounds up):
///
/// | declared | 18.5 | 18.75 | 19.5 | 19.75 | 19.8 | 19.85 | 19.9 | 20.6 | 22.4 | 23.7 | 23.9 | 25 | 61.5 | 61.6 | 61.75 | 61.8 | 61.9 |
/// | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: |
/// | printed | 18 | 18 | 19 | 19 | 19 | 19 | 20 | 20 | 22 | 23 | 24 | 25 | 61 | 61 | 61 | 61 | 62 |
///
/// The earlier #1068 samples remain unchanged: none lies within the last
/// tenth of a point. The #1632 controls also retain 19pt for the declared
/// 19.5pt row, superseding the earlier 20pt interpretation in #1514.
///
/// `round_up_near_whole_point` gates that correction, because it is not the
/// same grid #1102 measured for drawing anchors. This same workbook's
/// selected-month chart marker already has its native center pinned by
/// `budget_compiled_marker_centers_match_native_placement_controls`
/// (issue #1577, independent native exports, not derived from this row-1
/// model at all): applying the round-up to that marker's row-height sum
/// moves its computed center down by exactly the scaled 1pt (+0.78pt on the
/// y-axis) and fails that test, so Excel's floating-drawing anchor resolution
/// does not apply this round-up even though its cell grid does.
/// Drawing anchors therefore pass `false`. Fit-to-page aggregation also
/// retains `false` as its existing policy; near-whole-point pagination has
/// not been independently probed. Only `printed_row_height`, which becomes
/// a table row's own printed height, passes `true`.
///
/// Both declared and recomputed worksheet heights go through here. An
/// auto-sized row's worksheet height already carries what its own cells
/// need — the tallest cell font (issue #1140) and the point a wrapped
/// single-line cell adds (issue #709) — so the same `ht=15` row reaches this
/// mapping as 15 under wrapped Arial 10 and 16 under wrapped Malgun Gothic
/// 10, printing the 14.00pt and 15.00pt the golden exports show.
///
/// Keep this conversion in the XLSX parser rather than the generic table
/// renderer so DOCX/PPTX table heights retain their native semantics.
pub(super) fn native_excel_pdf_row_height(
    height: f64,
    normal_font: Option<&NormalFont>,
    round_up_near_whole_point: bool,
) -> f64 {
    match measured_printed_grid_row_height(height, normal_font) {
        Some(measured) => measured.max(1.0),
        None if round_up_near_whole_point => (height + TRUNCATING_ROW_HEIGHT_ROUND_UP_EPSILON_PT)
            .floor()
            .max(1.0),
        None => height.floor().max(1.0),
    }
}

/// How far above its row's bottom boundary Excel holds a bottom-aligned
/// cell's baseline in this workbook, however small the font, in points
/// (issues #1097, #1199, #1545).
///
/// Three families, each measured on native Excel-for-Mac exports:
///
/// - The theme-resolved face family — a scheme Normal font over a theme with
///   a usable Hang or `ea` face, resolved by the reference machine's UI —
///   floors at [`crate::render::typst_gen::SHEET_CELL_MIN_DESCENT_SEAT_PT`]:
///   six purpose-built probe workbooks print their declared tracks whole and
///   rest every 8-11pt Arial cell 4pt above the boundary (issue #1063).
/// - The remapped Calibri/Aptos family, which compacts its printed grid,
///   floors at [`crate::render::typst_gen::COMPACTED_SHEET_CELL_MIN_DESCENT_SEAT_PT`],
///   read off a ruled re-export of `10_kpi_tracker_en`'s note cell over an
///   eleven-size sweep (issue #1199).
/// - A Normal font Excel neither remaps nor resolves by script — a face the
///   reference machine has, named outright or reached through a theme with
///   neither a usable Hang nor `ea` face — takes no floor at all. One-factor
///   exports of the budget workbook of issue #1545 (Trebuchet MS 10 Normal,
///   theme without usable Hang or `ea` faces) rest 8, 10, 12, 14 and 16pt
///   cells 2, 2, 3, 3 and 4pt above their fixed row's bottom boundary: the bare rounded `hhea`
///   descent, one and two points under the other families' floors. Dropping
///   the font's `<scheme>` and moving the Normal size to 14, 20 and 30pt
///   left every seat where it was, so the family is the resolved face, not
///   the flag or the size.
///
/// Issue #1097 read the compacting family as having no floor, from the one
/// sample then available — `09_expense_report_en`'s Arial Bold 14 title, whose
/// bare `round(0.211914 x 14)` is already 3 and so cannot tell a 3pt floor
/// from none. The sizes at or under 11pt can, and #1199 measured them.
///
/// Keep this separate from [`measured_printed_grid_row_height`]. The issue
/// #1224 Arial/Courier face sweep measured row tracks only, so borrowing its
/// face set here would move baselines on evidence that says nothing about
/// them. The mechanism behind the script-face split is the open part: a
/// workbook cannot be pushed from one family to the other by anything the
/// probes varied except whether the Normal font resolves through a theme
/// that names a Hang or `ea` face (issues #1068, #1094, #1711).
pub(super) fn bottom_aligned_descent_floor_pt(normal_font: Option<&NormalFont>) -> f64 {
    match normal_font {
        // Excel's own Normal font is Calibri/Aptos 11; a workbook we cannot
        // read a stylesheet from is laid out against it.
        None => crate::render::typst_gen::COMPACTED_SHEET_CELL_MIN_DESCENT_SEAT_PT,
        Some(font) if font.resolves_through_theme_script_faces() => {
            crate::render::typst_gen::SHEET_CELL_MIN_DESCENT_SEAT_PT
        }
        Some(font) if names_a_substituted_family(font) => {
            if font.size_pt >= REMAPPED_NORMAL_MIN_SIZE_PT {
                crate::render::typst_gen::COMPACTED_SHEET_CELL_MIN_DESCENT_SEAT_PT
            } else {
                // Below the remap's size the printed grid stays whole and no
                // probe has read the seat; the script-face floor stands in
                // until one does.
                crate::render::typst_gen::SHEET_CELL_MIN_DESCENT_SEAT_PT
            }
        }
        Some(_) => 0.0,
    }
}

/// Horizontal space an icon-set icon takes before its cell's value.
///
/// Excel reserves the icon's advance and then aligns the value in what is left
/// to its right; the icon itself is drawn out of layout here, so without this
/// a centred value centres in the whole cell and lands left of Excel's (#652).
///
/// Fitted, not derived. `10_kpi_tracker_en` is the only workbook in the corpus
/// with icon sets *and* a ground-truth Excel export to measure against: every
/// value in its icon column sat 4.79-5.01pt left of Excel's, and this reserve
/// closes that to within 0.4pt.
///
/// Its icons are `3Arrows`. Other tracked fixtures carry `3TrafficLights1`,
/// `3Flags`, `3Symbols`, `4Rating`, `5ArrowsGray` and more, none of which has
/// a ground truth here, so none was used to derive or check this. A set whose
/// icons are a different width will want a different advance — the honest
/// shape of this is per-icon-set, once there is something to measure it on.
const ICON_SET_VALUE_RESERVE_PT: f64 = 9.6;

/// Cell insets for spreadsheet tables. Excel's native single-line track is
/// asymmetric around bottom-aligned text: 1pt above and 1.5pt below. Typst's
/// default 5pt vertical inset overflowed auto-height rows (issue #396), while
/// a 1pt bottom inset left them about 0.5pt short (issue #411).
///
/// The sides are asymmetric too — 3pt left against 2pt right — measured on the
/// ten native Excel for Mac exports under
/// `tests/golden_mocks/business/expected/xlsx/`. With this pair the 139
/// left-aligned runs sit on Excel's pen origin to a median of 0.000pt and the
/// 135 right-aligned ones on its pen end to a mean of +0.006pt; a 3pt right
/// inset leaves those same right-aligned runs a whole point short (-0.994pt).
///
/// Issue #657 set both sides to 3pt on the reading that an asymmetric pair
/// moves every *centred* run by half the difference. That much is right, and
/// it is why [`aligned_cell_padding`] splits this total evenly for a centred
/// cell; what it got wrong was carrying the symmetry over to the right-aligned
/// case, where Excel's own export puts the edge a whole point further out
/// (issue #1157).
///
/// The 5pt total is also the padding [`default_column_width_pt`] adds at the
/// Calibri 11 workbook default, whose 6pt unit falls in the 5-8pt bracket
/// where the pair is 5 — the column formula and the text box are the same
/// padding seen from two sides, at every unit and not only this one.
///
/// Neither side is a constant of Excel's: both step with the cell font's
/// whole-point digit advance, and this pair is what that step gives a Calibri
/// 11 cell. [`styled_cell_padding`] prices both sides per cell (issues #1165,
/// #1232); this constant remains the Calibri 11 default and the source of the
/// font-independent vertical insets.
pub(super) const XLSX_CELL_PADDING: crate::ir::Insets = crate::ir::Insets {
    top: 1.0,
    right: 2.0,
    bottom: 1.5,
    left: 3.0,
};

/// Whether this cell's wrapped text needs more than the single line its row's
/// mapped track allows.
///
/// `wrapText` only says the cell *may* wrap. What decides is whether the text
/// fits the width it has — its own column, or the whole merge when it spans
/// several — after the horizontal inset the cell is laid out with. An explicit
/// line break always needs a second line.
fn cell_wraps_past_one_line(
    ctx: &SheetContext,
    col_idx: u32,
    row_idx: u32,
    col_span: u32,
    runs: &[Run],
    umya_cell: Option<&umya_spreadsheet::Cell>,
    cell_padding: Insets,
) -> bool {
    if runs.is_empty() {
        return false;
    }
    let has_wrap_text: bool = umya_cell
        .and_then(|cell| cell.get_style().get_alignment().cloned())
        .map(|alignment| *alignment.get_wrap_text())
        .unwrap_or(false);
    if !has_wrap_text {
        return false;
    }
    if runs.iter().any(|run| run.text.contains('\n')) {
        return true;
    }
    let available_width: f64 = (col_idx..col_idx + col_span)
        .map(|col| {
            ctx.column_widths
                .get((col - ctx.col_start) as usize)
                .copied()
                .unwrap_or(0.0)
        })
        .sum::<f64>()
        - cell_padding.left
        - cell_padding.right
        - ctx.cell_indent_pt(col_idx, row_idx);
    estimate_text_width_pt(runs) > available_width
}

/// The height a row prints at: the fixed track of
/// `printed_grid_row_height_pt`, calibrated to native Excel's PDF grid.
/// Exception: auto-sized rows (customHeight=false) whose wrapped text needs a
/// second line stay content-driven — our text metrics differ slightly from
/// Excel's and a fixed height could clip a wrapped line.
///
/// The exception is deliberately about the *text*, not about the `wrapText`
/// flag. Keying it on the flag made it fire on rows that never wrap: the ten
/// business mocks set `wrapText` on every data cell, so every ht=15 auto row
/// was sized by its own content box instead of by Excel's track — 15.00pt
/// against Excel's 14.00pt on the six Latin workbooks (issue #710), and
/// 22.32pt against 15.00pt on the Korean ones, where the East Asian line
/// factor compounded it (issue #709). A wrapped cell that fits its line still
/// counts for one point of Excel's own recompute, which `auto_row_height_pt`
/// folds into the track.
fn printed_row_height(
    sheet: &umya_spreadsheet::Worksheet,
    row_idx: u32,
    row_wraps_past_one_line: bool,
    ctx: &SheetContext,
) -> Option<f64> {
    let is_custom_height: bool = sheet
        .get_row_dimension(&row_idx)
        .map(|row| *row.get_custom_height())
        .unwrap_or(false);
    if !is_custom_height && row_wraps_past_one_line {
        return None;
    }
    Some(printed_grid_row_height_pt(
        sheet,
        row_idx,
        ctx.normal_font.as_ref(),
        Some(&ctx.row_boundary_points),
        true,
    ))
}

/// The worksheet height of a row that records none: what Excel recomputes
/// from the Normal font, or the declared hint where that recompute is
/// unmeasured.
pub(super) fn worksheet_default_row_height_pt(
    sheet: &umya_spreadsheet::Worksheet,
    normal_font: Option<&NormalFont>,
) -> f64 {
    recomputed_default_row_height_pt(sheet, normal_font)
        .unwrap_or_else(|| declared_default_row_height_pt(sheet))
}

/// The worksheet height of one particular auto-sized row — one recording no
/// `ht`, or recording one without `customHeight`. Excel sizes such a row from
/// the tallest font its *own cells* carry; the sheet's recomputed default only
/// covers a row whose cells hold nothing taller.
///
/// Native Excel-for-Mac export of `issue_1060_sheet_row_line_box_probe.xlsx`,
/// whose Normal font is a theme-scheme Calibri 11 that none of its cells use;
/// AppleScript `row height of row N` and the `mutool draw -F trace` baseline
/// pitch agree on every row (issue #1140):
///
/// | rows | cell font | Excel row |
/// | --- | --- | ---: |
/// | 1-6, 8-13 | Malgun Gothic 14 | 20.00pt |
/// | 15-17 | Malgun Gothic 24 | 35.00pt |
///
/// Sizing all fifteen from the Normal font's own 17pt track instead left the
/// last of them 88.00pt up the page.
///
/// Each cell taller than the Normal font is measured against the series of
/// the face it names, through [`cell_font_row_height_pt`], and the tallest
/// of those rows wins (issue #1550): the probe workbook's cells name the very
/// face its scheme resolves to, which is why the Normal font's series once
/// answered for them, but an Arial Bold 18 title under a Trebuchet MS Normal
/// prints Arial's 23pt, not the UI face's 27pt.
///
/// The term only ever raises the track. What Excel gives a row whose cells
/// are *smaller* than the Normal font is not measured here, and neither is a
/// size the face's series skips, so neither is interpolated between measured
/// points that step irregularly (15pt at 10, 17pt at 11, 20pt at 14). A row
/// holding something taller than the Normal font at a face or size no series
/// covers falls back to its own cached `ht` where it has one: that is the
/// height Excel last measured for this very text, and the sheet default would
/// print a 24pt title into a 15pt row.
///
/// A sheet marking its default `customHeight` is left alone as well: that
/// declared default is honoured for `ht`-less rows (issue #1047), and whether
/// a tall cell still grows one of them was never exported.
///
/// `cached_height_pt` is the `ht` such a row records without `customHeight` —
/// Excel's own last recompute of it, kept as the base only where this
/// workbook's Normal font has no measured recompute of its own (issue #1151).
fn auto_row_height_pt(
    sheet: &umya_spreadsheet::Worksheet,
    row_idx: u32,
    normal_font: Option<&NormalFont>,
    cached_height_pt: Option<f64>,
) -> f64 {
    let base_height_pt: f64 = match cached_height_pt {
        Some(cached_height_pt) => {
            recomputed_default_row_height_pt(sheet, normal_font).unwrap_or(cached_height_pt)
        }
        None => worksheet_default_row_height_pt(sheet, normal_font),
    };
    if *sheet.get_sheet_format_properties().get_custom_height() {
        return base_height_pt;
    }
    let Some(font) = normal_font else {
        return base_height_pt;
    };
    let wrapped_height_pt: f64 =
        wrapped_cell_row_height_pt(sheet, row_idx, font, base_height_pt).unwrap_or(base_height_pt);
    let taller_cell_rows: Vec<Option<f64>> = sheet
        .get_collection_by_row(&row_idx)
        .into_iter()
        .filter_map(|cell| cell.get_style().get_font())
        .filter(|cell_font| *cell_font.get_size() > font.size_pt)
        .map(|cell_font| cell_font_row_height_pt(cell_font, font))
        .collect();
    if taller_cell_rows.is_empty() {
        return wrapped_height_pt;
    }
    let unmeasured_height_pt: f64 = cached_height_pt.unwrap_or(base_height_pt);
    taller_cell_rows
        .into_iter()
        .collect::<Option<Vec<f64>>>()
        .and_then(|rows| rows.into_iter().max_by(f64::total_cmp))
        .unwrap_or(unmeasured_height_pt)
        .max(wrapped_height_pt)
}

/// The row Excel's table measure gives one cell's font: the measured series
/// of the face that font resolves to, at its size, or `None` where no series
/// covers that face and size.
///
/// The series belongs to the face the cell *names*, not to the Normal font's
/// face at the cell's size. Native Excel-for-Mac one-factor exports of
/// `issue_1181_fit_to_height.xlsx` — Trebuchet MS 10 Normal deferring to a
/// theme with neither a usable Hang nor `ea` face, one Arial Bold cell in an
/// auto row —
/// print that row 13/13/13/14/16/17/18/19/20/22/23/25/28/30pt at 8-24pt: from
/// 10pt up exactly Arial's series, and the workbook's default row below it.
/// The same row holding Courier New, Segoe UI, Georgia, Times New Roman,
/// Verdana or Calibri at 18pt prints 24/26/23/23/23/24, each its own face's
/// entry, and bold weight moves none of them (issue #1550). Sizing the row
/// from the Normal font's series printed the UI face's 27pt over Arial's 23.
///
/// A cell font deferring to a theme scheme resolves the way the Normal font
/// does — through the theme's UI-script face (Hang, then a nonempty `ea`
/// face, under a Korean UI; Latin under a Latin UI), else on its declared
/// family — and a font naming no family at all inherits the
/// Normal font's resolved face.
fn cell_font_row_height_pt(
    cell_font: &umya_spreadsheet::structs::Font,
    normal_font: &NormalFont,
) -> Option<f64> {
    let size_pt: f64 = *cell_font.get_size();
    let theme_face: Option<&str> = ThemeFontSlot::parse(cell_font.get_scheme())
        .and_then(|slot| normal_font.theme_ui_script_faces.face(slot));
    match theme_face {
        Some(face) => measured_family_row_height_pt(face, size_pt),
        None if cell_font.get_name().is_empty() => measured_row_height_pt(normal_font, size_pt),
        None => measured_family_row_height_pt(cell_font.get_name(), size_pt),
    }
}

/// The point a wrapped cell adds to the row its face recomputes, once its
/// text is laid out rather than merely measured.
const WRAPPED_CELL_ROW_LIFT_PT: f64 = 1.0;

/// The tallest row any wrapped, unmerged, non-empty cell of this auto row
/// re-measures it to, or `None` where no cell lifts it above
/// `base_height_pt`.
///
/// Excel sizes an unwrapped cell's row from a per-face table (the series
/// above), but a `wrapText` cell is laid out, and the laid-out line costs
/// one point more than the table row of the same face and size — even when
/// the text fits one line. Native Excel-for-Mac readings of
/// `row height of row N`, one single-line cell per auto row, fifteen faces
/// at fourteen sizes, under a Normal font of Arial 8 (so an 11pt default
/// masks nothing), issue #709:
///
/// | face at 10pt | unwrapped | wrapped |
/// | --- | ---: | ---: |
/// | Arial, Times New Roman, Verdana, Tahoma, Georgia | 13 | 14 |
/// | Courier New, Segoe UI, Calibri, Aptos | 14 | 15 |
/// | Malgun Gothic, 맑은 고딕 | 15 | 16 |
///
/// Every one of the 210 wrapped readings is its unwrapped twin plus one, and
/// the unwrapped column reproduces every series above exactly, which is the
/// probe's control. Korean text, bold weight and the cell's own width move
/// nothing; an empty wrapped cell and a wrapped cell inside a merged range
/// read the bare unwrapped row.
///
/// Under a taller Normal font the lift shows only where the face's own row
/// reaches the default: swept again under Calibri 9, 11 and 12, Arial 11 and
/// 12, Segoe UI 10 and Malgun Gothic 10, a wrapped cell whose face recomputes
/// at least the default row reads one point over the larger of the two, and
/// one whose face recomputes a shorter row mostly keeps the default. "Mostly"
/// is the open edge: a face recomputing exactly one point under the default
/// still lifts under some Normal fonts (Arial 11 under Calibri 11 reads 16,
/// this model says 15). That case is left at the default rather than guessed,
/// so nothing here prints a row taller than Excel's.
///
/// This is what every Korean business mock's data rows carry — a wrapped
/// Malgun Gothic 10 cell under Calibri 11 reads 16, and the compacting grid
/// prints 15.00pt where the bare 15 printed 14.
fn wrapped_cell_row_height_pt(
    sheet: &umya_spreadsheet::Worksheet,
    row_idx: u32,
    normal_font: &NormalFont,
    base_height_pt: f64,
) -> Option<f64> {
    sheet
        .get_collection_by_row(&row_idx)
        .into_iter()
        .filter(|cell| {
            cell.get_style()
                .get_alignment()
                .is_some_and(|alignment| *alignment.get_wrap_text())
        })
        .filter(|cell| !cell.get_value().trim().is_empty())
        .filter(|cell| {
            let coordinate = cell.get_coordinate();
            !cell_sits_in_a_merged_range(
                sheet,
                *coordinate.get_col_num(),
                *coordinate.get_row_num(),
            )
        })
        .filter_map(|cell| match cell.get_style().get_font() {
            Some(font) if !font.get_name().is_empty() => {
                measured_family_row_height_pt(font.get_name(), *font.get_size())
            }
            _ => measured_row_height_pt(normal_font, normal_font.size_pt),
        })
        .filter(|face_row_height_pt| *face_row_height_pt >= base_height_pt)
        .map(|face_row_height_pt| face_row_height_pt + WRAPPED_CELL_ROW_LIFT_PT)
        .max_by(f64::total_cmp)
}

/// Whether the cell at (`col`, `row`) lies inside any merged range of the
/// sheet, its top-left member included.
fn cell_sits_in_a_merged_range(sheet: &umya_spreadsheet::Worksheet, col: u32, row: u32) -> bool {
    sheet.get_merge_cells().iter().any(|range| {
        let start_col: u32 = range
            .get_coordinate_start_col()
            .map(|c| *c.get_num())
            .unwrap_or(1);
        let start_row: u32 = range
            .get_coordinate_start_row()
            .map(|r| *r.get_num())
            .unwrap_or(1);
        let end_col: u32 = range
            .get_coordinate_end_col()
            .map(|c| *c.get_num())
            .unwrap_or(start_col);
        let end_row: u32 = range
            .get_coordinate_end_row()
            .map(|r| *r.get_num())
            .unwrap_or(start_row);
        (start_col..=end_col).contains(&col) && (start_row..=end_row).contains(&row)
    })
}

/// The whole-point track a row occupies in Excel's printed grid, whatever its
/// own content would need.
///
/// This is the one row metric anything laid out on the page may use — cells
/// and drawing anchors alike. Excel prints a drawing against the same grid it
/// prints the cells against: on `issue_1066_blip_effect_picture.xlsx` the
/// worksheet seats the picture 96.00pt down and 112.00pt tall over 16pt rows,
/// and the export draws it 90.00pt down and 105.00pt tall over the 15pt track
/// those rows compact to — six and seven of each, the ratio exact
/// (issue #1102). That measured equivalence stops at the near-whole-point
/// round-up issue #1632 adds on top of the same grid: `round_up_near_whole_point`
/// forwards straight to [`native_excel_pdf_row_height`], whose doc comment
/// has the test-based evidence (issue #1577's native-pinned chart-marker
/// centers) showing a drawing anchor does not take it. Pass `true` only from
/// the call that becomes a table row's own printed height.
///
/// A recorded `ht` is that track only when the row marks it `customHeight`.
/// Without the flag it is a cached auto-height that Excel discards, sizing the
/// row from the Normal font on load as it does a row recording nothing at all:
/// swept one Normal font size per export of the same workbook, whose rows 1,
/// 3, 4 and 5 carry `ht="16"` and no `customHeight` while row 7 carries no
/// dimension, `height of row 1` and `height of row 7` answer the same number
/// at every size, and neither is 16 except where the recompute lands there
/// (issue #1151).
///
/// The returned table-row height governs this row's printed baseline, not
/// merely its worksheet `height` property. Excel reserves one PDF point when
/// this row begins with `thickTop`, plus one when the preceding row ends with
/// `thickBot`. Native PDF baseline pitches on
/// `SH107-9-x-9-Formatted-Table.xlsx` are 19/17/19/19/17/17/17/17pt against
/// its bare 17pt track, exactly the previous-bottom plus current-top pattern. A
/// separate 8-24pt Normal-font sweep kept each term at 1pt, so apply it after
/// the font-dependent grid mapping rather than scaling it. A `customHeight`
/// already declares the full boundary, so only flags belonging to automatic
/// rows contribute: adding the custom flags in `issue_1181_fit_to_height.xlsx`
/// again grows its native 161.87pt chart area to 163.43pt (issue #1228).
pub(super) fn printed_grid_row_height_pt(
    sheet: &umya_spreadsheet::Worksheet,
    row_idx: u32,
    normal_font: Option<&NormalFont>,
    row_boundary_points: Option<&super::row_boundaries::RowBoundaryPoints>,
    round_up_near_whole_point: bool,
) -> f64 {
    let dimension: Option<&umya_spreadsheet::structs::Row> = sheet.get_row_dimension(&row_idx);
    let declared_height: Option<f64> = dimension
        .map(|row| *row.get_height())
        .filter(|height| *height > 0.0);
    let is_custom_height: bool = dimension
        .map(|row| *row.get_custom_height())
        .unwrap_or(false);
    let worksheet_height: f64 = match (is_custom_height, declared_height) {
        (true, Some(height)) => height,
        (_, cached_height) => auto_row_height_pt(sheet, row_idx, normal_font, cached_height),
    };
    let boundary_points: f64 = f64::from(
        row_boundary_points
            .and_then(|points| points.get(&row_idx))
            .copied()
            .unwrap_or(0),
    );
    native_excel_pdf_row_height(worksheet_height, normal_font, round_up_near_whole_point)
        + boundary_points
}

/// The outline a merged range prints: each side taken from the members that
/// sit on that edge, rather than from the top-left member alone.
///
/// Excel writes a range's border format onto its constituent cells, so a rule
/// under a two-row header lands on the *bottom* row's cells and a rule down the
/// right-hand side lands on the right column's — neither of which the top-left
/// member records. Collapsing the range to that one cell dropped both
/// (issue #939).
///
/// One IR border holds a single side each, so the first member along an edge
/// that declares that side wins. Excel lets the members disagree and paints
/// each segment from its own cell; a range whose edge is formatted as a unit —
/// which is what applying a border to a merged range produces — has them all
/// agreeing anyway.
fn merged_range_border(
    sheet: &umya_spreadsheet::Worksheet,
    ctx: &SheetContext,
    col: u32,
    row: u32,
    info: &MergeInfo,
) -> Option<CellBorder> {
    let last_col: u32 = col + info.col_span.saturating_sub(1);
    let last_row: u32 = row + info.row_span.saturating_sub(1);
    let side_of = |member_col: u32, member_row: u32| -> Option<CellBorder> {
        sheet
            .get_cell((member_col, member_row))
            .and_then(|cell| extract_cell_borders(cell, ctx.theme.as_ref()))
    };
    let first_along = |cells: &mut dyn Iterator<Item = (u32, u32)>,
                       pick: fn(CellBorder) -> Option<BorderSide>|
     -> Option<BorderSide> {
        cells
            .filter_map(|(c, r)| side_of(c, r).and_then(pick))
            .next()
    };

    let border = CellBorder {
        top: first_along(&mut (col..=last_col).map(|c| (c, row)), |b| b.top),
        bottom: first_along(&mut (col..=last_col).map(|c| (c, last_row)), |b| b.bottom),
        left: first_along(&mut (row..=last_row).map(|r| (col, r)), |b| b.left),
        right: first_along(&mut (row..=last_row).map(|r| (last_col, r)), |b| b.right),
    };
    let CellBorder {
        top,
        bottom,
        left,
        right,
    } = &border;
    (top.is_some() || bottom.is_some() || left.is_some() || right.is_some()).then_some(border)
}

/// Lay a table style's rules under whatever borders the cell declares itself.
///
/// Direct cell formatting beats the table style in Excel, so a side the cell
/// already states is left alone and the style only fills in the rest
/// (issue #1080) — the same precedence the banded fill follows.
fn add_table_style_rules(
    declared: Option<CellBorder>,
    ctx: &SheetContext,
    col: u32,
    row: u32,
) -> Option<CellBorder> {
    let Some(rules) = ctx
        .table_styles
        .iter()
        .find_map(|style| style.border_at(col, row))
    else {
        return declared;
    };
    let Some(declared) = declared else {
        return Some(rules);
    };
    Some(CellBorder {
        top: declared.top.or(rules.top),
        bottom: declared.bottom.or(rules.bottom),
        left: declared.left.or(rules.left),
        right: declared.right.or(rules.right),
    })
}

/// Whether the cell XF merely repeats the workbook's default dark text ink.
///
/// An un-tinted `theme="1"` font colour is not a direct colour veto. Excel
/// copies it into XFs that carry unrelated direct formatting: SH107's I1
/// names the regular theme-dark Normal font beside its pale-yellow fill, but
/// the `TableStyleMedium2` header still prints the run white (issue #1230).
/// A non-default RGB, indexed colour, or tinted theme colour remains a real
/// direct override and keeps precedence over the table style.
fn cell_font_repeats_default_dark_ink(cell: &umya_spreadsheet::Cell) -> bool {
    let Some(font) = cell.get_style().get_font() else {
        return false;
    };
    let color = font.get_color();
    color.get_argb().is_empty()
        && *color.get_theme_index() == 1
        && color.get_tint().abs() < f64::EPSILON
}

/// Build TableRows for a range of rows in a sheet.
pub(super) fn build_rows_for_range(
    sheet: &umya_spreadsheet::Worksheet,
    ctx: &SheetContext,
    row_start: u32,
    row_end: u32,
) -> Vec<TableRow> {
    let num_rows = (row_end - row_start + 1) as usize;
    let mut rows = Vec::with_capacity(num_rows);
    for row_idx in row_start..=row_end {
        let mut cells = Vec::with_capacity(ctx.num_cols);
        let mut row_wraps_past_one_line = false;
        // A row-level `customFormat` style paints the row's cell-less grid
        // positions too — Excel fills the whole printed band, including
        // spill-reached columns holding no `<c>` element (issue #718).
        let row_style_fill: Option<Color> = sheet
            .get_row_dimension(&row_idx)
            .and_then(|row| extract_style_background(row.get_style(), ctx.theme.as_ref()));
        for col_idx in ctx.col_start..=ctx.col_end {
            // Skip cells that are part of a merge but not the top-left
            if ctx.merge_skips.contains(&(col_idx, row_idx)) {
                continue;
            }
            if ctx.leaves_out_cell(col_idx, row_idx) {
                let (col_span, row_span) = ctx
                    .merge_tops
                    .get(&(col_idx, row_idx))
                    .map_or((1, 1), |info| (info.col_span, info.row_span));
                cells.push(TableCell {
                    col_span,
                    row_span,
                    ..TableCell::default()
                });
                continue;
            }

            // umya-spreadsheet tuple is (column, row), both 1-indexed
            let umya_cell = sheet.get_cell((col_idx, row_idx));
            let cell_indent_pt: f64 = ctx.cell_indent_pt(col_idx, row_idx);
            let mut value = umya_cell.map(formatted_cell_value).unwrap_or_default();
            if let Some(cell) = umya_cell
                && let Some(number_format) = cell.get_style().get_number_format()
                && uses_native_arabic_digits(number_format.get_format_code())
            {
                value = to_arabic_indic_digits(&value);
            }

            // Extract formatting from the cell
            let mut text_style = umya_cell
                .map(|cell| {
                    extract_cell_text_style(cell, ctx.normal_font.as_ref(), ctx.theme.as_ref())
                })
                .unwrap_or_default();
            // A table style prints its header row bold. The cell's own font
            // wins where it declares a weight, and conditional formatting
            // below overrides both (issue #1080).
            if ctx
                .table_styles
                .iter()
                .any(|style| style.bolds_header_at(col_idx, row_idx))
            {
                text_style.bold.get_or_insert(true);
            }
            // A Medium table fills its header row in the accent and prints the
            // runs on it white. A real direct font colour keeps precedence,
            // but the default theme-dark ink repeated in a cell XF does not
            // veto the table header's colour (issues #1125, #1230).
            if let Some(header_ink) = ctx
                .table_styles
                .iter()
                .find_map(|style| style.header_text_color_at(col_idx, row_idx))
                && (text_style.color.is_none()
                    || umya_cell.is_some_and(cell_font_repeats_default_dark_ink))
            {
                text_style.color = Some(header_ink);
            }
            // A number format's selected section may name the ink it paints,
            // and that name wins over the colour the cell's font declares —
            // the `[Red]` negative section of built-in format 8 reddens a
            // negative currency value whatever the font says (issue #1776).
            // Conditional formatting below still overrides it, as Excel does.
            if let Some(cell) = umya_cell
                && let Some(number) = cell.get_value_number()
                && let Some(number_format) = cell.get_style().get_number_format()
                && let Some(section_ink) = number_format_text_color_with_palette(
                    number_format.get_format_code(),
                    number,
                    ctx.indexed_colors.as_deref(),
                )
            {
                text_style.color = Some(section_ink);
            }
            // Excel prices both horizontal sides of the cell's text box from
            // the cell's own font. Read before the runs take the style, and
            // use the same box for the width the line has and where either
            // aligned edge sits (issues #1165, #1232).
            let cell_padding: Insets = styled_cell_padding(&text_style, ctx.normal_font.as_ref());
            let (cell_alignment, cell_vertical_align) = umya_cell
                .map(extract_cell_alignment)
                .unwrap_or((None, None));
            // Excel rests every bottom-aligned line of a `thickBot` row one
            // sheet point higher; the flag belongs to the row, so every cell
            // in it carries the lift (issue #1545).
            let row_has_thick_bottom: bool = sheet
                .get_row_dimension(&row_idx)
                .is_some_and(|row| *row.get_thick_bot());
            let mut background = umya_cell
                .and_then(|cell| extract_cell_background(cell, ctx.theme.as_ref()))
                .or(if umya_cell.is_none() {
                    row_style_fill
                } else {
                    None
                });
            // A merged range is one IR cell, but Excel composes its outline
            // from the members on each edge, so reading only the top-left one
            // loses every side the range declares elsewhere (issue #939).
            let border = match ctx.merge_tops.get(&(col_idx, row_idx)) {
                Some(info) => merged_range_border(sheet, ctx, col_idx, row_idx, info),
                None => umya_cell.and_then(|cell| extract_cell_borders(cell, ctx.theme.as_ref())),
            };
            let border: Option<CellBorder> = add_table_style_rules(border, ctx, col_idx, row_idx);

            // Apply conditional formatting overrides
            let mut data_bar = None;
            let mut icon_text = None;
            let mut icon_color = None;
            let mut icon_shading = None;
            if let Some(ovr) = ctx.cond_fmt_overrides.get(&(col_idx, row_idx)) {
                if ovr.background.is_some() {
                    background = ovr.background;
                }
                if ovr.font_color.is_some() {
                    text_style.color = ovr.font_color;
                }
                if let Some(bold) = ovr.bold {
                    text_style.bold = Some(bold);
                }
                data_bar = ovr.data_bar.clone();
                icon_text = ovr.icon_text.clone();
                icon_color = ovr.icon_color;
                icon_shading = ovr.icon_shading;
            }
            let sparkline = ctx.sparklines.get(&(col_idx, row_idx)).cloned();

            // Rich-text shared strings carry per-run formatting (bold labels,
            // per-run fonts/colors) that the cell's single xf style loses —
            // emit one IR run per rich run instead of flattening.
            let rich_text: Option<umya_spreadsheet::RichText> =
                umya_cell.and_then(|cell| cell.get_cell_value().get_raw_value().get_rich_text());
            let mut runs: Vec<Run> = if let Some(rich_text) = rich_text {
                rich_text
                    .get_rich_text_elements()
                    .iter()
                    .filter(|element| !element.get_text().is_empty())
                    .map(|element| Run {
                        text: element.get_text().to_string(),
                        style: element
                            .get_run_properties()
                            .map(|font| {
                                apply_rich_run_font(
                                    &text_style,
                                    font,
                                    ctx.theme.as_ref(),
                                    ctx.normal_font.as_ref(),
                                )
                            })
                            .unwrap_or_else(|| text_style.clone()),
                        href: None,
                        footnote: None,
                        inline_box: None,
                    })
                    .collect()
            } else if value.is_empty() {
                Vec::new()
            } else {
                vec![Run {
                    text: value.clone(),
                    style: text_style.clone(),
                    href: None,
                    footnote: None,
                    inline_box: None,
                }]
            };

            // Excel's "general" horizontal alignment follows the text
            // direction: cells whose text starts with a right-to-left script
            // print right-aligned.
            let cell_alignment: Option<crate::ir::Alignment> = cell_alignment.or_else(|| {
                runs.iter()
                    .flat_map(|run| run.text.chars())
                    .find_map(strong_direction)
                    .filter(|is_rtl| *is_rtl)
                    .map(|_| crate::ir::Alignment::Right)
            });
            let paragraph_alignment = cell_alignment.or_else(|| {
                umya_cell
                    .and_then(|cell| cell.get_value_number())
                    .map(|_| crate::ir::Alignment::Right)
            });

            if matches!(
                paragraph_alignment,
                Some(crate::ir::Alignment::Center | crate::ir::Alignment::Right)
            ) {
                super::line_end_spaces::drop_hanging_line_end_spaces(&mut runs, umya_cell);
            }

            let (col_span, row_span) = if let Some(info) = ctx.merge_tops.get(&(col_idx, row_idx)) {
                (info.col_span, info.row_span)
            } else {
                (1, 1)
            };

            let mut sheet_number_format_reserved_glyphs: Option<String> = None;
            let mut sheet_number_format_accounting_leading_reserved_glyphs: Option<String> = None;
            if let Some(cell) = umya_cell
                && let Some(number) = cell.get_value_number()
                && let Some(number_format) = cell.get_style().get_number_format()
            {
                let format_code: &str = number_format.get_format_code();
                let cell_width_pt: f64 = (col_idx..col_idx + col_span)
                    .filter_map(|col| {
                        ctx.column_widths
                            .get((col - ctx.col_start) as usize)
                            .copied()
                    })
                    .sum();
                let overflow_replacement = numeric_overflow_replacement(
                    &value,
                    number,
                    format_code,
                    &text_style,
                    ctx.normal_font.as_ref(),
                    cell_width_pt,
                    cell_padding,
                    cell_indent_pt,
                );
                if let Some(replacement) = &overflow_replacement
                    && let Some(run) = runs.first_mut()
                {
                    run.text = replacement.clone();
                } else if overflow_replacement.is_none()
                    && matches!(paragraph_alignment, Some(crate::ir::Alignment::Right))
                {
                    let accounting_fill: Option<AccountingNumberFormatFill> =
                        selected_accounting_number_format_fill(format_code, number);
                    if let Some(fill) = accounting_fill
                        && runs.len() == 1
                        && let Some((prefix, numeric_value)) =
                            split_accounting_formatted_value(&value, &fill)
                    {
                        let mut prefix_run: Run = runs[0].clone();
                        prefix_run.text = prefix;
                        runs[0].text = numeric_value;
                        runs.insert(0, prefix_run);
                        sheet_number_format_accounting_leading_reserved_glyphs =
                            Some(fill.leading_reserved_glyphs);
                        sheet_number_format_reserved_glyphs =
                            (!fill.trailing_reserved_glyphs.is_empty())
                                .then_some(fill.trailing_reserved_glyphs);
                    } else {
                        sheet_number_format_reserved_glyphs =
                            right_aligned_number_format_reserve_glyphs(format_code, number);
                    }
                }
            }

            let spill_width: Option<f64> = compute_spill_width(
                sheet,
                ctx,
                col_idx,
                row_idx,
                &runs,
                paragraph_alignment,
                col_span,
                umya_cell,
                cell_padding,
            );
            // The line's own extent from the cell's left gridline, so
            // pagination can tell a line that crosses a page-column boundary
            // from one that merely has the reach to (issue #1714), priced on
            // the advance grid Excel paces the line with (issue #1659).
            let spill_line_extent: Option<SheetLineExtent> = spill_width.map(|_| {
                sheet_line_extent(
                    &runs,
                    ctx.normal_font.as_ref(),
                    cell_padding.left + ctx.cell_indent_pt(col_idx, row_idx),
                )
            });

            row_wraps_past_one_line |= cell_wraps_past_one_line(
                ctx,
                col_idx,
                row_idx,
                col_span,
                &runs,
                umya_cell,
                cell_padding,
            );

            let content = if runs.is_empty() {
                Vec::new()
            } else {
                vec![Block::Paragraph(Paragraph {
                    style: ParagraphStyle {
                        alignment: paragraph_alignment,
                        sheet_number_format_reserved_glyphs: sheet_number_format_reserved_glyphs
                            .map(String::into_boxed_str),
                        sheet_number_format_accounting_leading_reserved_glyphs:
                            sheet_number_format_accounting_leading_reserved_glyphs
                                .map(String::into_boxed_str),
                        ..ParagraphStyle::default()
                    },
                    runs,
                })]
            };

            // An explicit cell fill wins; the table's banding only shows
            // through where the cell declares none (issue #532).
            let background: Option<Color> = background.or_else(|| {
                ctx.table_styles
                    .iter()
                    .find_map(|stripes| stripes.fill_at(col_idx, row_idx))
            });

            // An icon is drawn out of layout at the cell's left edge, so
            // it consumes no width and a centred value centres in the
            // whole cell. Excel reserves the icon's advance first and
            // aligns the value in what remains to its right, which is
            // where the extra left inset comes from (issue #652).
            let padding: Option<Insets> = {
                let aligned: Insets = aligned_cell_padding(cell_padding, paragraph_alignment);
                let base: Insets = match icon_text {
                    Some(_) => Insets {
                        left: aligned.left + ICON_SET_VALUE_RESERVE_PT,
                        ..aligned
                    },
                    None => aligned,
                };
                let indented: Insets =
                    indented_cell_padding(base, cell_indent_pt, paragraph_alignment);
                (indented != default_cell_padding(ctx.normal_font.as_ref())).then_some(indented)
            };

            cells.push(TableCell {
                content,
                col_span,
                row_span,
                border,
                diagonals: None,
                background,
                background_alpha: None,
                data_bar,
                sparkline,
                padding,
                icon_text,
                icon_color,
                icon_shading,
                spill_width,
                spill_continuation_offset_pt: None,
                spill_line_extent,
                vertical_align: cell_vertical_align,
                row_has_thick_bottom,
                wraps_text: cell_wraps_text(umya_cell),
            });
        }

        let height: Option<f64> = if ctx.hidden.rows.contains(&row_idx) {
            Some(0.0)
        } else {
            printed_row_height(sheet, row_idx, row_wraps_past_one_line, ctx)
        };

        rows.push(TableRow {
            cant_split: false,
            cells,
            height,
            minimum_height: None,
        });
    }
    rows
}

/// The point metric every column width is scaled by. Excel derives it from
/// the workbook Normal font — the face it resolves to, so a theme-scheme
/// font prices its unit as the theme's UI-script face (issue #1380); cell
/// fonts do not participate (issue #366).
/// When `xl/styles.xml` was unreadable, fall back to the dominant cell font
/// — which on a sheet with no cells lands on the legacy 5.25pt default.
/// Shared by populated and drawing-only sheets so both scale from the same
/// digit metric (issue #620); drawing-only sheets still price every column at
/// the default width because their context carries no `<cols>` overrides.
pub(super) fn resolve_column_unit_pt(
    sheet: &umya_spreadsheet::Worksheet,
    normal_font: Option<&NormalFont>,
) -> f64 {
    normal_font
        // Bold is not modelled here: `NormalFont` carries no weight, and cell
        // fonts do not participate in column pricing at all (issue #366).
        .map(|font| column_unit_pt(font.resolved_family(), font.size_pt, false))
        .unwrap_or_else(|| sheet_column_unit_pt(sheet))
}

/// Last column that contributes visible sheet ink before text overflow.
///
/// `Worksheet::get_highest_column_and_row` follows the worksheet dimension,
/// which includes value-less cells carrying non-visual metadata such as
/// `quotePrefix`. Excel does not let those cells claim printed width: SH107
/// declares A:K, but its quote-prefix-only J/K cells produce no second page
/// in the native export (issue #1229).
///
/// A value-less cell that paints a fill or border remains part of the printed
/// grid. The same applies to visible conditional formatting and a table style
/// whose band or rules cover otherwise empty cells.
fn inferred_printed_max_col(
    sheet: &umya_spreadsheet::Worksheet,
    theme: Option<&umya_spreadsheet::structs::drawing::Theme>,
    table_styles: &[crate::parser::xlsx::tables::TableStyleRange],
    cond_fmt_overrides: &HashMap<(u32, u32), crate::parser::cond_fmt::CondFmtOverride>,
) -> u32 {
    let cell_max: u32 = sheet
        .get_cell_collection()
        .iter()
        .filter(|cell| {
            !cell.get_cell_value().get_raw_value().is_empty()
                || extract_cell_background(cell, theme).is_some()
                || extract_cell_borders(cell, theme).is_some()
        })
        .map(|cell| *cell.get_coordinate().get_col_num())
        .max()
        .unwrap_or(0);
    let table_max: u32 = table_styles
        .iter()
        .filter_map(|style| style.painted_end_col())
        .max()
        .unwrap_or(0);
    let conditional_max: u32 = cond_fmt_overrides
        .iter()
        .filter(|(_, ovr)| {
            ovr.background.is_some() || ovr.data_bar.is_some() || ovr.icon_text.is_some()
        })
        .map(|(&(col, _), _)| col)
        .max()
        .unwrap_or(0);

    cell_max.max(table_max).max(conditional_max)
}

/// Last row that contributes visible sheet ink, by the same test
/// [`inferred_printed_max_col`] applies to columns.
///
/// The worksheet dimension also counts cells that carry only a font or number
/// format. Excel does not print those rows: the workbook attached to issue
/// #2472 declares `A1:Y1061` but paints nothing below row 111, and Excel for
/// Mac 16.115 ends its export at row 111 whether gridlines print or not, and
/// with row and column headings printed too. Reading the dimension printed
/// 950 blank rows as dozens of blank pages (issue #2475).
///
/// A formula counts even when its cached result is empty: Excel's export of a
/// 400-row `=IF(A1="","",A1)` column over five values prints all 400 rows.
fn inferred_printed_max_row(
    sheet: &umya_spreadsheet::Worksheet,
    theme: Option<&umya_spreadsheet::structs::drawing::Theme>,
    table_styles: &[crate::parser::xlsx::tables::TableStyleRange],
    cond_fmt_overrides: &HashMap<(u32, u32), crate::parser::cond_fmt::CondFmtOverride>,
) -> u32 {
    let cell_max: u32 = sheet
        .get_cell_collection()
        .iter()
        .filter(|cell| cell_claims_a_printed_row(cell, theme))
        .map(|cell| *cell.get_coordinate().get_row_num())
        .max()
        .unwrap_or(0);
    let table_max: u32 = table_styles
        .iter()
        .filter_map(|style| style.painted_end_row())
        .max()
        .unwrap_or(0);
    let conditional_max: u32 = cond_fmt_overrides
        .iter()
        .filter(|(_, ovr)| {
            ovr.background.is_some() || ovr.data_bar.is_some() || ovr.icon_text.is_some()
        })
        .map(|(&(_, row), _)| row)
        .max()
        .unwrap_or(0);

    cell_max.max(table_max).max(conditional_max)
}

/// The cell test of [`inferred_printed_max_row`].
fn cell_claims_a_printed_row(
    cell: &umya_spreadsheet::Cell,
    theme: Option<&umya_spreadsheet::structs::drawing::Theme>,
) -> bool {
    !cell.get_cell_value().get_raw_value().is_empty()
        || cell.get_cell_value().is_formula()
        || extract_cell_background(cell, theme).is_some()
        || extract_cell_borders(cell, theme).is_some()
}

/// Whether anything that claims a printed row or column lies outside the
/// hidden tracks.
///
/// Excel gives a sheet no page when nothing does, even if blank rows or
/// columns before the hidden data show. A formula with an empty result, or a
/// merge reaching out of a hidden row, is enough to print the sheet (Excel for
/// Mac 16.118 exports).
fn any_printed_cell_shows(
    sheet: &umya_spreadsheet::Worksheet,
    theme: Option<&umya_spreadsheet::structs::drawing::Theme>,
    table_styles: &[crate::parser::xlsx::tables::TableStyleRange],
    cond_fmt_overrides: &HashMap<(u32, u32), crate::parser::cond_fmt::CondFmtOverride>,
    sparklines: &HashMap<(u32, u32), crate::ir::SparklineInfo>,
    merge_tops: &HashMap<(u32, u32), MergeInfo>,
    hidden: &HiddenTracks,
) -> bool {
    let shows_column = |col: u32| !hidden.columns.contains(&col);
    let shows_row = |row: u32| !hidden.rows.contains(&row);
    let shows = |(col, row): (u32, u32)| shows_column(col) && shows_row(row);
    hidden.is_empty()
        || sheet.get_cell_collection().iter().any(|cell| {
            let coordinate = cell.get_coordinate();
            let (col, row) = (*coordinate.get_col_num(), *coordinate.get_row_num());
            let is_shown: bool = match merge_tops.get(&(col, row)) {
                Some(merge) => {
                    (col..col + merge.col_span).any(shows_column)
                        && (row..row + merge.row_span).any(shows_row)
                }
                None => shows((col, row)),
            };
            is_shown && cell_claims_a_printed_row(cell, theme)
        })
        || table_styles
            .iter()
            .any(|style| style.paints_where(shows_column, shows_row))
        || cond_fmt_overrides.iter().any(|(&at, ovr)| {
            shows(at)
                && (ovr.background.is_some() || ovr.data_bar.is_some() || ovr.icon_text.is_some())
        })
        || sparklines.keys().any(|&at| shows(at))
}

/// The last printed column once unwrapped text overflow is honoured.
///
/// Excel extends a sheet's printed range past its used range to every column
/// that a cell's overflowing text visibly reaches (issue #718). Probe-measured
/// on `NumberFormatTests.xlsx` (Tests sheet): deleting the trailing styled
/// `<col>` run, the row-level `customFormat`, the frozen pane, the `A1:XFD1`
/// selection, and the `pageSetup` element each left the printed edge at
/// column E, while deleting the rows whose D-column text paints past the used
/// range pulled it back to column D — and lengthening that text made the
/// native export print further trailing columns, adding horizontal spill
/// pages. The bound is the overflow's reach: not one column, not the page
/// width, and not the extent of any formatting.
///
/// Mirrors `compute_spill_width`'s spill conditions: only an unwrapped,
/// general- or left-aligned text cell whose row holds nothing between it and
/// the used-range edge paints past that edge.
#[allow(clippy::too_many_arguments)]
fn spill_reach_max_col(
    sheet: &umya_spreadsheet::Worksheet,
    max_col: u32,
    normal_font: Option<&NormalFont>,
    theme: Option<&umya_spreadsheet::structs::drawing::Theme>,
    merge_tops: &HashMap<(u32, u32), MergeInfo>,
    merge_skips: &HashSet<(u32, u32)>,
    unit_pt: f64,
    default_width_pt: f64,
    hidden: &HiddenTracks,
) -> u32 {
    let column_width_pt = |col: u32| -> f64 {
        if hidden.columns.contains(&col) {
            return 0.0;
        }
        sheet
            .get_column_dimension_by_number(&col)
            .map(|c| column_width_to_pt(*c.get_width(), unit_pt))
            .unwrap_or(default_width_pt)
    };

    // Only a row's last value-bearing cell can paint past the used range —
    // any populated cell to its right would block the spill first.
    let mut last_populated_by_row: HashMap<u32, (u32, &umya_spreadsheet::Cell)> = HashMap::new();
    for cell in sheet.get_cell_collection() {
        if cell.get_cell_value().get_raw_value().is_empty() {
            continue;
        }
        let col: u32 = *cell.get_coordinate().get_col_num();
        let row: u32 = *cell.get_coordinate().get_row_num();
        // A cell left out prints nothing to spill, and blocks no spill from
        // its left (issue #2527).
        if hidden.rows.contains(&row) || hidden.columns.contains(&col) {
            continue;
        }
        let entry = last_populated_by_row.entry(row).or_insert((col, cell));
        if col >= entry.0 {
            *entry = (col, cell);
        }
    }

    let mut extended_max_col: u32 = max_col;
    for (&row, &(col, cell)) in &last_populated_by_row {
        // A merged cell clips at the merge edge instead of spilling.
        if merge_tops.contains_key(&(col, row)) || merge_skips.contains(&(col, row)) {
            continue;
        }
        let text: String = formatted_cell_value(cell);
        if text.is_empty() || text.contains('\n') {
            continue;
        }
        let has_wrap_text: bool = cell
            .get_style()
            .get_alignment()
            .map(|alignment| *alignment.get_wrap_text())
            .unwrap_or(false);
        if has_wrap_text {
            continue;
        }
        // The same alignment resolution the cell loop applies: explicit
        // horizontal alignment, else RTL text prints right-aligned, else
        // numbers print right-aligned — and only general/left spills right.
        let alignment: Option<crate::ir::Alignment> = extract_cell_alignment(cell)
            .0
            .or_else(|| {
                text.chars()
                    .find_map(strong_direction)
                    .filter(|is_rtl| *is_rtl)
                    .map(|_| crate::ir::Alignment::Right)
            })
            .or_else(|| cell.get_value_number().map(|_| crate::ir::Alignment::Right));
        if !matches!(alignment, None | Some(crate::ir::Alignment::Left)) {
            continue;
        }
        // A merged range between the cell and the used-range edge blocks the
        // spill; value-bearing cells cannot occur there by construction.
        if ((col + 1)..=max_col)
            .any(|c| merge_tops.contains_key(&(c, row)) || merge_skips.contains(&(c, row)))
        {
            continue;
        }

        let style: TextStyle = extract_cell_text_style(cell, normal_font, theme);
        let estimate: f64 = estimate_line_width_pt(
            &text,
            style.font_family.as_deref(),
            style.font_size.unwrap_or(11.0),
        );
        let own_width: f64 = column_width_pt(col);
        let cell_padding: Insets = styled_cell_padding(&style, normal_font);
        let horizontal_inset: f64 = cell_padding.left + cell_padding.right;
        if estimate <= own_width - horizontal_inset {
            continue;
        }
        // The width the line needs, as `compute_spill_width` prices it; walk
        // whole trailing columns until the text's reach is covered. Hidden
        // columns cover nothing and are stepped over, so a sheet hiding
        // everything to its right does not grow to the last column.
        let needed_width: f64 = estimate + 4.0;
        let mut covered_width: f64 = (col..=max_col).map(column_width_pt).sum();
        let mut reach_col: u32 = max_col;
        while needed_width > covered_width
            && let Some(next_col) = hidden.next_shown_column(reach_col)
        {
            reach_col = next_col;
            covered_width += column_width_pt(reach_col);
        }
        extended_max_col = extended_max_col.max(reach_col);
    }
    extended_max_col
}

/// Prepare the shared context for processing a sheet (dimensions, merges, styles, etc.).
/// Returns (SheetContext, row_start, row_end) or None if the sheet has nothing
/// to print: no used cell or, without a print area or drawings to keep its
/// page, none outside hidden rows and columns.
#[allow(clippy::too_many_arguments)]
pub(super) fn prepare_sheet_context(
    sheet: &umya_spreadsheet::Worksheet,
    normal_font: Option<&NormalFont>,
    raw_cond_fmt_hints: Option<&super::cond_fmt_raw::RawCondFmtHints>,
    defined_names: &HashMap<String, String>,
    table_styles: Vec<crate::parser::xlsx::tables::TableStyleRange>,
    theme: Option<&umya_spreadsheet::structs::drawing::Theme>,
    cell_indents: Option<&super::indent::CellIndentLevels>,
    row_boundary_points: Option<&super::row_boundaries::RowBoundaryPoints>,
    sparklines: Option<&HashMap<(u32, u32), crate::ir::SparklineInfo>>,
    indexed_colors: Option<&[Option<Color>]>,
    has_sheet_format_properties: bool,
    has_drawings: bool,
    hidden: HiddenTracks,
) -> Option<(SheetContext, u32, u32)> {
    let (worksheet_max_col, mut max_row) = sheet.get_highest_column_and_row();
    let sparklines = sparklines.cloned().unwrap_or_default();
    let sparkline_max_col = sparklines.keys().map(|(col, _)| *col).max().unwrap_or(0);
    let sparkline_max_row = sparklines.keys().map(|(_, row)| *row).max().unwrap_or(0);
    max_row = max_row.max(sparkline_max_row);
    if (worksheet_max_col == 0 && sparkline_max_col == 0) || max_row == 0 {
        return None;
    }

    let print_area = find_print_area(sheet);
    let cond_fmt_overrides =
        build_cond_fmt_overrides(sheet, raw_cond_fmt_hints, defined_names, theme);
    let mut max_col: u32 = if print_area.is_some() {
        worksheet_max_col
    } else {
        inferred_printed_max_col(sheet, theme, &table_styles, &cond_fmt_overrides)
    }
    .max(sparkline_max_col);
    if max_col == 0 && print_area.is_none() {
        return None;
    }
    // A drawing can hang over rows below the last inked cell, and its extent
    // is only known once the grid is measured, so a sheet with drawings keeps
    // the dimension's rows. TODO(#2479): bound those rows by the drawings'
    // bottom edge as well.
    if print_area.is_none() && !has_drawings {
        max_row = inferred_printed_max_row(sheet, theme, &table_styles, &cond_fmt_overrides)
            .max(sparkline_max_row);
    }

    // Expand grid to include the extent of all merged ranges
    for range in sheet.get_merge_cells() {
        if let Some(c) = range.get_coordinate_end_col() {
            max_col = max_col.max(*c.get_num());
        }
        if let Some(r) = range.get_coordinate_end_row() {
            max_row = max_row.max(*r.get_num());
        }
    }

    let unit_pt: f64 = resolve_column_unit_pt(sheet, normal_font);
    let default_width_pt: f64 = default_column_width_pt(
        declared_default_column_width(sheet),
        base_column_width_chars(
            declared_base_column_width(sheet),
            has_sheet_format_properties,
        ),
        unit_pt,
    );
    let cell_indents: super::indent::CellIndentLevels = cell_indents.cloned().unwrap_or_default();
    let row_boundary_points: super::row_boundaries::RowBoundaryPoints =
        row_boundary_points.cloned().unwrap_or_default();
    let indent_unit_pt: f64 = resolve_indent_unit_pt(normal_font);
    let (merge_tops, merge_skips) = build_merge_maps(sheet);

    // A print area prints even when all of it is hidden, as a blank page, and
    // drawings can hang over blank rows and columns that show. Any other sheet
    // with nothing to show gets no page.
    if print_area.is_none()
        && !has_drawings
        && !any_printed_cell_shows(
            sheet,
            theme,
            &table_styles,
            &cond_fmt_overrides,
            &sparklines,
            &merge_tops,
            &hidden,
        )
    {
        return None;
    }

    // Check for print area — limit to that range if defined. Without one,
    // the printed range grows past the used range to the columns that
    // unwrapped text overflow visibly reaches, as Excel prints them
    // (issue #718). An explicit print area is exact and never grows.
    let (col_start, col_end, row_start, row_end) = if let Some(pa) = print_area {
        (pa.start_col, pa.end_col, pa.start_row, pa.end_row)
    } else {
        let max_col: u32 = spill_reach_max_col(
            sheet,
            max_col,
            normal_font,
            theme,
            &merge_tops,
            &merge_skips,
            unit_pt,
            default_width_pt,
            &hidden,
        );
        (1, max_col, 1, max_row)
    };

    let column_widths: Vec<f64> = (col_start..=col_end)
        .map(|col| {
            if hidden.columns.contains(&col) {
                return 0.0;
            }
            sheet
                .get_column_dimension_by_number(&col)
                .map(|c| column_width_to_pt(*c.get_width(), unit_pt))
                .unwrap_or(default_width_pt)
        })
        .collect();
    let num_cols = (col_end - col_start + 1) as usize;

    Some((
        SheetContext {
            col_start,
            col_end,
            num_cols,
            column_widths,
            default_column_width_pt: default_width_pt,
            column_unit_pt: unit_pt,
            merge_tops,
            merge_skips,
            cond_fmt_overrides,
            sparklines,
            normal_font: normal_font.cloned(),
            table_styles,
            theme: theme.cloned(),
            indexed_colors: indexed_colors.map(|colors| colors.to_vec()),
            cell_indents,
            row_boundary_points,
            indent_unit_pt,
            hidden,
        },
        row_start,
        row_end,
    ))
}

#[cfg(test)]
mod number_format_tests {
    use super::{
        literal_zero_section_text, number_format_text_color, number_format_text_color_with_palette,
        numeric_overflow_replacement, right_aligned_number_format_reserve_glyphs,
    };
    use crate::ir::{Color, Insets, TextStyle};

    /// A colour name only counts as a control where Excel reads one: outside
    /// quotes and not consumed as an escape or skip-width argument. The
    /// built-in currency formats put a locale control ahead of the colour, so
    /// the scan must keep looking past a bracket it does not recognise
    /// (issue #1776).
    #[test]
    fn a_colour_control_is_read_only_where_excel_reads_one() {
        let red = Some(Color::new(255, 0, 0));
        // The reported built-in format 8, and `picture.xlsx`'s locale-prefixed
        // negative section.
        assert_eq!(
            number_format_text_color(r##""$"#,##0.00_);[Red]\("$"#,##0.00\)"##, -123.0),
            red
        );
        assert_eq!(
            number_format_text_color("[$$-409]#,##0.00;[$$-409][Red]-#,##0.00", -123.0),
            red
        );
        // The same formats leave a positive value on the cell's own ink.
        assert_eq!(
            number_format_text_color(r##""$"#,##0.00_);[Red]\("$"#,##0.00\)"##, 123.0),
            None
        );
        // A quoted name is literal text, and an escaped bracket is a literal
        // bracket, so neither names a colour.
        assert_eq!(
            number_format_text_color(r#"0.00;"[Red]"0.00"#, -123.0),
            None
        );
        assert_eq!(number_format_text_color(r"0.00;\[Red\]0.00", -123.0), None);
        // A skip-width argument consumes the character after it, so the
        // bracket it swallows opens no control.
        assert_eq!(number_format_text_color("0.00;_[Red]0.00", -123.0), None);
        // A conditional format stays on the cell's own ink: the section a
        // predicate selects is not resolved here.
        assert_eq!(
            number_format_text_color("[>100][Red]0.00;0.00", -123.0),
            None
        );
    }

    #[test]
    fn indexed_colour_controls_use_custom_or_default_palette_entries() {
        assert_eq!(
            number_format_text_color("[Color3]0.00", -123.0),
            Some(Color::new(255, 0, 0))
        );
        assert_eq!(
            number_format_text_color("[color 10]0.00", 123.0),
            Some(Color::new(0, 128, 0))
        );
        assert_eq!(
            number_format_text_color("[Color0]0.00", 123.0),
            None,
            "Excel's indexed color controls begin at 1"
        );
        assert_eq!(
            number_format_text_color("[Color57]0.00", 123.0),
            None,
            "Excel's indexed color controls end at 56"
        );

        let mut custom_palette: Vec<Option<Color>> = vec![None; 64];
        custom_palette[10] = Some(Color::new(18, 52, 86));
        assert_eq!(
            number_format_text_color_with_palette("[Color3]0.00", -123.0, Some(&custom_palette),),
            Some(Color::new(18, 52, 86))
        );
        custom_palette[10] = None;
        assert_eq!(
            number_format_text_color_with_palette("[Color3]0.00", -123.0, Some(&custom_palette),),
            None,
            "a present custom table does not silently fall back to defaults"
        );
        assert_eq!(
            number_format_text_color_with_palette(
                r#""[Color3]"0.00"#,
                -123.0,
                Some(&custom_palette),
            ),
            None,
            "quoted bracket text is not a palette control"
        );
    }

    fn issue_1263_style() -> TextStyle {
        TextStyle {
            font_family: Some("Trebuchet MS".to_string()),
            font_size: Some(10.0),
            bold: Some(true),
            ..Default::default()
        }
    }

    fn issue_1263_padding() -> Insets {
        Insets {
            top: 0.0,
            right: 2.0,
            bottom: 0.0,
            left: 3.0,
        }
    }

    #[test]
    fn fixed_numeric_overflow_matches_excel_width_boundaries() {
        let style = issue_1263_style();
        let padding = issue_1263_padding();
        let format = "#,##0_);[Red](#,##0)";

        assert_eq!(
            numeric_overflow_replacement(
                "9,999", 9_999.0, format, &style, None, 40.0, padding, 0.0,
            ),
            None,
        );
        assert_eq!(
            numeric_overflow_replacement(
                "10,000", 10_000.0, format, &style, None, 40.0, padding, 0.0,
            ),
            Some("#####".to_string()),
        );
        assert_eq!(
            numeric_overflow_replacement(
                "19,150", 19_150.0, format, &style, None, 40.0, padding, 0.0,
            ),
            Some("#####".to_string()),
        );
        assert_eq!(
            numeric_overflow_replacement(
                "19,150", 19_150.0, format, &style, None, 42.0, padding, 0.0,
            ),
            Some("######".to_string()),
        );
        assert_eq!(
            numeric_overflow_replacement(
                "19,150", 19_150.0, format, &style, None, 43.0, padding, 0.0,
            ),
            None,
        );
    }

    #[test]
    fn decodes_all_escaped_whitespace_from_the_zero_section() {
        assert_eq!(
            literal_zero_section_text(r"#,##0_);[Red]\(#,##0\);\-\ \ "),
            Some("-  ".to_string())
        );
    }

    #[test]
    fn supports_quoted_and_empty_zero_sections() {
        assert_eq!(
            literal_zero_section_text(r#""TRUE";"TRUE";"FALSE""#),
            Some("FALSE".to_string())
        );
        assert_eq!(literal_zero_section_text("0;-0;"), Some(String::new()));
    }

    #[test]
    fn leaves_value_dependent_and_non_zero_specific_formats_to_umya() {
        assert_eq!(literal_zero_section_text("#,##0.00"), None);
        assert_eq!(literal_zero_section_text("0;-0;0"), None);
        assert_eq!(
            literal_zero_section_text(r#"0;[Red]-0;"unterminated"#),
            None
        );
        assert_eq!(
            literal_zero_section_text(r#"[=0]"zero";[>0]"positive";"negative""#),
            None
        );
        assert_eq!(literal_zero_section_text(r#"0;-0;[h]" hours""#), None);
    }

    /// Issue #1631: a `_)` positive section reserves the closing parenthesis
    /// its paired negative section prints, without painting one itself.
    #[test]
    fn a_padded_positive_section_reserves_its_hidden_glyph() {
        assert_eq!(
            right_aligned_number_format_reserve_glyphs("#,##0_);[Red](#,##0)", 1_225.0),
            Some(")".to_string()),
        );
    }

    /// The reserved glyph is whatever character follows the `_`, not always
    /// `)` — a `_-` control reserves a hyphen-minus.
    #[test]
    fn the_reserved_glyph_follows_whichever_character_the_section_names() {
        assert_eq!(
            right_aligned_number_format_reserve_glyphs("#,##0_-;[Red](#,##0)", 1_225.0),
            Some("-".to_string()),
        );
    }

    /// A section with no underscore control reserves nothing: the built-in
    /// 38 format's own negative and zero sections already print every glyph
    /// they need (the parenthesised negative, the escaped literal dash), so
    /// they must not also carry the positive section's reserve.
    #[test]
    fn a_section_without_underscore_padding_reserves_nothing() {
        let format = r"#,##0_);[Red]\(#,##0\);\-\ \ ";
        assert_eq!(
            right_aligned_number_format_reserve_glyphs(format, -771.0),
            None,
            "the parenthesised negative section already prints its own )",
        );
        assert_eq!(
            right_aligned_number_format_reserve_glyphs(format, 0.0),
            None,
            "the escaped literal zero section prints every glyph it needs",
        );
        assert_eq!(
            right_aligned_number_format_reserve_glyphs("#,##0", 1_225.0),
            None,
        );
    }

    /// A `*` fill control repeats a character to stretch across the column;
    /// it is not a hidden-glyph reserve and must not be conflated with `_`.
    #[test]
    fn an_asterisk_fill_control_reserves_nothing() {
        assert_eq!(
            right_aligned_number_format_reserve_glyphs("#,##0*x", 1_225.0),
            None,
        );
    }
}
