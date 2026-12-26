//! The fonts whose glyphs are symbols instead of letters.
//!
//! Such a font numbers its glyphs from 0x20 to 0xFF, and Office writes the
//! numbers as the private characters U+F020 to U+F0FF. What they mean depends on
//! the font: U+F0A8 is a check box in Wingdings and a diamond in Symbol. A
//! machine without the font therefore needs [`unicode_character`] to draw them.

use std::ops::RangeInclusive;

/// The private characters that stand for the glyphs of a symbol font.
const SYMBOL_CHARACTERS: RangeInclusive<char> = '\u{F020}'..='\u{F0FF}';

/// The characters of a font in rows of 16, from 0x20 to 0xFF. A space is a glyph
/// without a character of its own, except at 0x20.
type Encoding = [&'static str; 14];

/// Whether `character` stands for a glyph of a symbol font.
pub(crate) fn is_symbol_character(character: char) -> bool {
    SYMBOL_CHARACTERS.contains(&character)
}

/// Whether the glyphs of `font_family` are symbols.
pub(crate) fn is_symbol_font(font_family: &str) -> bool {
    glyph_set(font_family).is_some()
}

/// The private character for the glyph `code` of `font_family`, which a document
/// may state with or without the U+F000. Any other font takes `code` as it is.
pub(crate) fn symbol_character(font_family: &str, code: u32) -> Option<char> {
    if (0x20..=0xFF).contains(&code) && is_symbol_font(font_family) {
        return char::from_u32(0xF000 + code);
    }
    char::from_u32(code).filter(|character| !character.is_control())
}

/// The character that Word for Mac 16.118.1 writes to a PDF for the glyph `symbol`:
/// its number as a code point, or a space for the two that end a line or have no
/// place in a text.
pub(crate) fn number_character(symbol: char) -> char {
    match u32::from(symbol) - 0xF000 {
        0x7F | 0x85 => ' ',
        number => char::from_u32(number).unwrap_or(symbol),
    }
}

/// The character of any text font that looks like the glyph `symbol` of
/// `font_family`.
pub(crate) fn unicode_character(font_family: &str, symbol: char) -> Option<char> {
    if !is_symbol_character(symbol) {
        return None;
    }
    let code: u32 = u32::from(symbol) - 0xF000;
    if code == 0x20 {
        return Some(' ');
    }
    match glyph_set(font_family)? {
        GlyphSet::Encoded(encoding) => encoding
            .get(code as usize / 16 - 2)?
            .chars()
            .nth(code as usize % 16)
            .filter(|character| *character != ' '),
        GlyphSet::Dingbats => dingbat(code),
        GlyphSet::Unlisted => None,
    }
}

enum GlyphSet {
    Encoded(&'static Encoding),
    /// The glyphs of ITC Zapf Dingbats, after which Unicode laid out its block.
    Dingbats,
    /// A symbol font without a list of characters here.
    Unlisted,
}

fn glyph_set(font_family: &str) -> Option<GlyphSet> {
    let name: String = font_family
        .chars()
        .filter(|character| character.is_alphanumeric())
        .flat_map(char::to_lowercase)
        .collect();
    Some(match name.as_str() {
        "symbol" => GlyphSet::Encoded(&SYMBOL),
        "wingdings" => GlyphSet::Encoded(&WINGDINGS),
        "wingdings2" => GlyphSet::Encoded(&WINGDINGS_2),
        "webdings" => GlyphSet::Encoded(&WEBDINGS),
        "monotypesorts" | "zapfdingbats" | "itczapfdingbats" => GlyphSet::Dingbats,
        "wingdings3" | "marlett" | "mtextra" | "bookshelfsymbol7" => GlyphSet::Unlisted,
        _ => return None,
    })
}

/// The character of the Dingbats block for the glyph `code`, or the older one
/// that Unicode did not repeat there.
fn dingbat(code: u32) -> Option<char> {
    let character: u32 = match code {
        0x25 => 0x260E,
        0x2A => 0x261B,
        0x2B => 0x261E,
        0x48 => 0x2605,
        0x6C => 0x25CF,
        0x6E => 0x25A0,
        0x73 => 0x25B2,
        0x74 => 0x25BC,
        0x75 => 0x25C6,
        0x77 => 0x25D7,
        0x21..=0x7E => 0x2701 + code - 0x21,
        0xA8 => 0x2663,
        0xA9 => 0x2666,
        0xAA => 0x2665,
        0xAB => 0x2660,
        0xAC..=0xB5 => 0x2460 + code - 0xAC,
        0xD5 => 0x2192,
        0xD6 => 0x2194,
        0xD7 => 0x2195,
        0xF0 => return None,
        0xA1..=0xFE => 0x2761 + code - 0xA1,
        _ => return None,
    };
    char::from_u32(character)
}

/// Symbol, in the order of the Adobe Symbol encoding.
const SYMBOL: Encoding = [
    " !∀#∃%&∋()∗+,−./",
    "0123456789:;<=>?",
    "≅ΑΒΧΔΕΦΓΗΙϑΚΛΜΝΟ",
    "ΠΘΡΣΤΥςΩΞΨΖ[∴]⊥_",
    "‾αβχδεϕγηιφκλμνο",
    "πθρστυϖωξψζ{|}∼ ",
    "                ",
    "                ",
    "€ϒ′≤⁄∞ƒ♣♦♥♠↔←↑→↓",
    "°±″≥×∝∂•÷≠≡≈…⏐⎯↵",
    "ℵℑℜ℘⊗⊕∅∩∪⊃⊇⊄⊂⊆∈∉",
    "∠∇®©™∏√⋅¬∧∨⇔⇐⇑⇒⇓",
    "◊⟨®©™∑⎛⎜⎝⎡⎢⎣⎧⎨⎩⎪",
    " ⟩∫⌠⎮⌡⎞⎟⎠⎤⎥⎦⎫⎬⎭ ",
];

/// Wingdings.
const WINGDINGS: Encoding = [
    " ✏✂✁    ☎✆✉     ",
    "      ⌛⌨      ✇✍",
    "✍✌   ☜☞☝☟ ☺ ☹ ☠⚐",
    " ✈☼ ❄✝✞ ✠✡☪☯ॐ☸♈♉",
    "♊♋♌♍♎♏♐♑♒♓&&●❍■□",
    "□❑❒◆◆◆❖◆⌧⍓⌘❀✿❝❞ ",
    "⓪①②③④⑤⑥⑦⑧⑨⑩⓿❶❷❸❹",
    "❺❻❼❽❾❿        ·•",
    "▪○○○◉◎❍▪☐ ✦★✶✴✹✵",
    " ⌖✧⌑ ✪✰         ",
    "                ",
    "     ⌫⌦ ➢   ➲  ←",
    "→↑↓↖↗↙↘⬅➔⬆⬇⬉⬈⬋⬊⇦",
    "⇨⇧⇩⬄⇳⬁⬀⬃⬂▭▫✖✔☒☑ ",
];

/// Wingdings 2.
const WINGDINGS_2: Encoding = [
    "      ✂☏✆ □     ",
    "                ",
    "  ☜☞☚☛         ✗",
    "✓☒☑☒☒⊗⊗⊘⊘&&&&   ",
    "         ⓪①②③④⑤⑥",
    "⑦⑧⑨⑩⓿❶❷❸❹❺❻❼❽❾❿ ",
    " ○☽☾ ✝✝         ",
    "     ·•●●○○◉◉⊙⊙·",
    "▪▪■☐▣▣▣▣▣▣▣◆◆◆◆◇",
    "◈◈◈◈   ◆◊◊◖◗  ■◆",
    "⬟⬟⬢⬢  ++++✚✚✚✕✕✕",
    "✕✖✖✖      ✱✱✱✱✱✱",
    "✳✳✳✳✳  ✦✦★★✶✡✴ ✹",
    "✹       ※⁂      ",
];

/// Webdings. Most of its pictures have no character that a text font draws.
const WEBDINGS: Encoding = [
    "                ",
    "   ◀▶▲▼⏪⏩⏮⏭⏸■●  ",
    "                ",
    "         ♥      ",
    " ✔ ☐   ■ ℹ  ✦ ● ",
    "  ✖?    ⊘⊖    ⚡ ",
    "                ",
    "                ",
    "                ",
    "                ",
    "                ",
    "                ",
    "         ♿△     ",
    "                ",
];

#[cfg(test)]
#[path = "symbol_fonts_tests.rs"]
mod tests;
