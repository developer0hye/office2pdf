//! Numeral and bullet primitives shared by parsed prefixes and rendered list markers.

/// The largest number that is written in letters, Roman numerals or symbols, which take more
/// room the larger it is. A file can state any first number, and one near the end of `u32`
/// would take megabytes for each mark. Larger numbers are decimal.
pub(crate) const LARGEST_SPELLED_NUMBER: u32 = 32_767;

/// Word repeats the selected letter after each 26-item cycle: Z, AA, BB.
pub(crate) fn format_word_alphabetic_counter(number: u32, is_uppercase: bool) -> String {
    if number == 0 {
        return String::new();
    }
    if number > LARGEST_SPELLED_NUMBER {
        return number.to_string();
    }
    let base: u8 = if is_uppercase { b'A' } else { b'a' };
    let letter: char = (base + ((number - 1) % 26) as u8) as char;
    letter.to_string().repeat(((number - 1) / 26 + 1) as usize)
}

pub(crate) fn format_roman_counter(mut number: u32, is_uppercase: bool) -> String {
    if number > LARGEST_SPELLED_NUMBER {
        return number.to_string();
    }
    const ROMAN_VALUES: &[(u32, &str)] = &[
        (1000, "M"),
        (900, "CM"),
        (500, "D"),
        (400, "CD"),
        (100, "C"),
        (90, "XC"),
        (50, "L"),
        (40, "XL"),
        (10, "X"),
        (9, "IX"),
        (5, "V"),
        (4, "IV"),
        (1, "I"),
    ];

    let mut result: String = String::new();
    for (value, symbol) in ROMAN_VALUES {
        while number >= *value {
            number -= *value;
            result.push_str(symbol);
        }
    }
    if is_uppercase {
        result
    } else {
        result.to_lowercase()
    }
}

/// A bullet as text any face shows, and whether that text stands in for the glyph of
/// its symbol font, so that `font_family` no longer applies.
pub(crate) fn displayable_bullet(text: &str, font_family: Option<&str>) -> (String, bool) {
    if let Some(mapped) = font_family.and_then(|family| symbol_font_bullet(family, text)) {
        return (mapped.to_string(), true);
    }
    // Symbol-font bullets without their font metadata arrive as Unicode
    // private-use codepoints; map the common Word defaults and fall back to
    // a disc so no tofu box reaches the page.
    if text
        .chars()
        .any(|ch| ('\u{E000}'..='\u{F8FF}').contains(&ch))
    {
        let bullet: &str = match text.chars().next() {
            Some('\u{F0A7}') => "▪",
            Some('\u{F0D8}') => "➢",
            Some('\u{F076}') => "❖",
            _ => "•",
        };
        return (bullet.to_string(), false);
    }
    (text.to_string(), false)
}

fn symbol_font_bullet(font_family: &str, text: &str) -> Option<&'static str> {
    let mut chars = text.chars();
    let bullet: char = chars.next()?;
    if chars.next().is_some() {
        return None;
    }

    let normalized_family: String = font_family
        .chars()
        .filter(|character| !character.is_whitespace() && *character != '-')
        .flat_map(char::to_lowercase)
        .collect();

    match (normalized_family.as_str(), bullet) {
        ("symbol", '\u{F0B7}') => Some("•"),
        ("wingdings", '\u{00D8}') => Some("➢"),
        ("wingdings", '\u{00E8}') => Some("➔"),
        ("wingdings", '\u{00FB}') => Some("✖"),
        ("wingdings", '\u{00FC}') => Some("✔"),
        ("wingdings", '\u{00FD}') => Some("☒"),
        ("wingdings", '\u{00FE}') => Some("☑"),
        _ => None,
    }
}
