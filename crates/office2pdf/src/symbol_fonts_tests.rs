use super::*;

#[test]
fn every_row_of_an_encoding_has_a_character_for_each_glyph() {
    for encoding in [&SYMBOL, &WINGDINGS, &WINGDINGS_2, &WEBDINGS] {
        for row in encoding {
            assert_eq!(row.chars().count(), 16, "{row}");
        }
    }
}

#[test]
fn a_glyph_has_the_meaning_that_its_font_gives_it() {
    for (font, symbol, character) in [
        ("Wingdings", '\u{F0A8}', '☐'),
        ("Wingdings", '\u{F0FE}', '☑'),
        ("Wingdings", '\u{F0E0}', '→'),
        ("Wingdings 2", '\u{F0A3}', '☐'),
        ("Wingdings 2", '\u{F052}', '☑'),
        ("Webdings", '\u{F061}', '✔'),
        ("Symbol", '\u{F0A8}', '♦'),
        ("Symbol", '\u{F061}', 'α'),
        ("Symbol", '\u{F0D6}', '√'),
        ("Symbol", '\u{F0FE}', '⎭'),
        ("Symbol", '\u{F020}', ' '),
        ("Monotype Sorts", '\u{F070}', '❐'),
        ("ZapfDingbats", '\u{F034}', '✔'),
        ("ZapfDingbats", '\u{F0B6}', '❶'),
        ("ZapfDingbats", '\u{F0FE}', '➾'),
    ] {
        assert_eq!(
            unicode_character(font, symbol),
            Some(character),
            "{font} {symbol:?}"
        );
    }
}

#[test]
fn a_glyph_without_a_character_stays_unknown() {
    // Symbol has no glyph 0x94, the window of Wingdings has no character, and
    // Arial is not a symbol font.
    for (font, symbol) in [
        ("Symbol", '\u{F094}'),
        ("Wingdings", '\u{F0FF}'),
        ("Wingdings 3", '\u{F022}'),
        ("Arial", '\u{F0A8}'),
        ("Wingdings", 'a'),
    ] {
        assert_eq!(unicode_character(font, symbol), None, "{font} {symbol:?}");
    }
}

#[test]
fn a_symbol_font_takes_its_codes_with_and_without_the_private_prefix() {
    assert_eq!(symbol_character("Wingdings", 0xA8), Some('\u{F0A8}'));
    assert_eq!(symbol_character("Wingdings", 0xF0A8), Some('\u{F0A8}'));
    assert_eq!(symbol_character("Arial", 0x2022), Some('•'));
    assert_eq!(symbol_character("Arial", 0xA8), Some('¨'));
    assert_eq!(symbol_character("Arial", 0x07), None);
    assert_eq!(symbol_character("Arial", 0xD800), None);
}
