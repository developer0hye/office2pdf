use super::*;
use crate::render::pdf::{PlacedGlyphRun, compiled_glyph_runs};

/// The line of `text` before and after the passes over the finished page.
fn line(text: &str) -> [PlacedGlyphRun; 2] {
    let source: String = format!("#set page(width: 400pt)\n#text(size: 10pt)[{text}]");
    [false, true].map(|passes| {
        let mut runs: Vec<PlacedGlyphRun> =
            compiled_glyph_runs(&source, 0, passes).expect("the source compiles");
        assert_eq!(runs.len(), 1, "one line of one font");
        runs.remove(0)
    })
}

#[test]
fn a_no_break_hyphen_is_the_ordinary_hyphen_in_the_page() {
    let [_, expected] = line("non-return 19-45");
    let [before, after] = line("non-\u{2060}return 19-\u{2060}45");
    assert_eq!(before.text, "non-\u{2060}return 19-\u{2060}45");
    assert_eq!(after.text, expected.text);
    assert_eq!(after.advances_pt, expected.advances_pt);
}

#[test]
fn another_word_joiner_stays() {
    let [before, after] = line("a\u{2060}b-\u{2060}c");
    assert_eq!(after.text, "a\u{2060}b-c");
    assert_eq!(
        after.advances_pt.iter().sum::<f64>(),
        before.advances_pt.iter().sum::<f64>()
    );
}

#[test]
fn no_line_ends_at_a_no_break_hyphen() {
    let lines = |hyphen: &str| -> Vec<String> {
        let source: String = format!(
            "#set page(width: 400pt)\n#box(width: 60pt, text(size: 10pt)[several start{hyphen}upwards])"
        );
        compiled_glyph_runs(&source, 0, true)
            .expect("the source compiles")
            .into_iter()
            .map(|run| run.text.trim().to_string())
            .collect()
    };
    assert_eq!(lines("-"), ["several start-", "upwards"]);
    assert_eq!(lines(NO_BREAK_HYPHEN), ["several", "start-upwards"]);
}

#[test]
fn a_glyph_of_a_symbol_font_has_its_number_as_text() {
    let (written, starts) = text_of_word("\u{F0FE}a-\u{2060}\u{F061}\u{F085}", true, |_| false);
    assert_eq!(written, "\u{FE}a-a ");
    assert_eq!(
        starts,
        [(0, 0), (3, 2), (4, 3), (5, 4), (8, 4), (11, 5), (14, 6)]
    );
}

#[test]
fn a_private_character_of_another_font_stays() {
    let (written, _) = text_of_word("\u{F0FE}-\u{2060}", false, |_| false);
    assert_eq!(written, "\u{F0FE}-");
}

#[test]
fn a_soft_hyphen_is_text_only_where_a_line_ends_at_it() {
    let word: String = format!("manu{SOFT_HYPHEN}factur{SOFT_HYPHEN}ing");
    let [_, after] = line(&word);
    assert_eq!(after.text, "manufacturing");
    // Typst gives it no glyph, so at the start of a text the letter after it
    // stands for both.
    let source: String = format!(
        "#set page(width: 400pt)\n#text(size: 10pt)[manu]#text(size: 10pt, fill: red)[{SOFT_HYPHEN}facturing]"
    );
    let runs = compiled_glyph_runs(&source, 0, true).expect("the source compiles");
    let texts: Vec<&str> = runs.iter().map(|run| run.text.as_str()).collect();
    assert_eq!(texts, ["manu", "facturing"]);

    let source: String =
        format!("#set page(width: 400pt)\n#box(width: 60pt, text(size: 10pt)[several {word}])");
    let text: String = compiled_glyph_runs(&source, 0, true)
        .expect("the source compiles")
        .into_iter()
        .map(|run| run.text)
        .collect();
    assert_eq!(text, "several manu-facturing");
}
