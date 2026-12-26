//! The East Asian font of a run beside a Latin font that has East Asian
//! characters too (issue #2928).

use super::*;
use crate::render::font_context::resolve_font_search_context_from_fonts;
use typst::text::Font;

const LATIN_SLOT: &str = "Slot Sans CJK SC";
const EAST_ASIAN_SLOT: &str = "Noto Sans CJK SC";

/// The tracked East Asian face under two names, one for each slot of a run.
fn fonts() -> Vec<Font> {
    let utf16 =
        |name: &str| -> Vec<u8> { name.encode_utf16().flat_map(u16::to_be_bytes).collect() };
    let face: &[u8] = include_bytes!("../../fonts/NotoSansCJKsc-GB2312.otf");
    let (own_name, new_name) = (utf16(EAST_ASIAN_SLOT), utf16(LATIN_SLOT));
    let mut renamed: Vec<u8> = face.to_vec();
    let mut at: usize = 0;
    while let Some(offset) = renamed[at..]
        .windows(own_name.len())
        .position(|bytes| bytes == own_name)
    {
        renamed[at + offset..at + offset + new_name.len()].copy_from_slice(&new_name);
        at += offset + new_name.len();
    }
    let fonts: Vec<Font> = crate::render::pdf::load_fonts_from_bytes([renamed.as_slice(), face]);
    let families: Vec<&str> = fonts
        .iter()
        .map(|font| font.info().family.as_str())
        .collect();
    assert_eq!(families, [LATIN_SLOT, EAST_ASIAN_SLOT]);
    fonts
}

fn with_fonts<T>(operation: impl FnOnce() -> T) -> T {
    let context: FontSearchContext = resolve_font_search_context_from_fonts(&fonts());
    with_font_search_context(Some(&context), operation)
}

/// Word for Mac 16.118 with MS PGothic and MS Mincho in the two slots.
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn each_character_is_drawn_in_the_font_of_its_slot() {
    // Only characters that the tracked face has.
    const TEXT: &str = "a é国の、。「」（！Ａ々 “”‘’… × ①→■※ 日 4";
    let list: String =
        with_fonts(|| font_with_east_asian_fallbacks(LATIN_SLOT, EAST_ASIAN_SLOT, TEXT));
    let source: String = format!("#text(font: {list}, \"{TEXT}\")");
    let runs = crate::render::pdf::compiled_text_runs_with_fonts(&source, 0, &fonts())
        .expect("Typst accepts the font list");
    let drawn_in = |family: &str| -> String {
        runs.iter()
            .filter(|run| run.family == family)
            .flat_map(|run| run.text.chars())
            .filter(|character| !character.is_whitespace())
            .collect()
    };
    assert_eq!(drawn_in(EAST_ASIAN_SLOT), "国の、。「」（！Ａ々日");
    assert_eq!(drawn_in(LATIN_SLOT), "aé“”‘’…×①→■※4");
}

#[test]
fn only_a_latin_font_with_east_asian_characters_is_restricted() {
    let list = |latin: &str, text: &str| -> String {
        with_fonts(|| font_with_east_asian_fallbacks(latin, EAST_ASIAN_SLOT, text))
    };
    let restricted: String = format!("((name: \"{LATIN_SLOT}\", covers: regex(");
    let plain: String = format!("(\"{LATIN_SLOT}\", ");
    assert!(list(LATIN_SLOT, "国 4").starts_with(&restricted));
    assert!(list(LATIN_SLOT, "（4）").starts_with(&restricted));
    assert!(list(LATIN_SLOT, "Pier “4”").starts_with(&plain));
    assert!(list("Missing Sans", "国 4").starts_with("(\"Missing Sans\", "));
    // One font in both slots draws everything.
    let chain: Vec<RunFamily> =
        with_fonts(|| family_chain_for_text(LATIN_SLOT, Some(LATIN_SLOT), "国 4"));
    assert_eq!(chain[0], LATIN_SLOT.into());
}

#[test]
fn a_restricted_family_can_come_back_as_a_fallback() {
    // Malgun Gothic is among the faces for Hangul, whatever slot names it.
    let families: [RunFamily; 4] = [
        RunFamily {
            name: "Malgun Gothic".to_string(),
            skips_east_asian: true,
        },
        "Batang".into(),
        "malgun gothic".into(),
        "Batang".into(),
    ];
    let list: String = join_font_list(&families);
    assert!(list.starts_with("((name: \"Malgun Gothic\", covers: regex(\"[^\\u{1100}"));
    assert!(
        list.ends_with(")), \"Batang\", \"malgun gothic\")"),
        "{list}"
    );
    assert!(join_font_list(&families[..1]).ends_with(")),)"));
}

/// The line height and the slant of a run come from the font that draws it.
#[test]
fn metrics_follow_the_font_that_draws_the_script() {
    with_fonts(|| {
        for (text, family) in [
            ("国", EAST_ASIAN_SLOT),
            ("国 4", EAST_ASIAN_SLOT),
            ("。 ", EAST_ASIAN_SLOT),
            ("（4）", LATIN_SLOT),
            ("Pier 4", LATIN_SLOT),
        ] {
            assert_eq!(
                painted_family_for_text(LATIN_SLOT, Some(EAST_ASIAN_SLOT), text),
                family,
                "{text}"
            );
        }
        let advances = |text: &str| {
            crate::render::pdf::glyph_advances_em_with_typst_fallback(
                &family_chain_for_text(LATIN_SLOT, Some(EAST_ASIAN_SLOT), text),
                false,
                false,
                text,
            )
        };
        assert_eq!(advances("国国"), Some(vec![1.0, 1.0]));
        assert!(advances("Pier").is_some());
        assert_eq!(advances("Pier 国"), None, "two fonts draw this one");
    });
}

#[cfg(not(target_arch = "wasm32"))]
#[test]
fn advances_come_from_the_font_of_each_character() {
    // Typst brings this face, which has no East Asian characters.
    const SERIF: &str = "Libertinus Serif";
    with_fonts(|| {
        let own = |family: &str, text: &str| {
            crate::render::pdf::glyph_advances_em(family, false, text).expect("the face measures")
        };
        let (serif, sans) = (own(SERIF, "Pier"), own(LATIN_SLOT, "Pier"));
        assert_ne!(serif, sans);
        let measured = |latin: &str, east_asian: Option<&str>, text: &str| {
            run_glyph_advances_em(latin, east_asian, false, text)
        };
        let joined = |latin: &[f64]| Some([latin, &[1.0]].concat());
        assert_eq!(
            measured(SERIF, Some(EAST_ASIAN_SLOT), "Pier国"),
            joined(&serif)
        );
        assert_eq!(measured(LATIN_SLOT, Some(SERIF), "Pier国"), joined(&sans));
        assert_eq!(measured(LATIN_SLOT, None, "Pier国"), joined(&sans));
        assert_eq!(measured(SERIF, None, "Pier国"), None);
    });
}
