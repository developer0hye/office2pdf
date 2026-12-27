//! Families a document names in another way than the font book does.

use super::*;
use crate::render::font_context::resolve_font_search_context_from_fonts;
use crate::render::font_context::test_faces::noto_serif_stating_names;
use typst::foundations::Bytes;
use typst::text::Font;

const REGULAR: u16 = 400;
const LIGHT: u16 = 300;
const ASCENDER: i16 = 1069;
const TALL_ASCENDER: i16 = 1500;
const KANJI: &str = "国語";

fn face(names: &[&str], weight_class: u16, ascender: i16) -> Font {
    Font::new(
        Bytes::new(noto_serif_stating_names(names, weight_class, ascender)),
        0,
    )
    .expect("the renamed face parses")
}

/// A host with Yu Mincho in two weights, a font whose first name is a Chinese
/// one, and two faces that stand in for a missing Chinese font.
fn host() -> FontSearchContext {
    resolve_font_search_context_from_fonts(&[
        face(&["Yu Mincho", "游明朝"], REGULAR, ASCENDER),
        face(&["Yu Mincho Light", "游明朝 Light"], LIGHT, TALL_ASCENDER),
        face(&["微軟正黑體", "Microsoft JhengHei"], REGULAR, ASCENDER),
        face(&["SimSun", "宋体"], REGULAR, ASCENDER),
        face(&["Microsoft YaHei"], REGULAR, ASCENDER),
    ])
}

/// The families of `text` in `family`, in the order Typst tries them.
fn chain(family: &str, text: &str) -> Vec<String> {
    with_font_search_context(Some(&host()), || family_chain_for_text(family, None, text))
        .into_iter()
        .map(|family| family.name)
        .collect()
}

/// The first family of the chain that the host has.
fn first_installed(family: &str, text: &str) -> Option<String> {
    let host: FontSearchContext = host();
    chain(family, text)
        .into_iter()
        .find(|candidate| host.has_family(candidate))
}

/// Word 16 for Mac draws every one of these in the font that states the name,
/// kanji and Latin letters alike (issue #2301).
#[test]
fn a_family_is_found_by_each_name_its_font_states() {
    for text in [KANJI, "かな", "Latin"] {
        for (requested, family) in [
            ("Yu Mincho", "Yu Mincho"),
            ("游明朝", "Yu Mincho"),
            ("宋体", "SimSun"),
            ("微軟正黑體", "微軟正黑體"),
            ("Microsoft JhengHei", "微軟正黑體"),
            ("microsoft jhenghei", "微軟正黑體"),
        ] {
            assert_eq!(
                first_installed(requested, text).as_deref(),
                Some(family),
                "{text} in {requested}"
            );
        }
    }
}

/// The faces of the script stood ahead of the family a light member is filed
/// under, so kanji in `Yu Mincho Light` came out in SimSun (issue #2926).
#[test]
fn a_weight_member_comes_before_the_faces_of_the_script() {
    for requested in ["Yu Mincho Light", "游明朝 Light"] {
        assert_eq!(
            first_installed(requested, KANJI).as_deref(),
            Some("Yu Mincho"),
            "{requested}"
        );
        assert_eq!(
            weight_stated_by_family_name(requested),
            Some(FontWeight::LIGHT),
            "{requested}"
        );
    }
    // The host has no bold face of this family, so the script's faces lead.
    assert_eq!(
        first_installed("Yu Mincho Black", KANJI).as_deref(),
        Some("SimSun")
    );
}

#[test]
fn a_family_found_by_another_name_counts_as_installed() {
    with_font_search_context(Some(&host()), || {
        for family in ["游明朝", "游明朝 Light", "Microsoft JhengHei"] {
            assert!(is_primary_font_available(family), "{family}");
        }
        for family in ["游明朝 Black", "游ゴシック", "Missing Sans"] {
            assert!(!is_primary_font_available(family), "{family}");
        }
    });
    let host: FontSearchContext = host();
    for family in ["游明朝", "游明朝 Light", "Microsoft JhengHei"] {
        assert_eq!(
            resolve_available_fallback(family, TextScript::Latin, &host),
            None,
            "{family}"
        );
    }
    assert_eq!(
        resolve_available_fallback("Missing Sans", TextScript::Chinese, &host).as_deref(),
        Some(".notdef"),
        "Noto Serif has no kanji, whatever name it states"
    );
}

/// The East Asian slot of a run takes the same way, also for Latin text when
/// the Latin slot names a missing font.
#[test]
fn the_east_asian_slot_of_a_run_is_found_by_its_localized_name() {
    let host: FontSearchContext = host();
    let first_installed = |text: &str| {
        with_font_search_context(Some(&host), || {
            family_chain_for_text("Missing Serif", Some("游明朝"), text)
                .into_iter()
                .map(|family| family.name)
                .find(|family| host.has_family(family))
        })
    };
    assert_eq!(first_installed(KANJI).as_deref(), Some("Yu Mincho"));
    assert_eq!(first_installed("Latin").as_deref(), Some("Yu Mincho"));
}

/// Word draws the face that the font table names for a missing font, also under
/// a localized name and for kanji.
#[test]
fn the_alternate_name_of_a_missing_font_can_be_a_localized_one() {
    let styles = StyleSheet {
        word_compatibility_mode: Some(crate::ir::WordCompatibilityMode::Word2013OrLater),
        alternate_font_names: [("楷体_gb2312".to_string(), "游明朝".to_string())].into(),
        ..StyleSheet::default()
    };
    with_document_fonts(Application::Word, &styles, || {
        assert_eq!(
            first_installed("楷体_GB2312", KANJI).as_deref(),
            Some("Yu Mincho")
        );
        assert_eq!(
            first_installed("楷体", KANJI).as_deref(),
            Some("Microsoft YaHei"),
            "the font table says nothing of this one"
        );
    });
}

/// A host without the font still has to choose between a serif and a sans face.
#[test]
fn a_localized_name_finds_the_substitutes_of_a_font_that_is_not_installed() {
    for (localized, english) in [
        ("ＭＳ 明朝", "MS Mincho"),
        ("ＭＳ Ｐ明朝", "MS PMincho"),
        ("ＭＳ ゴシック", "MS Gothic"),
        ("ＭＳ Ｐゴシック", "MS PGothic"),
        ("游明朝", "Yu Mincho"),
        ("游ゴシック", "Yu Gothic"),
        ("맑은 고딕", "Malgun Gothic"),
        ("Ｐｒｅｔｅｎｄａｒｄ　Ｖａｒｉａｂｌｅ", "Pretendard"),
    ] {
        assert!(substitutes(localized).is_some(), "{localized}");
        assert_eq!(substitutes(localized), substitutes(english), "{localized}");
        assert_eq!(
            family_is_serif(localized),
            family_is_serif(english),
            "{localized}"
        );
    }
    assert!(family_is_serif("ＭＳ 明朝"));
    assert!(!family_is_serif("ＭＳ ゴシック"));
}

#[cfg(not(target_arch = "wasm32"))]
mod on_this_host {
    use super::*;
    use crate::render::font_context::resolve_font_search_context;
    use crate::render::pdf::font_line_metrics_em;

    /// The same through font files, whose names are read only when a document
    /// asks for a name that the font book does not list.
    #[test]
    fn a_font_file_is_found_by_its_localized_name_and_gives_the_line_height() {
        let unique = std::time::SystemTime::now()
            .duration_since(std::time::UNIX_EPOCH)
            .expect("system time should be valid")
            .as_nanos();
        let directory = std::env::temp_dir().join(format!("office2pdf-issue-2301-{unique}"));
        std::fs::create_dir_all(&directory).expect("the font directory is created");
        for (file, names, ascender) in [
            (
                "regular.ttf",
                ["Office2pdf Probe", "試験明朝"],
                TALL_ASCENDER,
            ),
            (
                "chinese.ttf",
                ["試驗黑體", "Office2pdf Trial"],
                TALL_ASCENDER,
            ),
        ] {
            std::fs::write(
                directory.join(file),
                noto_serif_stating_names(&names, REGULAR, ascender),
            )
            .expect("the font file is written");
        }
        let context = resolve_font_search_context(std::slice::from_ref(&directory));
        let found = with_font_search_context(Some(&context), || {
            [
                ("試験明朝", "Office2pdf Probe"),
                ("Office2pdf Trial", "試驗黑體"),
            ]
            .map(|(requested, family)| {
                (
                    context.family_stating_name(requested),
                    font_line_metrics_em(requested),
                    font_line_metrics_em(family),
                )
            })
        });
        let unknown = context.family_stating_name("試験ゴシック");
        let _ = std::fs::remove_dir_all(&directory);

        for ((family, by_other_name, by_family), expected) in
            found.into_iter().zip(["Office2pdf Probe", "試驗黑體"])
        {
            assert_eq!(family.as_deref(), Some(expected));
            assert!(by_family.is_some(), "{expected}");
            assert_eq!(by_other_name, by_family, "{expected}");
        }
        assert_eq!(unknown, None);
    }
}
