//! The East Asian fonts of the document theme (issue #2935).
//!
//! The expected families follow exports from Word for Mac 16.118.1 with a Korean user interface,
//! except where a test says otherwise.

use super::*;

const NAMESPACE: &str = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

const DOCUMENT_DEFAULTS: &str = r#"<w:rFonts w:asciiTheme="minorHAnsi" w:hAnsiTheme="minorHAnsi" w:eastAsiaTheme="minorEastAsia" w:cstheme="minorBidi"/>"#;

const SCRIPTS: &str = r#"<a:font script="Jpan" typeface="JP {set}"/><a:font script="Hang" typeface="KR {set}"/><a:font script="Hans" typeface="CN {set}"/><a:font script="Hant" typeface="TW {set}"/>"#;

/// A theme whose Latin fonts are `Major` and `Minor`.
fn theme(east_asian: &str, scripts: &str) -> String {
    let set = |element: &str, name: &str| {
        let scripts: String = scripts.replace("{set}", name);
        format!(
            r#"<a:{element}><a:latin typeface="{name}"/><a:ea typeface="{east_asian}"/><a:cs typeface=""/>{scripts}</a:{element}>"#
        )
    };
    format!(
        r#"<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:themeElements><a:fontScheme name="T">{}{}</a:fontScheme></a:themeElements></a:theme>"#,
        set("majorFont", "Major"),
        set("minorFont", "Minor")
    )
}

/// The families for Latin and for East Asian text of the only run of a document with these
/// `w:rPrDefault` contents, `w:style` elements, run properties, settings and theme.
fn families(
    defaults: &str,
    styles: &str,
    run_properties: &str,
    settings: &str,
    theme: &str,
) -> (Option<String>, Option<String>) {
    let document: String = format!(
        r#"<w:document xmlns:w="{NAMESPACE}"><w:body><w:p><w:r><w:rPr>{run_properties}</w:rPr><w:t>漢字 Abc</w:t></w:r></w:p></w:body></w:document>"#
    );
    let styles: String = format!(
        r#"<w:styles xmlns:w="{NAMESPACE}"><w:docDefaults><w:rPrDefault><w:rPr>{defaults}</w:rPr></w:rPrDefault></w:docDefaults>{styles}</w:styles>"#
    );
    let data: Vec<u8> = build_docx_with_styles_xml(&document, &styles);
    let mut zip = zip::ZipWriter::new_append(Cursor::new(data)).unwrap();
    for (name, contents) in [
        (
            "word/settings.xml",
            format!(r#"<w:settings xmlns:w="{NAMESPACE}">{settings}</w:settings>"#),
        ),
        ("word/theme/theme1.xml", theme.to_string()),
    ] {
        zip.start_file(name, zip::write::SimpleFileOptions::default())
            .unwrap();
        std::io::Write::write_all(&mut zip, contents.as_bytes()).unwrap();
    }
    let data: Vec<u8> = zip.finish().unwrap().into_inner();
    let (document, _) = DocxParser.parse(&data, &ConvertOptions::default()).unwrap();
    let Page::Flow(page) = &document.pages[0] else {
        panic!("expected a flow page");
    };
    let Block::Paragraph(paragraph) = &page.content[0] else {
        panic!("expected a paragraph");
    };
    let style: &TextStyle = &paragraph.runs[0].style;
    (
        style.font_family.clone(),
        style.east_asian_font_family.clone(),
    )
}

fn language(tag: &str) -> String {
    format!(r#"<w:themeFontLang w:val="en-US" w:eastAsia="{tag}"/>"#)
}

fn some(latin: &str, east_asian: &str) -> (Option<String>, Option<String>) {
    (Some(latin.to_string()), Some(east_asian.to_string()))
}

#[test]
fn the_theme_language_selects_the_font_of_its_script() {
    for (tag, expected) in [
        ("ja-JP", "JP Minor"),
        ("ja", "JP Minor"),
        ("ko-KR", "KR Minor"),
        ("zh-CN", "CN Minor"),
        ("zh-SG", "CN Minor"),
        ("zh-TW", "TW Minor"),
        ("zh-HK", "TW Minor"),
        ("zh-MO", "TW Minor"),
    ] {
        assert_eq!(
            families(
                DOCUMENT_DEFAULTS,
                "",
                "",
                &language(tag),
                &theme("", SCRIPTS)
            ),
            some("Minor", expected),
            "{tag}"
        );
    }
}

#[test]
fn a_heading_font_comes_from_the_major_set() {
    assert_eq!(
        families(
            DOCUMENT_DEFAULTS,
            "",
            r#"<w:rFonts w:asciiTheme="majorHAnsi" w:hAnsiTheme="majorHAnsi" w:eastAsiaTheme="majorEastAsia"/>"#,
            &language("ja-JP"),
            &theme("", SCRIPTS)
        ),
        some("Major", "JP Major")
    );
}

#[test]
fn latin_letters_of_an_east_asian_slot_take_its_font() {
    assert_eq!(
        families(
            DOCUMENT_DEFAULTS,
            "",
            r#"<w:rFonts w:asciiTheme="majorEastAsia" w:hAnsiTheme="majorEastAsia" w:eastAsiaTheme="majorHAnsi"/>"#,
            &language("zh-CN"),
            &theme("", SCRIPTS)
        ),
        some("CN Major", "Major"),
        "and East Asian text takes the Latin font of a Latin slot"
    );
}

/// Word drew the fonts of its Korean user interface for a stated `a:ea` that was not a Korean font.
/// Taking the stated font there is a choice of the converter.
#[test]
fn the_script_entry_comes_before_the_east_asian_typeface_and_word_s_own_fonts_last() {
    let japanese: String = language("ja-JP");
    let east_asian = |theme: &str| families(DOCUMENT_DEFAULTS, "", "", &japanese, theme).1;
    assert_eq!(
        east_asian(&theme("Stated", SCRIPTS)).as_deref(),
        Some("JP Minor")
    );
    assert_eq!(east_asian(&theme("Stated", "")).as_deref(), Some("Stated"));
    for (tag, expected) in [
        ("ja-JP", "MS Mincho"),
        ("ko-KR", "Batang"),
        ("zh-CN", "SimSun"),
        ("zh-TW", "PMingLiU"),
    ] {
        assert_eq!(
            families(DOCUMENT_DEFAULTS, "", "", &language(tag), &theme("", "")),
            some("Minor", expected),
            "{tag}"
        );
    }
}

/// Word takes the fonts for the language of its user interface where the settings state none, and
/// for `en-US` the ones for a run without an East Asian font. The characters of the text say more.
#[test]
fn without_an_east_asian_language_the_text_decides() {
    for settings in [
        "",
        r#"<w:themeFontLang w:val="ja-JP"/>"#,
        &language("en-US"),
    ] {
        assert_eq!(
            families(DOCUMENT_DEFAULTS, "", "", settings, &theme("", SCRIPTS)),
            (Some("Minor".to_string()), None),
            "{settings}"
        );
    }
}

#[test]
fn a_theme_font_wins_over_a_plain_one_beside_it_but_not_over_one_nearer_to_the_text() {
    let styles: &str = r#"<w:style w:type="character" w:styleId="Theme"><w:name w:val="Theme"/><w:rPr><w:rFonts w:eastAsiaTheme="majorEastAsia"/></w:rPr></w:style><w:style w:type="character" w:styleId="Plain"><w:name w:val="Plain"/><w:rPr><w:rFonts w:eastAsia="Meiryo"/></w:rPr></w:style>"#;
    let east_asian = |run_properties: &str| {
        families(
            DOCUMENT_DEFAULTS,
            styles,
            run_properties,
            &language("ja-JP"),
            &theme("", SCRIPTS),
        )
        .1
    };
    for (run_properties, expected) in [
        (
            r#"<w:rFonts w:eastAsia="Meiryo" w:eastAsiaTheme="minorEastAsia"/>"#,
            "JP Minor",
        ),
        (r#"<w:rStyle w:val="Theme"/>"#, "JP Major"),
        (
            r#"<w:rStyle w:val="Theme"/><w:rFonts w:eastAsia="Meiryo"/>"#,
            "Meiryo",
        ),
        (r#"<w:rStyle w:val="Plain"/>"#, "Meiryo"),
        (
            r#"<w:rStyle w:val="Plain"/><w:rFonts w:eastAsiaTheme="minorEastAsia"/>"#,
            "JP Minor",
        ),
    ] {
        assert_eq!(
            east_asian(run_properties).as_deref(),
            Some(expected),
            "{run_properties}"
        );
    }
}

#[test]
fn a_latin_theme_font_wins_over_a_plain_one_beside_it() {
    for (run_properties, expected) in [
        (
            r#"<w:rFonts w:ascii="Courier New" w:hAnsi="Courier New" w:asciiTheme="majorHAnsi" w:hAnsiTheme="majorHAnsi"/>"#,
            "Major",
        ),
        (
            r#"<w:rFonts w:ascii="Courier New" w:hAnsi="Courier New"/>"#,
            "Courier New",
        ),
        (
            r#"<w:rFonts w:ascii="Courier New" w:hAnsi="Courier New" w:asciiTheme="unknown"/>"#,
            "Courier New",
        ),
    ] {
        assert_eq!(
            families(
                DOCUMENT_DEFAULTS,
                "",
                run_properties,
                &language("ja-JP"),
                &theme("", SCRIPTS)
            )
            .0
            .as_deref(),
            Some(expected),
            "{run_properties}"
        );
    }
}
