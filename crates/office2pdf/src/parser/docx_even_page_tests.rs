//! Which header and footer a page shows: the `default`, `even` or `first` one
//! of its section or of the sections before it, compared page by page with Word
//! for Mac 16.118.1 (issues #2914 and #2915).

use super::page_number_tests::{NAMESPACES, PAGE_BREAK, field, page_texts, text};
use super::*;

/// One section of a test document.
#[derive(Clone, Copy)]
struct Section {
    /// Its own stories: `H` or `F` for a header or a footer, then `d`, `e` or
    /// `f` for its type. Each prints the letter of its section, this name and
    /// the page number.
    stories: &'static [&'static str],
    /// The attributes of its `w:pgNumType`.
    numbering: &'static str,
    has_title_page: bool,
    page_count: usize,
}

const ALL: &[&str] = &["Hd", "He", "Hf", "Fd", "Fe", "Ff"];

/// A section that numbers on and has no first page of its own.
const fn section(stories: &'static [&'static str], page_count: usize) -> Section {
    Section {
        stories,
        numbering: "",
        has_title_page: false,
        page_count,
    }
}

const fn title_section(stories: &'static [&'static str], page_count: usize) -> Section {
    Section {
        has_title_page: true,
        ..section(stories, page_count)
    }
}

/// The face of the story lines. A tall story takes room only where its line
/// height is known, which needs Arial or Liberation Sans on the host.
const FACE: &str = r#"<w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/></w:rPr>"#;

fn story_kind(name: &str) -> &'static str {
    if name.starts_with('H') {
        "header"
    } else {
        "footer"
    }
}

/// The document's body pages print `a1`, `a2`, … in the first section, `b1`, …
/// in the second. `story_lines` is the number of lines in each story whose
/// name it maps.
fn document(sections: &[Section], has_even_pages: bool, story_lines: fn(&str) -> usize) -> Vec<u8> {
    const OFFICE: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    let mut body = String::new();
    let mut relationships: String =
        format!(r#"<Relationship Id="settings" Type="{OFFICE}/settings" Target="settings.xml"/>"#);
    let mut overrides = String::new();
    let mut parts: Vec<(String, String)> = Vec::new();
    for (index, section) in sections.iter().enumerate() {
        let letter: char = char::from(b'a' + u8::try_from(index).unwrap());
        let mut references = String::new();
        for name in section.stories {
            let kind: &str = story_kind(name);
            let story_type: &str = match &name[1..] {
                "d" => "default",
                "e" => "even",
                _ => "first",
            };
            let id: String = format!("{letter}{name}").to_uppercase();
            references.push_str(&format!(
                r#"<w:{kind}Reference w:type="{story_type}" r:id="{id}"/>"#
            ));
            relationships.push_str(&format!(
                r#"<Relationship Id="{id}" Type="{OFFICE}/{kind}" Target="{id}.xml"/>"#
            ));
            overrides.push_str(&format!(
                r#"<Override PartName="/word/{id}.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.{kind}+xml"/>"#
            ));
            let tag: &str = if kind == "header" { "hdr" } else { "ftr" };
            let lines: String =
                format!("<w:p><w:r>{FACE}<w:t>+</w:t></w:r></w:p>").repeat(story_lines(name) - 1);
            parts.push((
                format!("word/{id}.xml"),
                format!(
                    "<w:{tag} {NAMESPACES}><w:p><w:r>{FACE}<w:t>{letter}{name}</w:t></w:r>{}</w:p>{lines}</w:{tag}>",
                    field("PAGE")
                ),
            ));
        }
        let numbering: String = if section.numbering.is_empty() {
            String::new()
        } else {
            format!("<w:pgNumType {}/>", section.numbering)
        };
        let title_page: &str = if section.has_title_page {
            "<w:titlePg/>"
        } else {
            ""
        };
        let properties: String = format!(
            r#"<w:sectPr>{references}<w:pgSz w:w="11906" w:h="8000"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="708" w:footer="708" w:gutter="0"/>{numbering}{title_page}</w:sectPr>"#
        );
        body.push_str(
            &(1..=section.page_count)
                .map(|page| text(&format!("{letter}{page}")))
                .collect::<Vec<_>>()
                .join(PAGE_BREAK),
        );
        if index + 1 == sections.len() {
            body.push_str(&properties);
        } else {
            body.push_str(&format!("<w:p><w:pPr>{properties}</w:pPr></w:p>"));
        }
    }
    let setting: &str = if has_even_pages {
        "<w:evenAndOddHeaders/>"
    } else {
        ""
    };
    parts.extend([
        (
            "[Content_Types].xml".to_string(),
            format!(
                r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>{overrides}</Types>"#
            ),
        ),
        (
            "_rels/.rels".to_string(),
            format!(
                r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{OFFICE}/officeDocument" Target="word/document.xml"/></Relationships>"#
            ),
        ),
        (
            "word/_rels/document.xml.rels".to_string(),
            format!(
                r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">{relationships}</Relationships>"#
            ),
        ),
        (
            "word/settings.xml".to_string(),
            format!("<w:settings {NAMESPACES}>{setting}</w:settings>"),
        ),
        (
            "word/document.xml".to_string(),
            format!("<w:document {NAMESPACES}><w:body>{body}</w:body></w:document>"),
        ),
    ]);
    let mut zip = zip::ZipWriter::new(Cursor::new(Vec::new()));
    for (name, content) in &parts {
        zip.start_file(name.as_str(), zip::write::SimpleFileOptions::default())
            .unwrap();
        std::io::Write::write_all(&mut zip, content.as_bytes()).unwrap();
    }
    zip.finish().unwrap().into_inner()
}

#[test]
fn each_page_shows_the_header_and_footer_word_gives_it() {
    let numbered = |numbering: &'static str| Section {
        numbering,
        ..section(ALL, 3)
    };
    let cases: Vec<(&str, bool, Vec<Section>, &[&str])> = vec![
        (
            "even stories",
            true,
            vec![section(ALL, 3)],
            &["aHd1a1aFd1", "aHe2a2aFe2", "aHd3a3aFd3"],
        ),
        (
            "even stories and a title page",
            true,
            vec![title_section(ALL, 3)],
            &["aHf1a1aFf1", "aHe2a2aFe2", "aHd3a3aFd3"],
        ),
        (
            "even stories without the setting",
            false,
            vec![section(ALL, 2)],
            &["aHd1a1aFd1", "aHd2a2aFd2"],
        ),
        (
            "a section links to the even stories before it",
            true,
            vec![section(ALL, 3), section(&[], 2)],
            &[
                "aHd1a1aFd1",
                "aHe2a2aFe2",
                "aHd3a3aFd3",
                "aHe4b1aFe4",
                "aHd5b2aFd5",
            ],
        ),
        (
            "no even story leaves the even pages bare",
            true,
            vec![section(&["Hd", "Fd"], 3), section(&["Hd", "He"], 2)],
            &["aHd1a1aFd1", "a2", "aHd3a3aFd3", "bHe4b1", "bHd5b2aFd5"],
        ),
        (
            "a page is even by its number",
            true,
            vec![numbered(r#"w:start="2""#)],
            &["aHe2a1aFe2", "aHd3a2aFd3", "aHe4a3aFe4"],
        ),
        (
            "page 0 is even",
            true,
            vec![numbered(r#"w:start="0""#)],
            &["aHe0a1aFe0", "aHd1a2aFd1", "aHe2a3aFe2"],
        ),
        (
            "a first story alone",
            false,
            vec![section(&["Hf", "Ff"], 2)],
            &["a1", "a2"],
        ),
        (
            "a first story alone, shown",
            false,
            vec![title_section(&["Hf", "Ff"], 2)],
            &["aHf1a1aFf1", "a2"],
        ),
        (
            "an even story alone",
            true,
            vec![section(&["He", "Fe"], 3)],
            &["a1", "aHe2a2aFe2", "a3"],
        ),
        (
            "an even story alone without the setting",
            false,
            vec![section(&["He", "Fe"], 2)],
            &["a1", "a2"],
        ),
        (
            "a section with only a first story links to the default one",
            true,
            vec![section(&["Hd"], 2), title_section(&["Hf"], 3)],
            &["aHd1a1", "a2", "bHf3b1", "b2", "aHd5b3"],
        ),
    ];
    for (case, has_even_pages, sections, expected) in cases {
        let data: Vec<u8> = document(&sections, has_even_pages, |_| 1);
        assert_eq!(page_texts(&data, expected.len()), expected, "{case}");
    }
}

/// One margin serves the section, so it leaves room for the taller of the two
/// headers and of the two footers.
#[test]
fn the_body_stays_clear_of_a_tall_even_header_and_footer() {
    let margins = |story_lines: fn(&str) -> usize| -> (f64, f64) {
        let data: Vec<u8> = document(&[section(ALL, 2)], true, story_lines);
        let (document, _warnings) = DocxParser
            .parse(&data, &ConvertOptions::default())
            .expect("document parses");
        let source: String = crate::render::typst_gen::generate_typst(&document)
            .expect("codegen succeeds")
            .source;
        let margin = |side: &str| -> f64 {
            let start: usize = source.find(side).expect("page margin") + side.len();
            source[start..]
                .split("pt")
                .next()
                .and_then(|value| value.parse().ok())
                .expect("a margin in points")
        };
        (margin("margin: (top: "), margin(", bottom: "))
    };
    assert_eq!(margins(|_| 1), (72.0, 72.0));
    for story_lines in [
        (|name| if name.ends_with('e') { 6 } else { 1 }) as fn(&str) -> usize,
        |name| if name.ends_with('d') { 6 } else { 1 },
    ] {
        let (top, bottom) = margins(story_lines);
        assert!(top > 100.0 && bottom > 100.0, "{top}pt, {bottom}pt");
    }
}
