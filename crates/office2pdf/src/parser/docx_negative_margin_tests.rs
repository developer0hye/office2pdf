//! A negative `w:top` or `w:bottom` is a margin of its absolute value that no
//! header or footer moves (issue #2871).

use super::*;

const NAMESPACES: &str = r#"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships""#;

/// `count` paragraphs of one line, "<word>1", "<word>2" and so on.
fn lines(word: &str, count: usize) -> String {
    let fonts = r#"<w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="22"/>"#;
    (1..=count)
        .map(|number| {
            format!(
                r#"<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/><w:rPr>{fonts}</w:rPr></w:pPr><w:r><w:rPr>{fonts}</w:rPr><w:t>{word}{number}</w:t></w:r></w:p>"#
            )
        })
        .collect()
}

/// The stories of a page, each a number of lines: the default header and
/// footer, and with `first` those of the first page.
struct Stories {
    header: usize,
    footer: usize,
    first: Option<(usize, usize)>,
}

/// 130 body lines on Letter pages with these margins, in twips, and stories
/// that start half an inch from the edge.
fn typst_source(top: i32, bottom: i32, stories: &Stories) -> String {
    use std::fmt::Write as _;
    use std::io::Write as _;
    use zip::{ZipWriter, write::SimpleFileOptions};

    let word = "application/vnd.openxmlformats-officedocument.wordprocessingml";
    let relation = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    let (first_header, first_footer) = stories.first.unwrap_or_default();
    let title_page: &str = stories.first.map_or("", |_| "<w:titlePg/>");
    let parts = [
        ("header", "hdr", "default", "head", stories.header),
        ("footer", "ftr", "default", "foot", stories.footer),
        ("header", "hdr", "first", "head", first_header),
        ("footer", "ftr", "first", "foot", first_footer),
    ];
    let mut overrides = String::new();
    let mut relationships = String::new();
    let mut references = String::new();
    let mut files: Vec<(String, String)> = Vec::new();
    for (index, (kind, root, page, text, count)) in parts.into_iter().enumerate() {
        let _ = write!(
            overrides,
            r#"<Override PartName="/word/{kind}{index}.xml" ContentType="{word}.{kind}+xml"/>"#
        );
        let _ = write!(
            relationships,
            r#"<Relationship Id="rId{index}" Type="{relation}/{kind}" Target="{kind}{index}.xml"/>"#
        );
        let _ = write!(
            references,
            r#"<w:{kind}Reference w:type="{page}" r:id="rId{index}"/>"#
        );
        files.push((
            format!("word/{kind}{index}.xml"),
            format!("<w:{root} {NAMESPACES}>{}</w:{root}>", lines(text, count)),
        ));
    }
    files.extend([
        (
            "[Content_Types].xml".to_string(),
            format!(
                r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="{word}.document.main+xml"/>{overrides}</Types>"#
            ),
        ),
        (
            "_rels/.rels".to_string(),
            format!(
                r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{relation}/officeDocument" Target="word/document.xml"/></Relationships>"#
            ),
        ),
        (
            "word/_rels/document.xml.rels".to_string(),
            format!(
                r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">{relationships}</Relationships>"#
            ),
        ),
        (
            "word/document.xml".to_string(),
            format!(
                r#"<w:document {NAMESPACES}><w:body>{}<w:sectPr>{references}<w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="{top}" w:right="1440" w:bottom="{bottom}" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>{title_page}</w:sectPr></w:body></w:document>"#,
                lines("body", 130)
            ),
        ),
    ]);
    let mut zip = ZipWriter::new(Cursor::new(Vec::new()));
    for (name, content) in files {
        zip.start_file(name, SimpleFileOptions::default()).unwrap();
        zip.write_all(content.as_bytes()).unwrap();
    }
    let data: Vec<u8> = zip.finish().unwrap().into_inner();
    let (document, _) = DocxParser.parse(&data, &ConvertOptions::default()).unwrap();
    crate::render::typst_gen::generate_typst(&document)
        .unwrap()
        .source
}

/// The baselines of the lines on a page whose text starts with `word`.
#[cfg(not(target_arch = "wasm32"))]
fn baselines(source: &str, page: usize, word: &str) -> Vec<f64> {
    crate::render::pdf::compiled_text_runs(source, page)
        .unwrap()
        .into_iter()
        .filter(|run| run.text.starts_with(word))
        .map(|run| run.baseline_pt)
        .collect()
}

#[test]
fn a_negative_margin_is_written_as_its_absolute_value() {
    let stories = Stories {
        header: 1,
        footer: 1,
        first: None,
    };
    let source: String = typst_source(-1000, -1440, &stories);
    assert!(source.contains("margin: (top: 50pt, bottom: 72pt,"));
}

/// Native Word: the body keeps its place on the side that is negative, over a
/// header or footer of any height, and the story keeps its own.
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn a_story_does_not_move_the_body_of_a_negative_margin() {
    let short = Stories {
        header: 1,
        footer: 1,
        first: None,
    };
    let plain: String = typst_source(1440, 1440, &short);
    for stories in [
        Stories {
            header: 8,
            footer: 6,
            first: None,
        },
        Stories {
            header: 2,
            footer: 9,
            first: Some((9, 2)),
        },
        Stories {
            header: 9,
            footer: 2,
            first: Some((2, 9)),
        },
    ] {
        let both: String = typst_source(-1440, -1440, &stories);
        let top: String = typst_source(-1440, 1440, &stories);
        let bottom: String = typst_source(1440, -1440, &stories);
        for page in [0, 1] {
            let expected: Vec<f64> = baselines(&plain, page, "body");
            assert_eq!(baselines(&both, page, "body"), expected);
            // The side that is not negative still makes room.
            let top_body: Vec<f64> = baselines(&top, page, "body");
            let bottom_body: Vec<f64> = baselines(&bottom, page, "body");
            assert_eq!(top_body[0], expected[0]);
            assert!(top_body.len() <= expected.len());
            assert!(bottom_body[0] >= expected[0]);
            let end_pt: f64 = bottom_body[bottom_body.len() - 1];
            assert!((expected[expected.len() - 1] - end_pt).abs() < 13.0);

            let (header, footer) = match stories.first {
                Some(first) if page == 0 => first,
                _ => (stories.header, stories.footer),
            };
            let head: Vec<f64> = baselines(&both, page, "head");
            let foot: Vec<f64> = baselines(&both, page, "foot");
            assert_eq!((head.len(), foot.len()), (header, footer));
            assert!((head[0] - baselines(&plain, page, "head")[0]).abs() < 0.1);
            let last_pt: f64 = baselines(&plain, page, "foot")[0];
            assert!(
                (foot[footer - 1] - last_pt).abs() < 0.1,
                "{foot:?} {last_pt}"
            );
        }
    }
}

/// Native Word: a story keeps its distance from the page edge where the
/// margin is smaller than that.
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn a_story_keeps_its_distance_from_the_edge() {
    let stories = Stories {
        header: 2,
        footer: 2,
        first: None,
    };
    let plain: String = typst_source(1440, 1440, &stories);
    let small: String = typst_source(-200, -200, &stories);
    for word in ["head", "foot"] {
        let expected: Vec<f64> = baselines(&plain, 1, word);
        let actual: Vec<f64> = baselines(&small, 1, word);
        assert_eq!(actual.len(), 2);
        for (expected_pt, actual_pt) in expected.iter().zip(&actual) {
            assert!(
                (expected_pt - actual_pt).abs() < 0.1,
                "{word}: {expected:?} {actual:?}"
            );
        }
    }
    let first_pt = |source: &str| baselines(source, 0, "body")[0];
    assert!((first_pt(&plain) - first_pt(&small) - 62.0).abs() < 0.01);
}
