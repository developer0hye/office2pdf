//! A footer taller than the space below the body raises the end of the body
//! (issue #2866).

use super::*;

const LINE_PROPERTIES: &str = r#"<w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="22"/></w:rPr></w:pPr>"#;
const RUN_PROPERTIES: &str =
    r#"<w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="22"/></w:rPr>"#;
const NAMESPACES: &str = r#"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships""#;
const PAGE_HEIGHT_PT: f64 = 792.0;
const FOOTER_DISTANCE_PT: f64 = 36.0;

/// `count` paragraphs of one line, "<word>1", "<word>2" and so on.
fn lines(word: &str, count: usize) -> String {
    (1..=count)
        .map(|number| {
            format!(
                "<w:p>{LINE_PROPERTIES}<w:r>{RUN_PROPERTIES}<w:t>{word}{number}</w:t></w:r></w:p>"
            )
        })
        .collect()
}

/// A Letter document of `body` with an inch above it, `bottom_twips` below
/// it, footers half an inch from the edge, and footnote 2.
fn document(body: &str, bottom_twips: i32, footer: &str, first_footer: Option<&str>) -> Vec<u8> {
    document_with_header(body, bottom_twips, footer, first_footer, None)
}

/// [`document`] with a header half an inch from the edge.
fn document_with_header(
    body: &str,
    bottom_twips: i32,
    footer: &str,
    first_footer: Option<&str>,
    header: Option<&str>,
) -> Vec<u8> {
    use std::io::Write;
    use zip::{ZipWriter, write::SimpleFileOptions};

    let word = "application/vnd.openxmlformats-officedocument.wordprocessingml";
    let relation = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    let (first_reference, title_page) = match first_footer {
        Some(_) => (
            r#"<w:footerReference w:type="first" r:id="rId2"/>"#,
            "<w:titlePg/>",
        ),
        None => ("", ""),
    };
    let first_footer: &str = first_footer.unwrap_or("<w:p/>");
    let header_reference: &str = header.map_or(
        "",
        |_| r#"<w:headerReference w:type="default" r:id="rId4"/>"#,
    );
    let header: &str = header.unwrap_or("<w:p/>");
    let note: String = lines("note", 1);
    let parts: [(&str, String); 8] = [
        (
            "[Content_Types].xml",
            format!(
                r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="{word}.document.main+xml"/><Override PartName="/word/footer1.xml" ContentType="{word}.footer+xml"/><Override PartName="/word/footer2.xml" ContentType="{word}.footer+xml"/><Override PartName="/word/header1.xml" ContentType="{word}.header+xml"/><Override PartName="/word/footnotes.xml" ContentType="{word}.footnotes+xml"/></Types>"#
            ),
        ),
        (
            "_rels/.rels",
            format!(
                r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{relation}/officeDocument" Target="word/document.xml"/></Relationships>"#
            ),
        ),
        (
            "word/_rels/document.xml.rels",
            format!(
                r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{relation}/footer" Target="footer1.xml"/><Relationship Id="rId2" Type="{relation}/footer" Target="footer2.xml"/><Relationship Id="rId3" Type="{relation}/footnotes" Target="footnotes.xml"/><Relationship Id="rId4" Type="{relation}/header" Target="header1.xml"/></Relationships>"#
            ),
        ),
        (
            "word/footer1.xml",
            format!("<w:ftr {NAMESPACES}>{footer}</w:ftr>"),
        ),
        (
            "word/footer2.xml",
            format!("<w:ftr {NAMESPACES}>{first_footer}</w:ftr>"),
        ),
        (
            "word/header1.xml",
            format!("<w:hdr {NAMESPACES}>{header}</w:hdr>"),
        ),
        (
            "word/footnotes.xml",
            format!(
                r#"<w:footnotes {NAMESPACES}><w:footnote w:id="2">{note}</w:footnote></w:footnotes>"#
            ),
        ),
        (
            "word/document.xml",
            format!(
                r#"<w:document {NAMESPACES}><w:body>{body}<w:sectPr>{header_reference}<w:footerReference w:type="default" r:id="rId1"/>{first_reference}<w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="{bottom_twips}" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>{title_page}</w:sectPr></w:body></w:document>"#
            ),
        ),
    ];
    let mut zip = ZipWriter::new(Cursor::new(Vec::new()));
    for (name, content) in parts {
        zip.start_file(name, SimpleFileOptions::default()).unwrap();
        zip.write_all(content.as_bytes()).unwrap();
    }
    zip.finish().unwrap().into_inner()
}

fn typst_source(data: &[u8]) -> String {
    let (document, _) = DocxParser.parse(data, &ConvertOptions::default()).unwrap();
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

/// How many lines of `line_pt` Word sets between an inch from the top and a
/// footer of `footer_pt`, or the bottom margin where that is higher.
#[cfg(not(target_arch = "wasm32"))]
fn lines_above(footer_pt: f64, bottom_margin_pt: f64, line_pt: f64) -> usize {
    let bottom_pt: f64 = bottom_margin_pt.max(FOOTER_DISTANCE_PT + footer_pt);
    // The last line may stand out by the rounding of a margin.
    ((PAGE_HEIGHT_PT - 72.0 - bottom_pt + 0.02) / line_pt).floor() as usize
}

/// Native Word: the body ends above the footer on every page, whatever the
/// footer is made of.
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn the_body_ends_above_the_footer() {
    let empty: String = format!("<w:p>{LINE_PROPERTIES}</w:p>");
    let spaced: String = lines("foot", 3).replace(r#"w:after="0""#, r#"w:after="240""#);
    let table: String = format!(
        r#"<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/><w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/></w:tblCellMar></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid>{}</w:tbl>{}"#,
        format!(
            r#"<w:tr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>{}</w:tc></w:tr>"#,
            lines("cell", 1)
        )
        .repeat(4),
        lines("foot", 1)
    );
    // The lines the footer takes, and its paragraph spacing.
    for (name, footer, footer_lines, spacing_pt) in [
        ("one line", lines("foot", 1), 1.0, 0.0),
        ("three lines", lines("foot", 3), 3.0, 0.0),
        ("six lines", lines("foot", 6), 6.0, 0.0),
        ("twenty lines", lines("foot", 20), 20.0, 0.0),
        ("spacing", spaced, 3.0, 36.0),
        ("an empty paragraph", empty.clone(), 1.0, 0.0),
        (
            "empty paragraphs",
            empty.repeat(6) + &lines("foot", 1),
            7.0,
            0.0,
        ),
        ("a table", table, 5.0, 0.0),
    ] {
        for bottom_twips in [1440, 720, 400] {
            let source: String =
                typst_source(&document(&lines("body", 130), bottom_twips, &footer, None));
            for page in [0, 1] {
                let body: Vec<f64> = baselines(&source, page, "body");
                let line_pt: f64 = body[1] - body[0];
                let expected: usize = lines_above(
                    footer_lines * line_pt + spacing_pt,
                    f64::from(bottom_twips) / 20.0,
                    line_pt,
                );
                assert_eq!(
                    body.len(),
                    expected,
                    "{name}, w:bottom {bottom_twips}, page {}",
                    page + 1
                );
            }
        }
    }
}

/// Native Word: with a first-page footer of its own, the first page ends its
/// body above that one and the others end theirs above the default one.
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn each_page_ends_above_the_footer_it_shows() {
    for (first_lines, default_lines) in [(8, 2), (2, 8), (8, 5), (5, 8), (1, 1), (6, 6)] {
        let source: String = typst_source(&document(
            &lines("body", 130),
            1440,
            &lines("foot", default_lines),
            Some(&lines("first", first_lines)),
        ));
        for (page, word, footer_lines) in [(0, "first", first_lines), (1, "foot", default_lines)] {
            let body: Vec<f64> = baselines(&source, page, "body");
            let footer: Vec<f64> = baselines(&source, page, word);
            let line_pt: f64 = body[1] - body[0];
            assert_eq!(footer.len(), footer_lines);
            assert_eq!(
                body.len(),
                lines_above(footer_lines as f64 * line_pt, 72.0, line_pt),
                "first {first_lines}, default {default_lines}, page {}",
                page + 1
            );
            assert!(footer[0] - body[body.len() - 1] > line_pt - 0.1);
        }
    }
}

/// Typst sets a footnote on the page margin, so the margin leaves room for
/// both footers where a section holds one: nothing overlaps.
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn a_footnote_stays_above_a_tall_footer() {
    let reference = format!(
        r#"<w:p>{LINE_PROPERTIES}<w:r>{RUN_PROPERTIES}<w:t>body0</w:t></w:r><w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr><w:footnoteReference w:id="2"/></w:r></w:p>"#
    );
    for (first_lines, default_lines) in [(8, 2), (2, 8), (6, 6)] {
        let source: String = typst_source(&document(
            &(reference.clone() + &lines("body", 130)),
            1440,
            &lines("foot", default_lines),
            Some(&lines("first", first_lines)),
        ));
        let note: f64 = baselines(&source, 0, "note")[0];
        let footer: f64 = baselines(&source, 0, "first")[0];
        let body: Vec<f64> = baselines(&source, 0, "body");
        let line_pt: f64 = body[2] - body[1];
        // Lines of about this size overlap where their baselines are closer.
        let apart_pt: f64 = 0.75 * line_pt;
        assert!(footer - note > apart_pt, "{note} {footer}");
        assert!(note - body[body.len() - 1] > apart_pt, "{body:?} {note}");
    }
}

/// A footer as tall as the page leaves room for some lines of the body.
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn a_footer_as_tall_as_the_page_leaves_room_for_the_body() {
    let source: String = typst_source(&document(
        &lines("body", 20),
        1440,
        &lines("foot", 80),
        None,
    ));
    assert!(baselines(&source, 0, "body").len() >= 4);
}

/// A footer that fits leaves the margin as it is stated.
#[test]
fn a_footer_that_fits_leaves_the_margin_alone() {
    let source: String = typst_source(&document(
        &lines("body", 3),
        1440,
        &lines("foot", 2),
        Some(&lines("first", 1)),
    ));
    assert!(source.contains("bottom: 72pt"));
    assert!(!source.contains("float: true"));
}

/// Native Word: an empty paragraph with rules above or below it is a line of its
/// mark, in its line spacing, and the rules and their `w:space` come on top. The
/// header above and the footer below push the body by that much, and draw their
/// lines around it (issue #2906).
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn an_empty_ruled_paragraph_takes_its_line_and_its_rules() {
    let side = |name: &str, eighths: u32, space: u32| {
        format!(r#"<w:{name} w:val="single" w:sz="{eighths}" w:space="{space}" w:color="auto"/>"#)
    };
    let ruled = |sides: &str, spacing: &str| {
        let properties: String = LINE_PROPERTIES
            .replace("<w:pPr>", &format!("<w:pPr><w:pBdr>{sides}</w:pBdr>"))
            .replace(
                r#"w:before="0" w:after="0" w:line="240" w:lineRule="auto""#,
                spacing,
            );
        format!("<w:p>{properties}</w:p>")
    };
    const SINGLE: &str = r#"w:before="0" w:after="0" w:line="240" w:lineRule="auto""#;
    let bottom: String = side("bottom", 4, 1);
    let both: String = side("top", 24, 4) + &side("bottom", 24, 4);
    // What the paragraph takes, as a multiple of a natural line and in points.
    for (name, paragraph, natural_lines, fixed_pt) in [
        ("a rule below", ruled(&bottom, SINGLE), 1.0, 1.5),
        ("a rule above", ruled(&side("top", 4, 1), SINGLE), 1.0, 1.5),
        ("thick rules", ruled(&both, SINGLE), 1.0, 14.0),
        (
            "an at-least line",
            ruled(
                &bottom,
                r#"w:before="0" w:after="0" w:line="600" w:lineRule="atLeast""#,
            ),
            0.0,
            31.5,
        ),
        (
            "an exact line",
            ruled(
                &bottom,
                r#"w:before="0" w:after="0" w:line="500" w:lineRule="exact""#,
            ),
            0.0,
            26.5,
        ),
        (
            "a double line",
            ruled(
                &bottom,
                r#"w:before="0" w:after="0" w:line="480" w:lineRule="auto""#,
            ),
            2.0,
            1.5,
        ),
        (
            "gaps of its own",
            ruled(
                &bottom,
                r#"w:before="200" w:after="100" w:line="240" w:lineRule="auto""#,
            ),
            1.0,
            16.5,
        ),
    ] {
        for ruled_paragraph_is_first in [true, false] {
            let story = |word: &str| {
                if ruled_paragraph_is_first {
                    paragraph.clone() + &lines(word, 4)
                } else {
                    lines(word, 2) + &paragraph + &lines(&format!("{word}er"), 2)
                }
            };
            let source: String = typst_source(&document_with_header(
                &lines("body", 130),
                1440,
                &story("foot"),
                None,
                Some(&story("head")),
            ));
            let body: Vec<f64> = baselines(&source, 1, "body");
            let header: Vec<f64> = baselines(&source, 1, "head");
            let footer: Vec<f64> = baselines(&source, 1, "foot");
            let line_pt: f64 = body[1] - body[0];
            let ruled_pt: f64 = natural_lines * line_pt + fixed_pt;
            let place = format!("{name}, first: {ruled_paragraph_is_first}");
            assert_eq!((header.len(), footer.len()), (4, 4), "{place}");
            // A quarter point is Word's own export grid.
            let close = |actual: f64, expected: f64| (actual - expected).abs() < 0.25;

            // The body starts right below the header and ends above the footer.
            assert!(
                close(body[0] - header[3], line_pt),
                "{place}: the body starts {} below the header",
                body[0] - header[3]
            );
            let body_pt: f64 = PAGE_HEIGHT_PT - 2.0 * (36.0 + 4.0 * line_pt + ruled_pt);
            assert_eq!(
                body.len(),
                ((body_pt + 0.02) / line_pt).floor() as usize,
                "{place}"
            );
            // The lines of the stories stand around the paragraph.
            let gap_index: usize = if ruled_paragraph_is_first { 0 } else { 2 };
            for (story, baselines) in [("header", &header), ("footer", &footer)] {
                for index in 1..4 {
                    let expected: f64 = line_pt + if index == gap_index { ruled_pt } else { 0.0 };
                    let actual: f64 = baselines[index] - baselines[index - 1];
                    assert!(
                        close(actual, expected),
                        "{place}: line {index} of the {story} is {actual} below the last, not {expected}"
                    );
                }
            }
        }
    }
}
