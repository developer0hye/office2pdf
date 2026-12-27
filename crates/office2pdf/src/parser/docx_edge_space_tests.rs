//! Single spaces at the edges of lines, runs and tabs. Word 16.118.1 for Mac
//! prints each of them (issues #2443 and #2952).

use super::*;

const MARGIN_PT: f64 = 72.0;
const TAB_STOP_PT: f64 = 100.0;

fn run(content: &str) -> String {
    format!(
        r#"<w:r><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="20"/></w:rPr>{content}</w:r>"#
    )
}

fn text(content: &str) -> String {
    run(&format!(r#"<w:t xml:space="preserve">{content}</w:t>"#))
}

fn paragraph(properties: &str, runs: &str) -> String {
    format!(
        r#"<w:p><w:pPr>{properties}<w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/></w:pPr>{runs}</w:p>"#
    )
}

fn aligned(alignment: &str, runs: &str) -> String {
    format!(
        r#"<w:p><w:pPr><w:spacing w:before="0" w:after="0"/><w:jc w:val="{alignment}"/></w:pPr>{runs}</w:p>"#
    )
}

fn stop(alignment: &str) -> String {
    format!(r#"<w:tabs><w:tab w:val="{alignment}" w:pos="2000"/></w:tabs>"#)
}

/// An A4 document with 72pt margins holding `body`, with `header` as its
/// header. Its default style, which the document defines, keeps each Korean
/// word on one line.
fn docx(body: &str, header: &str) -> Vec<u8> {
    docx_with_styles(
        body,
        header,
        r#"<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>"#,
    )
}

/// As [`docx`]. Without `styles`, Korean words break between any two
/// syllables, and other code writes the runs.
pub(super) fn docx_with_styles(body: &str, header: &str, styles: &str) -> Vec<u8> {
    let namespace: &str =
        r#"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main""#;
    let relationships: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    let document = format!(
        r#"<w:document {namespace} xmlns:r="{relationships}"><w:body>{body}<w:sectPr><w:headerReference w:type="default" r:id="rId1"/><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:bottom="1440" w:left="1440" w:right="1440" w:header="720" w:footer="720"/></w:sectPr></w:body></w:document>"#
    );
    let header = format!(r#"<w:hdr {namespace}>{header}</w:hdr>"#);
    let document_relationships = format!(
        r#"<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{relationships}/header" Target="header1.xml"/><Relationship Id="rId2" Type="{relationships}/styles" Target="styles.xml"/></Relationships>"#
    );
    let package_relationships = format!(
        r#"<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{relationships}/officeDocument" Target="word/document.xml"/></Relationships>"#
    );
    let styles = format!(r#"<w:styles {namespace}>{styles}</w:styles>"#);
    let mut zip = zip::ZipWriter::new(Cursor::new(Vec::new()));
    let options = zip::write::SimpleFileOptions::default();
    let parts: [(&str, &str); 6] = [
        (
            "[Content_Types].xml",
            r#"<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/><Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/></Types>"#,
        ),
        ("_rels/.rels", &package_relationships),
        ("word/_rels/document.xml.rels", &document_relationships),
        ("word/styles.xml", &styles),
        ("word/header1.xml", &header),
        ("word/document.xml", &document),
    ];
    for (name, content) in parts {
        zip.start_file(name, options).unwrap();
        std::io::Write::write_all(&mut zip, content.as_bytes()).unwrap();
    }
    zip.finish().unwrap().into_inner()
}

/// Where the glyph of `mark`, a character the document holds once, starts.
fn mark_left_pt(data: &[u8], mark: char) -> f64 {
    let (document, _) = DocxParser.parse(data, &ConvertOptions::default()).unwrap();
    let source = crate::render::typst_gen::generate_typst(&document).unwrap();
    let runs = crate::render::pdf::compiled_glyph_runs(&source.source, 0, true).unwrap();
    runs.iter()
        .find_map(|run| {
            let at: usize = run.text.find(mark)?;
            // Each test text is ASCII, so a glyph stands for one byte.
            Some(run.left_pt + run.advances_pt[..at].iter().sum::<f64>())
        })
        .unwrap_or_else(|| panic!("no {mark:?} in {:?}", source.source))
}

/// The advance of a space, from a line whose spaces no edge touches.
fn space_pt() -> f64 {
    let left_pt = |content: &str| mark_left_pt(&docx(&paragraph("", &text(content)), ""), 'X');
    left_pt("a  X") - left_pt("a X")
}

fn assert_close(actual: f64, expected: f64, context: &str) {
    assert!(
        (actual - expected).abs() < 0.05,
        "{context}: {actual} != {expected}"
    );
}

#[test]
fn a_space_that_opens_a_line_is_printed() {
    for (context, body) in [
        ("one run", paragraph("", &text(" X"))),
        (
            "a run of its own",
            paragraph("", &format!("{}{}", text(" "), text("X"))),
        ),
        (
            "after empty runs",
            paragraph("", &format!("{}{}", text(""), text(" X"))),
        ),
        (
            "after a line break",
            paragraph(
                "",
                &format!("{}{}{}", text("one"), run("<w:br/>"), text(" X")),
            ),
        ),
    ] {
        for data in [docx(&body, ""), docx_with_styles(&body, "", "")] {
            assert_close(mark_left_pt(&data, 'X'), MARGIN_PT + space_pt(), context);
        }
    }
}

#[test]
fn a_line_of_one_space_takes_a_line() {
    let baseline_pt = |data: &[u8]| {
        let (document, _) = DocxParser.parse(data, &ConvertOptions::default()).unwrap();
        let source = crate::render::typst_gen::generate_typst(&document).unwrap();
        let runs = crate::render::pdf::compiled_text_runs(&source.source, 0).unwrap();
        let run = runs.iter().find(|run| run.text.contains('X')).unwrap();
        run.baseline_pt
    };
    let mark: String = paragraph("", &text("X"));
    // A line of nothing but spaces is as high as the mark that ends it (issue #2955).
    let line = |runs: &str| {
        format!(
            r#"<w:p><w:pPr><w:spacing w:before="0" w:after="0"/><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="20"/></w:rPr></w:pPr>{runs}</w:p>"#
        )
    };

    for styles in [
        r#"<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>"#,
        "",
    ] {
        let after = |runs: &str| {
            let body = format!("{}{mark}", line(runs));
            baseline_pt(&docx_with_styles(&body, "", styles))
        };
        let one_line: f64 = after(&text("a"));
        assert_close(after(&text(" ")), one_line, "a paragraph");
        assert_close(
            after(&format!("{}{}", text(" "), text(" "))),
            one_line,
            "a paragraph of two runs",
        );

        let two_lines: f64 = after(&format!("{}{}{}", text("a"), run("<w:br/>"), text("a")));
        assert!(two_lines > one_line + 10.0, "{two_lines} {one_line}");
        assert_close(
            after(&format!("{}{}{}", text("a"), run("<w:br/>"), text(" "))),
            two_lines,
            "the line after a break",
        );
        assert_close(
            after(&format!("{}{}{}", text(" "), run("<w:br/>"), text("a"))),
            two_lines,
            "the line before a break",
        );
    }
}

/// A space that ends its line has no part in the line's alignment, in
/// however many runs the document holds it.
#[test]
fn a_space_that_opens_a_line_counts_in_its_alignment_and_one_that_ends_it_does_not() {
    let left_pt = |runs: &str| mark_left_pt(&docx(&aligned("center", runs), ""), 'X');

    let plain: f64 = left_pt(&text("X"));
    assert_close(left_pt(&text(" X")), plain + space_pt() / 2.0, "opening");
    assert_close(left_pt(&text("X ")), plain, "ending");
    assert_close(
        left_pt(&format!("{}{}", text("X "), text(" "))),
        plain,
        "ending, in two runs",
    );
}

#[test]
fn spaces_on_both_sides_of_a_run_boundary_are_printed() {
    let document = |runs: &[&str], styles: Option<&str>| {
        let runs: String = runs.iter().map(|content| text(content)).collect();
        let body: String = paragraph("", &runs);
        match styles {
            Some(styles) => docx_with_styles(&body, "", styles),
            None => docx(&body, ""),
        }
    };

    for styles in [None, Some("")] {
        let left_pt = |runs: &[&str]| mark_left_pt(&document(runs, styles), 'X');
        let one: f64 = left_pt(&["two ", "X"]);
        assert_close(left_pt(&["two ", " X"]), one + space_pt(), "two spaces");
        assert_close(
            left_pt(&["two ", " ", " X"]),
            one + 2.0 * space_pt(),
            "three spaces",
        );
    }
}

/// `line` in the body and in the header, which lay their tabs out apart.
fn mark_left_pt_in_body_and_header(line: &str) -> [(&'static str, f64); 2] {
    let other: String = paragraph("", &text("other"));
    [
        ("body", mark_left_pt(&docx(line, &other), 'X')),
        ("header", mark_left_pt(&docx(&other, line), 'X')),
    ]
}

#[test]
fn a_space_before_a_tab_counts() {
    let line: String = paragraph(
        &stop("left"),
        &run(r#"<w:t xml:space="preserve">a </w:t><w:tab/><w:t>X</w:t>"#),
    );
    for (place, left_pt) in mark_left_pt_in_body_and_header(&line) {
        assert_close(left_pt, MARGIN_PT + TAB_STOP_PT, place);
    }
}

#[test]
fn a_space_after_a_tab_counts() {
    let tabbed = |alignment: &str, content: &str| {
        mark_left_pt_in_body_and_header(&paragraph(
            &stop(alignment),
            &run(&format!(
                r#"<w:t>a</w:t><w:tab/><w:t xml:space="preserve">{content}</w:t>"#
            )),
        ))
    };
    for (place, left_pt) in tabbed("left", " X") {
        assert_close(left_pt, MARGIN_PT + TAB_STOP_PT + space_pt(), place);
    }
    // The line ends at a right stop whether a space opens its text or not.
    let ends_at_stop = tabbed("right", "X");
    for ((place, left_pt), (_, expected)) in tabbed("right", " X").into_iter().zip(ends_at_stop) {
        assert_close(left_pt, expected, place);
    }
}

#[test]
fn a_header_prints_the_space_that_opens_its_line() {
    let body: String = paragraph("", &text("other"));
    for (context, runs) in [
        ("one run", text(" X")),
        ("two runs", format!("{}{}", text(" "), text("X"))),
        (
            "after a line break",
            format!("{}{}{}", text("one"), run("<w:br/>"), text(" X")),
        ),
    ] {
        assert_close(
            mark_left_pt(&docx(&body, &paragraph("", &runs)), 'X'),
            MARGIN_PT + space_pt(),
            context,
        );
    }
    assert_close(
        mark_left_pt(&docx(&body, &aligned("right", &text("X "))), 'X'),
        mark_left_pt(&docx(&body, &aligned("right", &text("X"))), 'X'),
        "an ending space",
    );
}
