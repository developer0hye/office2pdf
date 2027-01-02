//! Spaces at line, run and tab boundaries. Word prints the ones that open
//! a line or separate words, but leaves the tail out of its measure.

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

const TRAILING_SPACES: &[u8] =
    include_bytes!("../../../../tests/fixtures/docx/issue-2447-trailing-spaces.docx");

fn source_of(data: &[u8]) -> String {
    let (document, _) = DocxParser.parse(data, &ConvertOptions::default()).unwrap();
    crate::render::typst_gen::generate_typst(&document)
        .unwrap()
        .source
}

#[test]
fn trailing_spaces_remain_in_the_source_runs() {
    let (document, _) = DocxParser
        .parse(TRAILING_SPACES, &ConvertOptions::default())
        .unwrap();
    let Block::Paragraph(line) = &all_blocks(&document)[1] else {
        panic!("expected the paragraph before the caption");
    };
    let tail = line.runs.last().unwrap();
    assert_eq!(tail.text, "   ");
    assert_eq!(tail.style.italic, Some(true));
}

#[test]
fn word_checks_only_the_trailing_space_settings_in_compat() {
    let data = rewrite_settings_compat(
        TRAILING_SPACES,
        r#"<w:wrapTrailSpaces/>
           <w:compat xmlns:x="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
             <!-- <w:wrapTrailSpaces/> -->
             <other:wrapTrailSpaces xmlns:other="urn:extension"/>
             <x:wrapTrailSpaces x:val="&#48;"/>
             <x:ulTrailSpace x:val="on"/>
           </w:compat>"#,
    );
    let (document, _) = DocxParser.parse(&data, &ConvertOptions::default()).unwrap();
    assert_eq!(
        document.styles.word_trailing_spaces,
        Some(WordTrailingSpaces {
            wrap: false,
            underline: true,
        })
    );
}

#[test]
fn trailing_spaces_do_not_send_the_last_word_to_the_next_line() {
    // The body has room for the last word with about 2pt left, followed
    // by three 11pt bold italic spaces in a run of their own (#2447).
    let caption = |data: &[u8]| {
        crate::render::pdf::compiled_text_runs(&source_of(data), 0)
            .unwrap()
            .iter()
            .find(|run| run.text.contains("Approved"))
            .expect("caption on the first page")
            .baseline_pt
    };
    let bare = rewrite_docx_part(TRAILING_SPACES, "word/document.xml", |xml| {
        xml.replace(">   </w:t>", "></w:t>")
    });
    let expected = caption(&bare);
    assert_close(caption(TRAILING_SPACES), expected, "separate run");
    for count in [3, 97] {
        let suffix = " ".repeat(count);
        let joined = rewrite_docx_part(&bare, "word/document.xml", |xml| {
            xml.replace("clearance</w:t>", &format!("clearance{suffix}</w:t>"))
        });
        assert_close(caption(&joined), expected, "same run");
    }
    // A substitute for Liberation Serif may already wrap the full title.
    // This shorter line fits even with a wide monospaced fallback. The
    // 97-space tail alone is wider than the line in either face.
    let short = |suffix: &str| {
        rewrite_docx_part(TRAILING_SPACES, "word/document.xml", |xml| {
            xml.replace(
                "Flight plan review and dispatch clearance",
                "Flight plan review",
            )
            .replace(">   </w:t>", &format!(">{suffix}</w:t>"))
        })
    };
    let ordinary = short(&" ".repeat(97));
    let expected = caption(&short(""));
    assert_close(caption(&ordinary), expected, "long tail");
    let off = rewrite_settings_compat(
        &ordinary,
        r#"<w:compat><w:wrapTrailSpaces w:val="0"/></w:compat>"#,
    );
    assert_close(caption(&off), expected, "explicit off");
    let on = rewrite_settings_compat(&ordinary, "<w:compat><w:wrapTrailSpaces/></w:compat>");
    let nonbreaking = short(&"&#160;".repeat(97));
    for data in [on, nonbreaking] {
        assert_close(caption(&data), expected + 16.0, "measured spaces");
    }
}

#[test]
fn trailing_spaces_leave_the_centre_and_right_edge_in_place() {
    // Word for Mac 16.118.1 puts Edge3 at x494.1pt and Edge5 and Edge7
    // at x283.0pt, just as without their trailing spaces (#2953).
    for (align, label, tail) in [
        ("right", "Edge3", 4),
        ("center", "Edge5", 6),
        ("center", "Edge7", 3),
    ] {
        let left = |runs: &str| mark_left_pt(&docx(&aligned(align, runs), ""), 'E');
        let expected = left(&text(label));
        let spaces = " ".repeat(tail);
        let line = text(&format!("{label}{spaces}"));
        assert_close(left(&line), expected, "one run");
        let split = format!(
            "{}{}{}",
            text(&format!("{label} ")),
            text(""),
            text(&spaces[1..])
        );
        assert_close(left(&split), expected, "split runs");
        let broken = format!("{split}{}{}", run("<w:br/>"), text("next"));
        assert_close(left(&broken), expected, "separate break");
        let joined = run(&format!(
            r#"<w:t xml:space="preserve">{label}{spaces}</w:t><w:br/><w:t>next</w:t>"#
        ));
        assert_close(left(&joined), expected, "embedded break");
    }
}

#[test]
fn trailing_spaces_in_stories_and_around_breaks_are_line_local() {
    for alignment in ["center", "right"] {
        let position = |runs: &str| mark_left_pt_in_body_and_header(&aligned(alignment, runs));
        let bare = position(&text("  X"));
        for runs in [
            text("  X    "),
            format!("{}{}", text("  X"), text("   ")),
            format!(
                "{}{}{}",
                text("  X "),
                text("  "),
                run("<w:br/><w:t>next</w:t>")
            ),
        ] {
            for ((place, actual), (_, expected)) in position(&runs).into_iter().zip(bare) {
                assert_close(actual, expected, place);
            }
        }
        let joined = run(
            r#"<w:t xml:space="preserve">earlier   </w:t><w:br/><w:t xml:space="preserve">  X    </w:t>"#,
        );
        for ((place, actual), (_, expected)) in position(&joined).into_iter().zip(bare) {
            assert_close(actual, expected, place);
        }
    }
}

#[test]
fn trailing_spaces_in_a_table_cell_end_at_its_paragraph_mark() {
    let position = |runs: &str| {
        let line = aligned("right", runs);
        let table = format!(
            r#"<w:tbl><w:tblPr><w:tblW w:type="dxa" w:w="4000"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:type="dxa" w:w="4000"/></w:tcPr>{line}</w:tc></w:tr></w:tbl>"#
        );
        mark_left_pt(&docx(&table, ""), 'X')
    };
    let expected = position(&text("Gate X"));
    assert_close(position(&text("Gate X       ")), expected, "cell");
    assert_close(
        position(&format!("{}{}", text("Gate X"), text("   "))),
        expected,
        "separate run in cell",
    );
}

#[test]
fn trailing_spaces_do_not_push_the_following_list_item_down() {
    let second_item = |suffix: &str| {
        let level = docx_rs::Level::new(
            0,
            docx_rs::Start::new(1),
            docx_rs::NumberFormat::new("decimal"),
            docx_rs::LevelText::new("%1."),
            docx_rs::LevelJc::new("left"),
        );
        let item = |label: &str| {
            docx_rs::Paragraph::new()
                .add_run(docx_rs::Run::new().add_text(label))
                .numbering(docx_rs::NumberingId::new(1), docx_rs::IndentLevel::new(0))
        };
        let data = build_docx_with_numbering(
            vec![docx_rs::AbstractNumbering::new(0).add_level(level)],
            vec![docx_rs::Numbering::new(1, 0)],
            vec![item(&format!("Review schedule{suffix}")), item("Dispatch")],
        );
        crate::render::pdf::compiled_text_runs(&source_of(&data), 0)
            .unwrap()
            .iter()
            .find(|run| run.text.contains("Dispatch"))
            .unwrap()
            .baseline_pt
    };
    assert_close(second_item(&" ".repeat(210)), second_item(""), "list");
}

#[test]
fn trailing_spaces_do_not_extend_the_default_underline() {
    use crate::render::pdf::{PaintedKind, compiled_paint_sequence};
    let signature = rewrite_docx_part(TRAILING_SPACES, "word/document.xml", |xml| {
        xml.replace("<w:b/><w:i/>", r#"<w:u w:val="single"/>"#)
            .replace("Flight plan review and dispatch clearance", "Signature")
            .replace(">   </w:t>", ">                   </w:t>")
    });
    let underlined = |setting: &str| {
        let data = rewrite_settings_compat(&signature, &format!("<w:compat>{setting}</w:compat>"));
        compiled_paint_sequence(&source_of(&data), &[], 0)
            .unwrap()
            .iter()
            .any(|item| item.kind == PaintedKind::Shape && item.bounds.2 - item.bounds.0 > 40.0)
    };
    assert!(!underlined(""));
    assert!(!underlined(r#"<w:ulTrailSpace w:val="false"/>"#));
    assert!(underlined("<w:ulTrailSpace/>"));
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
