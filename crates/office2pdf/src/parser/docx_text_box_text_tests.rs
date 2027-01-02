//! The text of anchored, grouped and inline text boxes. Measured in Word 16.118.1 for
//! Mac (issue #2314).

use super::horizontal_rule_tests::build_docx_with_header_and_footer;
use super::*;

const FIXTURE: &[u8] =
    include_bytes!("../../../../tests/fixtures/docx/issue-2314-text-box-text.docx");
/// What a line of Arial at 10pt takes: 1.15 of its size.
const LINE_PT: f64 = 11.5;
const EMU_PER_PT: f64 = 12700.0;

fn runs(data: &[u8]) -> Vec<crate::render::pdf::PlacedTextRun> {
    let (document, _) = DocxParser.parse(data, &ConvertOptions::default()).unwrap();
    let source = crate::render::typst_gen::generate_typst(&document).unwrap();
    crate::render::pdf::compiled_text_runs(&source.source, 0).unwrap()
}

/// Whether a line crosses the cut depends on the font's ascent and pitch.
/// Scale Arial's 1854/-434/67 metrics from 2048 units to the tracked
/// face's 1000 units per em (#508).
fn fixed_box_runs(data: &[u8]) -> Vec<crate::render::pdf::PlacedTextRun> {
    use crate::render::font_context::{
        resolve_font_search_context_from_fonts, test_faces::noto_serif_with_line_metrics,
    };
    let fonts = [noto_serif_with_line_metrics("Arial", 905, -212, 33)];
    let context = resolve_font_search_context_from_fonts(&fonts);
    let options = ConvertOptions::default();
    let (document, _) = DocxParser.parse(data, &options).unwrap();
    let output = crate::render::typst_gen::generate_typst_with_options_and_font_context(
        &document,
        &options,
        Some(&context),
    )
    .unwrap();
    crate::render::pdf::compiled_text_runs_with_fonts(&output.source, 0, &fonts).unwrap()
}

/// The left edge and the baseline of the first run whose text starts with `text`.
fn place(runs: &[crate::render::pdf::PlacedTextRun], text: &str) -> (f64, f64) {
    let run = runs
        .iter()
        .find(|run| run.text.trim_start().starts_with(text))
        .unwrap_or_else(|| {
            let texts: Vec<&str> = runs.iter().map(|run| run.text.as_str()).collect();
            panic!("no {text:?} in {texts:?}")
        });
    (run.left_pt, run.baseline_pt)
}

fn assert_close(actual: f64, expected: f64, context: &str) {
    assert!(
        (actual - expected).abs() < 0.3,
        "{context}: {actual} != {expected}"
    );
}

fn paragraph(before_twips: u32, text: &str) -> String {
    let run: String = if text.is_empty() {
        String::new()
    } else {
        format!(
            r#"<w:r><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="20"/></w:rPr><w:t>{text}</w:t></w:r>"#
        )
    };
    format!(
        r#"<w:p><w:pPr><w:spacing w:before="{before_twips}" w:after="0" w:line="240" w:lineRule="auto"/><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="20"/></w:rPr></w:pPr>{run}</w:p>"#
    )
}

/// The run of a text box 140pt wide without an outline, `x_pt` right of the column and
/// 40pt below its paragraph.
fn anchored_box(x_pt: f64, height_pt: f64, body_properties: &str, content: &str) -> String {
    format!(
        r#"<w:r><w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="2" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="column"><wp:posOffset>{x}</wp:posOffset></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>{y}</wp:posOffset></wp:positionV><wp:extent cx="{width}" cy="{height}"/><wp:wrapNone/><wp:docPr id="1" name="Box"/><a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp><wps:cNvSpPr txBox="1"/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="{width}" cy="{height}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></wps:spPr><wps:txbx><w:txbxContent>{content}</w:txbxContent></wps:txbx>{body_properties}</wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>"#,
        x = x_pt * EMU_PER_PT,
        y = 40.0 * EMU_PER_PT,
        width = 140.0 * EMU_PER_PT,
        height = height_pt * EMU_PER_PT,
    )
}

/// A document whose only paragraph anchors `boxes`. Its margins are 72pt.
fn docx(boxes: &str) -> Vec<u8> {
    docx_with_body(&format!("<w:p>{boxes}</w:p>"))
}

fn docx_with_body(body: &str) -> Vec<u8> {
    docx_with_section(body, "")
}

/// A document of `body` whose section also has the settings `section`.
fn docx_with_section(body: &str, section: &str) -> Vec<u8> {
    let document = format!(
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><w:body>{body}<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:bottom="1440" w:left="1440" w:right="1440" w:header="720" w:footer="720"/>{section}</w:sectPr></w:body></w:document>"#
    );
    let mut zip = zip::ZipWriter::new(Cursor::new(Vec::new()));
    for (name, content) in [
        (
            "[Content_Types].xml",
            r#"<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>"#,
        ),
        (
            "_rels/.rels",
            r#"<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>"#,
        ),
        ("word/document.xml", document.as_str()),
    ] {
        zip.start_file(name, zip::write::SimpleFileOptions::default())
            .unwrap();
        std::io::Write::write_all(&mut zip, content.as_bytes()).unwrap();
    }
    zip.finish().unwrap().into_inner()
}

#[test]
fn text_stands_in_its_box_where_word_puts_it() {
    let runs = runs(FIXTURE);

    // Left edges and baselines in Word's own PDF of the fixture.
    for (text, left_pt, baseline_pt, rule) in [
        ("Berth 1 is free", 79.4, 123.9, "insets that are left out"),
        ("Berth 2 is free", 234.5, 139.5, "centred, with a last gap"),
        ("from noon to four", 234.5, 157.0, "centred, second line"),
        ("Berth 3 is free", 389.5, 155.1, "at the bottom, with gaps"),
        (
            "from four to eight",
            389.5,
            172.4,
            "at the bottom, last line",
        ),
        ("Berth 4 is closed", 82.1, 214.4, "a 6pt outline"),
        ("Berth 5 takes two", 234.5, 223.7, "a first gap"),
        ("Berth 6 is short:", 411.1, 222.5, "insets of four sizes"),
        ("North gate opens", 79.2, 299.6, "a group, insets left out"),
        ("South gate opens", 199.2, 319.5, "a group, centred"),
        (
            "West gate opens",
            312.0,
            343.0,
            "a group, no insets, at the bottom",
        ),
        (
            "Office hours",
            79.4,
            451.0,
            "a box in the line, at the bottom",
        ),
    ] {
        let (left, baseline) = place(&runs, text);
        assert_close(left, left_pt, &format!("left, {rule}"));
        assert_close(baseline, baseline_pt, &format!("baseline, {rule}"));
    }
}

#[test]
fn text_taller_than_its_box_starts_at_the_top_and_keeps_its_lines_apart() {
    let content: String = ["one", "two", "three", "four"]
        .map(|text| paragraph(0, text))
        .concat();
    let boxes: String = ["t", "ctr", "b"]
        .iter()
        .enumerate()
        .map(|(index, anchor)| {
            anchored_box(
                150.0 * index as f64,
                20.0,
                &format!(r#"<wps:bodyPr anchor="{anchor}"/>"#),
                &content,
            )
        })
        .collect();
    let runs = runs(&docx(&boxes));

    for (index, text) in ["one", "two", "three", "four"].iter().enumerate() {
        let baselines: Vec<f64> = runs
            .iter()
            .filter(|run| run.text == *text)
            .map(|run| run.baseline_pt)
            .collect();
        assert_eq!(baselines.len(), 3, "{text}");
        // The box, its top inset, and the ascent of the first line with its line gap.
        let expected: f64 = 72.0 + 40.0 + 3.6 + 9.38 + LINE_PT * index as f64;
        for baseline in baselines {
            assert_close(baseline, expected, text);
        }
    }
}

#[test]
fn relative_text_box_keeps_the_last_line_above_the_fixed_cutoff() {
    let data = include_bytes!("../../../../tests/fixtures/docx/issue-3215-relative-text-box.docx");
    let runs = fixed_box_runs(data);
    let (left, first) = place(&runs, "The");
    let (last_left, last) = place(&runs, "Use");
    assert_close(last_left, left, "last paragraph start");
    assert_close(last - first, 2.0 * 11.0 * 1.15, "three unwrapped lines");
}

#[test]
fn fixed_text_box_cuts_a_line_at_the_inset_and_omits_the_hidden_line() {
    let data = include_bytes!("../../../../tests/fixtures/docx/issue-2964-fixed-text-box.docx");
    let runs = fixed_box_runs(data);
    let line = runs
        .iter()
        .find(|run| run.text.starts_with("Lower"))
        .unwrap();
    // A bottom anchor with no slack still starts at the top. The third line
    // has ink in the box even though its baseline falls below the clip.
    let edge = 48.0 + 36.0 - 3.0 - 0.75 / 2.0;
    assert!(line.baseline_pt > edge);
    assert_close(
        line.clip_bottom_pt.expect("a clipped line"),
        edge,
        "bottom inset",
    );
    assert!(!runs.iter().any(|run| run.text.contains("Upper")));
    assert_close(
        place(&runs, "North").0,
        24.0 + 7.2 + 0.75 / 2.0,
        "left inset",
    );
}

#[test]
fn fixed_text_box_stops_at_its_own_inset_for_all_three_anchors() {
    let lines = ["First", "Second", "Third", "Fourth"]
        .map(|s| paragraph(0, s))
        .concat();
    let boxes: String = ["t", "ctr", "b"]
        .iter()
        .enumerate()
        .map(|(i, anchor)| {
            let body = format!(
                r#"<wps:bodyPr tIns="12700" bIns="38100" anchor="{anchor}" vertOverflow="overflow"><a:noAutofit></a:noAutofit></wps:bodyPr>"#
            );
            anchored_box(i as f64 * 150.0, 24.0, &body, &lines)
        })
        .collect();
    let runs = fixed_box_runs(&docx(&boxes));
    for (i, word) in ["First", "Second"].iter().enumerate() {
        let row: Vec<_> = runs.iter().filter(|run| run.text == *word).collect();
        assert_eq!(row.len(), 3);
        for run in row {
            assert_close(
                run.baseline_pt,
                112.0 + 1.0 + 9.38 + LINE_PT * i as f64,
                word,
            );
            assert_close(
                run.clip_bottom_pt.expect("fixed extent"),
                112.0 + 21.0,
                word,
            );
        }
    }
    assert!(
        runs.iter()
            .all(|run| !matches!(run.text.as_str(), "Third" | "Fourth"))
    );
}

#[test]
fn fixed_text_box_clip_follows_the_inline_box_on_the_line() {
    let lines = ["Harbor", "Bridge", "Market"]
        .map(|s| paragraph(0, s))
        .concat();
    let shape = anchored_box(
        0.0,
        20.0,
        r#"<wps:bodyPr tIns="0" bIns="25400"><a:noAutofit/></wps:bodyPr>"#,
        &lines,
    );
    let drawing = shape
        .split_once("<wp:extent")
        .unwrap()
        .1
        .split_once("</wp:anchor>")
        .unwrap()
        .0;
    let inline =
        format!("<w:r><w:drawing><wp:inline><wp:extent{drawing}</wp:inline></w:drawing></w:r>")
            .replace("<wp:wrapNone/>", "");
    let runs = fixed_box_runs(&docx(&format!("{inline}<w:r><w:t>Outside</w:t></w:r>")));
    let bridge = runs.iter().find(|run| run.text == "Bridge").unwrap();
    // The line's baseline belongs to the outside of the box. Its clip
    // ends 2pt higher, with no effect on the text beside the drawing.
    assert_close(
        place(&runs, "Outside").1,
        place(&runs, "Harbor").1 - 9.38 + 20.0,
        "baseline of the surrounding line",
    );
    assert_close(
        bridge.clip_bottom_pt.expect("inline clip"),
        place(&runs, "Harbor").1 - 9.38 + 18.0,
        "inline bottom",
    );
    assert!(!runs.iter().any(|run| run.text == "Market"));
    assert!(
        runs.iter()
            .any(|run| run.text.contains("Outside") && run.clip_bottom_pt.is_none())
    );
}

#[test]
fn fixed_text_box_keeps_the_rest_of_a_linked_story() {
    let fit = "<wps:bodyPr><a:noAutofit/></wps:bodyPr>";
    let lines = |last| {
        ["First", "Second", "Third", last]
            .map(|word| paragraph(0, word))
            .concat()
    };
    let first = anchored_box(0.0, 22.0, fit, &lines("Continued")).replacen(
        "<wps:txbx>",
        r#"<wps:txbx id="7">"#,
        1,
    );
    let next = anchored_box(150.0, 60.0, fit, "").replace(
        "<wps:txbx><w:txbxContent></w:txbxContent></wps:txbx>",
        r#"<wps:linkedTxbx id="7" seq="1"/>"#,
    );
    let single = anchored_box(300.0, 22.0, fit, &lines("Hidden")).replacen(
        "<wps:txbx>",
        r#"<wps:txbx id="8">"#,
        1,
    );
    let runs = runs(&docx(&(first + &next + &single)));
    // The first shape stores the whole story, including the continuation
    // intended for a later box. A numbered box without a link is independent.
    assert_eq!(runs.iter().filter(|run| run.text == "Continued").count(), 1);
    assert!(!runs.iter().any(|run| run.text == "Hidden"));
}

#[test]
fn fixed_text_box_with_no_remaining_height_does_not_hide_a_growing_neighbor() {
    let fixed = anchored_box(
        0.0,
        8.0,
        r#"<wps:bodyPr tIns="63500" bIns="50800"><a:noAutofit/></wps:bodyPr>"#,
        &paragraph(0, "Hidden"),
    );
    let growing = anchored_box(
        150.0,
        8.0,
        r#"<wps:bodyPr><a:spAutoFit/></wps:bodyPr>"#,
        &format!("{}{}", paragraph(0, "Harbor"), paragraph(0, "Market")),
    );
    let runs = runs(&docx(&(fixed + &growing)));
    assert!(!runs.iter().any(|run| run.text == "Hidden"));
    assert!(
        runs.iter()
            .any(|run| run.text == "Market" && run.clip_bottom_pt.is_none())
    );
}

#[test]
fn an_empty_first_paragraph_keeps_the_gap_before_it() {
    let content = |before_twips: u32| {
        format!(
            "{}{}",
            paragraph(before_twips, ""),
            paragraph(0, &format!("after {before_twips}"))
        )
    };
    let boxes: String = [
        anchored_box(0.0, 80.0, "<wps:bodyPr/>", &content(0)),
        anchored_box(150.0, 80.0, "<wps:bodyPr/>", &content(200)),
    ]
    .concat();
    let runs = runs(&docx(&boxes));

    let gap_pt: f64 = place(&runs, "after 200").1 - place(&runs, "after 0").1;
    assert_close(gap_pt, 10.0, "the gap before the empty paragraph");
}

#[test]
fn text_in_a_box_does_not_wrap_around_the_floats_of_the_page() {
    let floating_table: &str = r#"<w:tbl><w:tblPr><w:tblpPr w:leftFromText="180" w:rightFromText="180" w:vertAnchor="text" w:horzAnchor="margin" w:tblpY="1"/><w:tblW w:w="9000" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid><w:gridCol w:w="9000"/></w:tblGrid><w:tr><w:trPr><w:trHeight w:val="3000" w:hRule="exact"/></w:trPr><w:tc><w:tcPr><w:tcW w:w="9000" w:type="dxa"/></w:tcPr><w:p/></w:tc></w:tr></w:tbl>"#;
    let content: String = format!("{}{}", paragraph(0, "one"), paragraph(0, "two"));
    let anchor: String = format!(
        "<w:p>{}</w:p>",
        anchored_box(0.0, 60.0, "<wps:bodyPr/>", &content)
    );
    let gap_pt = |body: &str| {
        let runs = runs(&docx_with_body(body));
        place(&runs, "two").1 - place(&runs, "one").1
    };

    assert_close(gap_pt(&anchor), LINE_PT, "no float");
    assert_close(
        gap_pt(&format!("{floating_table}{anchor}")),
        LINE_PT,
        "beside a floating table",
    );
}

/// The cell stays off the line grid of the section, for the document does not ask for
/// `w:adjustLineHeightInTable`. The box in it follows the grid (issue #2972).
#[test]
fn a_text_box_in_a_cell_follows_the_line_grid_of_the_section() {
    let lines = format!("{}{}", paragraph(0, "Box one"), paragraph(0, "Box two"));
    let text_box: String = anchored_box(40.0, 120.0, "<wps:bodyPr/>", &lines);
    let anchor: String =
        paragraph(0, "Cell one").replacen("</w:p>", &format!("{text_box}</w:p>"), 1);
    let cell_end: String = paragraph(0, "Cell two");
    let after_table: String = paragraph(0, "After");
    let body = format!(
        r#"<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="6000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="6000" w:type="dxa"/></w:tcPr>{anchor}{cell_end}</w:tc></w:tr></w:tbl>{after_table}"#
    );
    let runs = runs(&docx_with_section(
        &body,
        r#"<w:docGrid w:type="lines" w:linePitch="360"/>"#,
    ));

    let step_pt = |upper: &str, lower: &str| place(&runs, lower).1 - place(&runs, upper).1;
    assert_close(step_pt("Cell one", "Cell two"), LINE_PT, "the cell");
    assert_close(step_pt("Box one", "Box two"), 18.0, "the box");
}

/// Even where the cells of the text follow the line grid, nothing in a header does
/// (issue #2972). The second section shows it: its header is written after the text of
/// the first, which follows the grid.
#[test]
fn a_table_and_a_text_box_in_a_header_leave_the_line_grid() {
    let box_lines = format!("{}{}", paragraph(0, "Box one"), paragraph(0, "Box two"));
    let text_box: String = anchored_box(240.0, 60.0, "<wps:bodyPr/>", &box_lines).replacen(
        "<w:drawing>",
        r#"<w:drawing xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">"#,
        1,
    );
    let anchor: String = paragraph(0, "Header").replacen("</w:p>", &format!("{text_box}</w:p>"), 1);
    let cell_lines = format!("{}{}", paragraph(0, "Cell one"), paragraph(0, "Cell two"));
    let header = format!(
        r#"{anchor}<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>{cell_lines}</w:tc></w:tr></w:tbl>{}"#,
        paragraph(0, "End")
    );
    let data: Vec<u8> = build_docx_with_header_and_footer(&header, &paragraph(0, "Footer"));
    let (mut document, _) = DocxParser.parse(&data, &ConvertOptions::default()).unwrap();
    let Page::Flow(page) = &mut document.pages[0] else {
        panic!("a DOCX section is a flow page");
    };
    page.line_grid_pitch = Some(18.0);
    page.line_grid_snaps_lines = true;
    page.line_grid_snaps_cell_lines = true;
    let second_section: Page = document.pages[0].clone();
    document.pages.push(second_section);
    let source = crate::render::typst_gen::generate_typst(&document).unwrap();
    let runs = crate::render::pdf::compiled_text_runs(&source.source, 1).unwrap();

    let step_pt = |upper: &str, lower: &str| place(&runs, lower).1 - place(&runs, upper).1;
    assert_close(step_pt("Cell one", "Cell two"), LINE_PT, "the table");
    // A box in a header has the natural lines of its face, and that is another one where
    // Arial is not installed. The grid would make them 18pt high.
    let box_pt: f64 = step_pt("Box one", "Box two");
    assert!((9.0..14.0).contains(&box_pt), "the box: {box_pt}");
}
