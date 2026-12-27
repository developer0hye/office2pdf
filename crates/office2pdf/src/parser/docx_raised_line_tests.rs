//! Text that `w:position` raises or lowers, on its line. Measured in Word 16.118.1 for Mac
//! (issue #3036).

use super::*;

const NAMESPACE: &str = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const UP: &str = r#"<w:position w:val="10"/>"#;
const DOWN: &str = r#"<w:position w:val="-10"/>"#;

fn run(text: &str, properties: &str) -> String {
    format!(r#"<w:r><w:rPr>{properties}</w:rPr><w:t xml:space="preserve">{text}</w:t></w:r>"#)
}

fn paragraph(properties: &str, runs: &str) -> String {
    format!("<w:p><w:pPr>{properties}</w:pPr>{runs}</w:p>")
}

/// Where `body` in letters of 10pt puts its text, in points from the top of the page.
struct Lines(Vec<crate::render::pdf::PlacedTextRun>);

impl Lines {
    fn of(body: &str) -> Self {
        let document: String =
            format!(r#"<w:document xmlns:w="{NAMESPACE}"><w:body>{body}</w:body></w:document>"#);
        let styles: String = format!(
            r#"<w:styles xmlns:w="{NAMESPACE}"><w:docDefaults><w:rPrDefault><w:rPr><w:sz w:val="20"/></w:rPr></w:rPrDefault><w:pPrDefault/></w:docDefaults><w:style w:type="character" w:styleId="Up"><w:name w:val="Up"/><w:rPr>{UP}</w:rPr></w:style><w:style w:type="paragraph" w:styleId="UpParagraph"><w:name w:val="UpParagraph"/><w:rPr>{UP}</w:rPr></w:style></w:styles>"#
        );
        let data: Vec<u8> = build_docx_with_styles_xml(&document, &styles);
        let (document, _) = DocxParser.parse(&data, &ConvertOptions::default()).unwrap();
        let source = crate::render::typst_gen::generate_typst(&document).unwrap();
        Self(crate::render::pdf::compiled_text_runs(&source.source, 0).unwrap())
    }

    fn baseline_pt(&self, text: &str) -> f64 {
        self.0
            .iter()
            .find(|run| run.text.trim() == text)
            .unwrap_or_else(|| panic!("no {text:?} on the page"))
            .baseline_pt
    }

    fn distance(&self, from: &str, to: &str) -> f64 {
        self.baseline_pt(to) - self.baseline_pt(from)
    }
}

/// What the raised or lowered `text` of a line adds to the distance of its baseline from
/// the line above and to that of the line below, and how far above the baseline it stands.
fn measured(line_properties: &str, text: &str) -> (f64, f64, f64) {
    let lines = |middle: &str| {
        Lines::of(&format!(
            "{}{}{}",
            paragraph("", &run("above", "")),
            paragraph(line_properties, middle),
            paragraph("", &run("below", "")),
        ))
    };
    let plain: Lines = lines(&format!("{}{}", run("moved", ""), run("line", "<w:b/>")));
    let moved: Lines = lines(&format!("{text}{}", run("line", "<w:b/>")));
    (
        moved.distance("above", "line") - plain.distance("above", "line"),
        moved.distance("line", "below") - plain.distance("line", "below"),
        moved.distance("moved", "line"),
    )
}

fn assert_measured(line_properties: &str, text: &str, expected: (f64, f64, f64)) {
    let actual: (f64, f64, f64) = measured(line_properties, text);
    let is_close = |actual: f64, expected: f64| (actual - expected).abs() < 0.01;
    assert!(
        is_close(actual.0, expected.0)
            && is_close(actual.1, expected.1)
            && is_close(actual.2, expected.2),
        "{line_properties} {text}: {actual:?}, Word {expected:?}"
    );
}

#[test]
fn a_line_makes_room_for_raised_and_lowered_text() {
    let spacing =
        |line: u32, rule: &str| format!(r#"<w:spacing w:line="{line}" w:lineRule="{rule}"/>"#);
    for line in ["", &spacing(360, "auto")] {
        assert_measured(line, &run("moved", UP), (5.0, 0.0, 5.0));
        assert_measured(line, &run("moved", DOWN), (0.0, 5.0, -5.0));
    }
    // A multiple below 1 leaves its share of what stands below the baseline and takes the
    // rest off the top.
    for (line, share) in [(spacing(192, "auto"), 0.8), (spacing(144, "auto"), 0.6)] {
        assert_measured(&line, &run("moved", UP), (5.0, 0.0, 5.0));
        let lowered = (5.0 * (1.0 - share), 5.0 * share, -5.0);
        assert_measured(&line, &run("moved", DOWN), lowered);
    }
    // The line is high enough for both, and lowered text pushes the line up in it.
    let least: String = spacing(600, "atLeast");
    assert_measured(&least, &run("moved", UP), (0.0, 0.0, 5.0));
    assert_measured(&least, &run("moved", DOWN), (-5.0, 5.0, -5.0));
    let exact: String = spacing(400, "exact");
    assert_measured(&exact, &run("moved", UP), (0.0, 0.0, 5.0));
    assert_measured(&exact, &run("moved", DOWN), (0.0, 0.0, -5.0));
}

/// Without text beside it, raised text gives up its room below the baseline.
#[test]
fn a_line_of_only_raised_text_reaches_down_to_its_baseline() {
    let pitch_pt = |properties: &str, position: &str| {
        let lines = Lines::of(&format!(
            "{}{}{}",
            paragraph("", &run("above", "")),
            paragraph(properties, &run("moved", position)),
            paragraph("", &run("below", "")),
        ));
        (
            lines.distance("above", "moved"),
            lines.distance("moved", "below"),
        )
    };
    let (plain_above_pt, plain_below_pt) = pitch_pt("", "");
    let (above_pt, below_pt) = pitch_pt("", UP);
    assert!((above_pt - plain_above_pt).abs() < 0.01, "{above_pt}pt");
    let descent_pt: f64 = plain_below_pt + 5.0 - below_pt;
    assert!((1.0..5.0).contains(&descent_pt), "{descent_pt}pt");

    let least: &str = r#"<w:spacing w:line="600" w:lineRule="atLeast"/>"#;
    let (least_above_pt, least_below_pt) = pitch_pt(least, UP);
    let (_, only_plain_below_pt) = pitch_pt(least, "");
    assert!(
        (least_above_pt + least_below_pt - 30.0 - plain_above_pt).abs() < 0.01,
        "{least_above_pt}pt and {least_below_pt}pt"
    );
    assert!((least_below_pt - only_plain_below_pt - 5.0 + descent_pt).abs() < 0.01);
}

#[test]
fn small_raised_text_inside_the_line_leaves_it_as_it_is() {
    let small: String = run("moved", r#"<w:position w:val="3"/><w:sz w:val="12"/>"#);
    assert_measured("", &small, (0.0, 0.0, 1.5));
}

/// With a multiple below 1 a line has less room below its baseline than its letters. What
/// the raise does not find there comes off the top.
#[test]
fn a_tight_line_of_raised_text_loses_its_share_of_the_whole_height() {
    let tight: &str = r#"<w:spacing w:line="180" w:lineRule="auto"/>"#;
    let pitch_pt = |position: &str| {
        let line = |text: &str| paragraph(tight, &run(text, position));
        Lines::of(&format!("{}{}{}", line("one"), line("two"), line("three")))
            .distance("one", "two")
    };
    let single_pt: f64 = {
        let line = |text: &str| paragraph("", &run(text, ""));
        Lines::of(&format!("{}{}", line("one"), line("two"))).distance("one", "two")
    };
    let raised_single_pt: f64 = {
        let line = |text: &str| paragraph("", &run(text, UP));
        Lines::of(&format!("{}{}", line("one"), line("two"))).distance("one", "two")
    };
    assert!((pitch_pt("") - 0.75 * single_pt).abs() < 0.01);
    let raised_pt: f64 = pitch_pt(UP);
    assert!(
        (raised_pt - (raised_single_pt - 0.25 * single_pt)).abs() < 0.01,
        "{raised_pt}pt, {raised_single_pt}pt at single spacing"
    );
}

#[test]
fn styles_hand_the_position_down() {
    let styled: String = run("moved", r#"<w:rStyle w:val="Up"/>"#);
    assert_measured("", &styled, (5.0, 0.0, 5.0));
    let lines = Lines::of(&paragraph(
        r#"<w:pStyle w:val="UpParagraph"/>"#,
        &format!(
            "{}{}",
            run("moved", ""),
            run("line", r#"<w:position w:val="0"/><w:b/>"#)
        ),
    ));
    assert!((lines.distance("moved", "line") - 5.0).abs() < 0.01);
}

#[test]
fn a_raised_superscript_stands_that_much_higher() {
    let superscript: &str = r#"<w:vertAlign w:val="superscript"/>"#;
    let (_, _, plain_pt) = measured("", &run("moved", superscript));
    let (above_pt, _, raised_pt) = measured("", &run("moved", &format!("{UP}{superscript}")));
    assert!((raised_pt - plain_pt - 5.0).abs() < 0.01, "{raised_pt}pt");
    assert!((above_pt - 5.0).abs() < 0.01, "{above_pt}pt");
}

/// A cell and a table take the same lines as the text.
#[test]
fn a_cell_makes_room_too() {
    let cell = |moved: &str| {
        Lines::of(&format!(
            "<w:tbl><w:tblGrid><w:gridCol w:w=\"4000\"/></w:tblGrid><w:tr><w:tc>{}{}{}</w:tc></w:tr></w:tbl><w:p/>",
            paragraph("", &run("above", "")),
            paragraph("", &format!("{moved}{}", run("line", "<w:b/>"))),
            paragraph("", &run("below", "")),
        ))
    };
    let (plain, raised) = (cell(&run("moved", "")), cell(&run("moved", UP)));
    let above_pt: f64 = raised.distance("above", "line") - plain.distance("above", "line");
    let below_pt: f64 = raised.distance("line", "below") - plain.distance("line", "below");
    assert!((above_pt - 5.0).abs() < 0.01, "{above_pt}pt");
    assert!(below_pt.abs() < 0.01, "{below_pt}pt");
}

/// Only the line with the raised text is higher.
#[test]
fn the_other_lines_of_the_paragraph_keep_their_height() {
    let line_break: &str = "<w:r><w:br/></w:r>";
    let lines = Lines::of(&paragraph(
        "",
        &format!(
            "{}{line_break}{}{}{line_break}{}{line_break}{}",
            run("one", ""),
            run("moved", UP),
            run("two", "<w:b/>"),
            run("three", ""),
            run("four", "")
        ),
    ));
    let pitch_pt: f64 = lines.distance("three", "four");
    assert!((lines.distance("one", "two") - pitch_pt - 5.0).abs() < 0.01);
    assert!((lines.distance("two", "three") - pitch_pt).abs() < 0.01);
}

/// Arial of 10pt, raised by 10pt beside plain text, needs two lines of the grid.
#[test]
fn raised_text_is_centred_on_the_grid_with_the_text_beside_it() {
    const ARIAL: &str = r#"<w:rFonts w:ascii="Arial" w:hAnsi="Arial"/>"#;
    let raised: String = format!(r#"{ARIAL}<w:position w:val="20"/>"#);
    let lines = Lines::of(&format!(
        r#"{}{}{}<w:sectPr><w:docGrid w:type="lines" w:linePitch="360"/></w:sectPr>"#,
        paragraph("", &run("above", ARIAL)),
        paragraph(
            "",
            &format!(
                "{}{}",
                run("moved", &raised),
                run("line", &format!("{ARIAL}<w:b/>"))
            )
        ),
        paragraph("", &run("below", ARIAL)),
    ));
    for (from, to, word_pt) in [("above", "line", 31.9), ("line", "below", 22.1)] {
        let actual_pt: f64 = lines.distance(from, to);
        assert!(
            (actual_pt - word_pt).abs() < 0.3,
            "{from} to {to}: {actual_pt}pt, Word {word_pt}pt"
        );
    }
}

/// A picture stands on the baseline of its run, in a line of its own too.
#[test]
fn a_picture_is_raised_and_lowered_with_its_run() {
    const FIXTURE: &[u8] =
        include_bytes!("../../../../tests/fixtures/docx/issue-3036-raised-text.docx");
    let (document, _) = DocxParser
        .parse(FIXTURE, &ConvertOptions::default())
        .unwrap();
    let output = crate::render::typst_gen::generate_typst(&document).unwrap();
    let lines = Lines(
        crate::render::pdf::compiled_text_runs_with_images(&output.source, &output.images, 0)
            .unwrap(),
    );
    let bottoms_pt: Vec<f64> =
        crate::render::pdf::compiled_image_boxes(&output.source, &output.images, 0)
            .unwrap()
            .iter()
            .map(|picture| picture.corners[2].1)
            .collect();
    let [plain_pt, raised_pt, lowered_pt, alone_pt] = bottoms_pt[..] else {
        panic!("four pictures: {bottoms_pt:?}");
    };
    let baseline_pt: f64 = lines.baseline_pt("Pictures:");
    let below_pt: f64 = lines.baseline_pt("A plain line below a raised picture.");
    for (place, actual_pt, word_pt) in [
        ("plain", plain_pt - baseline_pt, 0.0),
        ("raised", raised_pt - baseline_pt, -5.0),
        ("lowered", lowered_pt - baseline_pt, 5.0),
        ("alone", below_pt - alone_pt, 14.3),
    ] {
        assert!(
            (actual_pt - word_pt).abs() < 0.3,
            "{place}: {actual_pt}pt, Word {word_pt}pt"
        );
    }
}
