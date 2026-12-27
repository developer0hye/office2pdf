//! Lines of a header or footer that differ in size (issue #2328).
use super::horizontal_rule_tests::build_docx_with_header_and_footer;
use super::*;
use crate::ir::HeaderFooterParagraph;

const FIXTURE: &[u8] =
    include_bytes!("../../../../tests/fixtures/docx/issue-2328-header-line-sizes.docx");

/// Word's export rounds a line to 0.24pt.
const TOLERANCE_PT: f64 = 0.25;

/// The first words of each line of page 1 and its baseline, read from an export of Word
/// 16.118 for Mac.
#[rustfmt::skip]
const LINES: &[(&str, f64)] = &[
    ("Patients who return", 46.3), // 11pt
    ("Questionnaire of", 63.6),    // 16pt
    ("Please fill in", 75.4),      // 9pt, wrapped, then a tab of 20pt over a mark of 14pt
    ("Reception desk", 115.2),     // 12pt with a tab of 20pt
    ("Name and date", 139.4),      // the body, which the header pushes down
    ("Signature", 185.3),
    ("Harbour clinic", 767.5),     // 18pt, the footer
    ("Open on working", 780.0),    // 9pt with a tab of 14pt
    ("Thank you", 794.2),          // 13pt
    ("Page 1", 804.2),             // 8pt
];

#[test]
fn stories_with_lines_of_different_sizes_stand_as_in_word() {
    let (document, _) = DocxParser
        .parse(FIXTURE, &ConvertOptions::default())
        .unwrap();
    let source: String = crate::render::typst_gen::generate_typst(&document)
        .unwrap()
        .source;
    let runs = crate::render::pdf::compiled_text_runs(&source, 0).unwrap();
    if runs.iter().any(|run| run.family != "Arial") {
        return; // Word's places are those of Arial, which this host does not have.
    }
    let misplaced: Vec<String> = LINES
        .iter()
        .filter_map(|(text, baseline_pt)| {
            let drawn: Option<f64> = runs
                .iter()
                .find(|run| run.text.starts_with(text))
                .map(|run| run.baseline_pt);
            (!drawn.is_some_and(|drawn| (drawn - baseline_pt).abs() <= TOLERANCE_PT))
                .then(|| format!("{text}: {drawn:?}, in Word {baseline_pt}"))
        })
        .collect();
    assert!(misplaced.is_empty(), "{misplaced:#?}");
}

/// The mark is recorded where the last line holds nothing that gives it a height.
#[test]
fn an_open_last_line_of_a_story_paragraph_keeps_the_size_of_its_mark() {
    let mark_size = |runs: &str| -> Option<f64> {
        let paragraph =
            format!(r#"<w:p><w:pPr><w:rPr><w:sz w:val="28"/></w:rPr></w:pPr>{runs}</w:p>"#);
        let (document, _) = DocxParser
            .parse(
                &build_docx_with_header_and_footer(&paragraph, "<w:p/>"),
                &ConvertOptions::default(),
            )
            .unwrap();
        let Page::Flow(page) = &document.pages[0] else {
            panic!("a document has flow pages");
        };
        let story: &[HeaderFooterParagraph] = &page.header.as_ref().unwrap().paragraphs;
        story[0]
            .style
            .paragraph_mark_text_style
            .as_ref()
            .and_then(|mark| mark.font_size)
    };
    let run = |content: &str| format!("<w:r>{content}</w:r>");
    let (text, tab) = (run("<w:t>text</w:t>"), run("<w:tab/>"));
    let (spaces, line_break) = (run(r#"<w:t xml:space="preserve">  </w:t>"#), run("<w:br/>"));
    for open in [
        tab.clone(),
        spaces.clone(),
        text.clone() + &line_break,
        text.clone() + &line_break + &tab,
    ] {
        assert_eq!(mark_size(&open), Some(14.0), "{open}");
    }
    for closed in [
        text.clone(),
        text.clone() + &tab,
        tab + &line_break + &text,
        run("<w:t>\u{a0}</w:t>"),
    ] {
        assert_eq!(mark_size(&closed), None, "{closed}");
    }
}
