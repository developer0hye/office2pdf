//! Paragraphs with an indented first line and line breaks (`a:br`), in text boxes and in
//! the cells of a table. Measured in PowerPoint for Mac 16.118 (issue #2973).

use super::*;

const FIXTURE: &[u8] =
    include_bytes!("../../../../tests/fixtures/pptx/issue-2973-indented-line-breaks.pptx");

/// Where the letters of each line of the fixture start in PowerPoint.
const LINE_STARTS_PT: [(&str, f64); 23] = [
    // First line indented, first line hanging; at the left, centred, at the right.
    ("Berth one is closed.", 79.2),
    ("Use berth two.", 43.2),
    ("Pilots board", 385.2),
    ("at the outer buoy.", 421.2),
    ("Tugs wait", 173.3),
    ("at the north pier.", 128.5),
    ("Crane four", 493.0),
    ("is out of use.", 502.5),
    ("Gate six opens", 223.7),
    ("at seven.", 270.7),
    ("Fuel barge", 599.7),
    ("at quay nine.", 582.7),
    // Hanging without a left indent: the line stops at the edge of the box.
    ("Radio check", 43.2),
    ("on channel twelve.", 43.2),
    // A left indent and an indented first line, with two breaks.
    ("Fog signal", 457.2),
    ("every two minutes.", 421.2),
    ("Slow down.", 421.2),
    // The three cells of the table.
    ("First shift", 61.2),
    ("from six.", 43.2),
    ("Second shift", 259.2),
    ("from two.", 277.2),
    ("Night shift", 545.0),
    ("from ten.", 540.5),
];

#[test]
fn lines_of_indented_paragraphs_with_breaks_stand_where_powerpoint_puts_them() {
    let (document, _) = PptxParser
        .parse(FIXTURE, &ConvertOptions::default())
        .unwrap();
    let source = crate::render::typst_gen::generate_typst(&document).unwrap();
    let runs = crate::render::pdf::compiled_text_runs(&source.source, 0).unwrap();
    // Every word and every space is a run of its own.
    let slide_text: String = runs.iter().map(|run| run.text.as_str()).collect();
    for (text, expected_pt) in LINE_STARTS_PT {
        let offset: usize = slide_text
            .find(text)
            .unwrap_or_else(|| panic!("no {text:?} on the slide: {slide_text:?}"));
        let mut run_start: usize = 0;
        let start_pt: f64 = runs
            .iter()
            .find(|run| {
                let is_first_word: bool = run_start == offset;
                run_start += run.text.len();
                is_first_word
            })
            .unwrap_or_else(|| panic!("no run starts with {text:?}"))
            .left_pt;
        assert!(
            (start_pt - expected_pt).abs() < 0.5,
            "{text:?} starts at {start_pt:.2}pt, PowerPoint {expected_pt}pt"
        );
    }
}
