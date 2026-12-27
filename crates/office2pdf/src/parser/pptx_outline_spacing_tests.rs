//! The space between the paragraphs of a text box: outlines of several levels, plain
//! paragraphs beside them, numbering, and paragraphs with their own alignment. Measured in
//! PowerPoint for Mac 16.118 (issue #2984).

use super::*;

const FIXTURE: &[u8] =
    include_bytes!("../../../../tests/fixtures/pptx/issue-2984-outline-spacing.pptx");

/// Where the text of each line of the fixture starts in PowerPoint, and its baseline. The
/// markers are left out.
const LINES_PT: [(&str, f64, f64); 25] = [
    // 18, 16 and 14pt with `a:spcBef` of 10 and 5pt.
    ("Harbour works this summer", 48.0, 43.0),
    ("The east quay is closed", 84.0, 67.0),
    ("Cranes three and four", 84.0, 91.0),
    ("replaced", 84.0, 110.9),
    ("Lifts above ten tonnes", 120.0, 133.0),
    ("west quay", 120.0, 150.0),
    ("Ferries use the outer pier", 48.0, 180.0),
    ("Timetables follow in May", 48.0, 211.9),
    // 90% line spacing, gaps on both sides, dashes, and an item at the right.
    ("Pilots", 398.0, 40.1),
    ("Board at the outer buoy", 434.0, 65.0),
    ("south of the light", 434.0, 82.1),
    ("Call on channel twelve", 434.0, 107.0),
    ("Tugs", 398.0, 136.1),
    ("Two at all times", 579.8, 160.1),
    ("Fuel barge at quay nine", 398.0, 188.9),
    // Numbers on two levels.
    ("Check the moorings", 48.0, 302.9),
    ("Bow and stern lines", 84.0, 325.9),
    ("Fenders on the quay side", 84.0, 349.0),
    ("Report to the harbour office", 48.0, 379.0),
    ("Name and draught", 84.0, 402.0),
    ("Take on water", 48.0, 431.0),
    // Plain paragraphs around a list, at the bottom of the box.
    ("Opening hours", 380.0, 396.0),
    ("The office is open every day.", 380.0, 430.1),
    ("Monday to Friday", 398.0, 458.9),
    ("Outside these hours", 380.0, 511.0),
];

#[test]
fn paragraphs_of_an_outline_stand_where_powerpoint_puts_them() {
    let (document, _) = PptxParser
        .parse(FIXTURE, &ConvertOptions::default())
        .unwrap();
    let source = crate::render::typst_gen::generate_typst(&document).unwrap();
    let runs = crate::render::pdf::compiled_text_runs(&source.source, 0).unwrap();
    // Every word and every space is a run of its own.
    let slide_text: String = runs.iter().map(|run| run.text.as_str()).collect();
    let mut wrong: Vec<String> = Vec::new();
    for (text, left_pt, baseline_pt) in LINES_PT {
        let offset: usize = slide_text
            .find(text)
            .unwrap_or_else(|| panic!("no {text:?} on the slide: {slide_text:?}"));
        let mut run_start: usize = 0;
        let first_word = runs
            .iter()
            .find(|run| {
                let is_first_word: bool = run_start == offset;
                run_start += run.text.len();
                is_first_word
            })
            .unwrap_or_else(|| panic!("no run starts with {text:?}"));
        // PowerPoint rounds the baselines of a slide to whole points.
        if (first_word.left_pt - left_pt).abs() > 0.5
            || (first_word.baseline_pt - baseline_pt).abs() > 1.2
        {
            wrong.push(format!(
                "{text:?} at ({:.1}, {:.1}), PowerPoint ({left_pt}, {baseline_pt})",
                first_word.left_pt, first_word.baseline_pt
            ));
        }
    }
    assert!(wrong.is_empty(), "{wrong:#?}");
    assert!(slide_text.contains("2. Report") && slide_text.contains("3. Take"));
}
