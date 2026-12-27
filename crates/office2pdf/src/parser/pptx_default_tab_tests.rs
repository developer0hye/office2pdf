//! Tabs without a stop of their own, in a deck that states no `defTabSz` (issue #2954).

use super::right_to_left_indent_tests::places_of;
use super::*;

const FIXTURE: &[u8] =
    include_bytes!("../../../../tests/fixtures/pptx/issue-2954-default-tabs.pptx");

/// The baseline of each text behind a tab in PowerPoint for Mac 16.118, the text, and its two
/// ends. The text of the boxes and of the table begins 40 or 380pt from the left of the slide.
const TEXTS_PT: [(f64, &str, f64, f64); 12] = [
    (97.9, "7:10", 112.0, 139.2),
    (97.9, "9:40", 184.0, 211.2),
    (114.0, "8:00", 112.0, 139.2),
    // The text before this tab goes on past the first two stops.
    (131.0, "8:30", 256.0, 283.2),
    // `defTabSz` of the paragraph: 36pt.
    (244.1, "6:00", 76.0, 103.2),
    // Two tabs in a row.
    (259.9, "24h", 184.0, 211.2),
    // Behind bullets the stops still count from the edge of the box.
    (97.9, "7:10", 452.0, 479.2),
    (97.9, "9:40", 524.0, 551.2),
    (114.0, "8:00", 524.0, 551.2),
    (131.0, "8:30", 596.0, 623.2),
    // In a table.
    (247.7, "6:00", 452.0, 479.2),
    (277.7, "24h", 524.0, 551.2),
];

#[test]
fn default_tab_stops_of_a_slide_are_72pt_apart() {
    let (document, _) = PptxParser
        .parse(FIXTURE, &ConvertOptions::default())
        .unwrap();
    let source = crate::render::typst_gen::generate_typst(&document).unwrap();
    let runs = crate::render::pdf::compiled_text_runs(&source.source, 0).unwrap();
    let wrong: Vec<String> = TEXTS_PT
        .into_iter()
        .filter(|&(baseline_pt, text, left_pt, right_pt)| {
            !places_of(&runs, baseline_pt, text)
                .iter()
                .any(|(start_pt, end_pt)| {
                    (start_pt - left_pt).abs() < 0.5 && (end_pt - right_pt).abs() < 1.0
                })
        })
        .map(|text| format!("{text:?}"))
        .collect();
    assert!(wrong.is_empty(), "{wrong:#?}");
}
