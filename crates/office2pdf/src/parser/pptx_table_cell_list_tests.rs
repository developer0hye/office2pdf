//! The lines of lists in the table cells of a slide (issue #2987).

use super::right_to_left_indent_tests::places_of;
use super::*;

const FIXTURE: &[u8] =
    include_bytes!("../../../../tests/fixtures/pptx/issue-2987-table-cell-lists.pptx");

/// The baseline of each line in PowerPoint for Mac 16.118, where it starts, and its text
/// without spaces, cell by cell. The rows are as high as their longest cell.
const LINES_PT: [(f64, f64, &str); 23] = [
    // Two levels with `a:spcBef` of 8 and 4pt, the first of which has no effect.
    (59.5, 55.2, "Berthsthisweek"),
    (80.6, 82.2, "Eastquay"),
    (101.5, 82.2, "Westquayiscloseduntil"),
    (117.6, 82.2, "lateAugust"),
    (144.5, 55.2, "Fuelbarge"),
    // A list between plain paragraphs, with `a:spcAft` and `a:spcBef` of 4pt.
    (59.5, 257.2, "Openinghours"),
    (86.6, 275.2, "MondaytoFriday"),
    (109.7, 275.2, "Saturday"),
    (132.5, 257.2, "ThegateisshutonSunday."),
    // Numbers, 90% line spacing.
    (57.6, 477.2, "1.Checkthemoorings"),
    (77.5, 477.2, "2.Reporttotheharbour"),
    (94.6, 495.2, "officeonarrival"),
    (114.5, 477.2, "3.Takeonwater"),
    // 120% line spacing.
    (172.6, 55.2, "Pilots"),
    (195.6, 55.2, "Boardattheouterbuoy"),
    (218.6, 55.2, "southofthelight"),
    (241.7, 55.2, "Tugs"),
    // An empty item in the middle.
    (171.6, 275.2, "Channeltwelve"),
    (209.5, 275.2, "Channelnine"),
    // In the middle of the cell, the last item at the right.
    (187.9, 495.2, "Ferries"),
    (206.9, 495.2, "Barges"),
    (225.8, 635.0, "Yachts"),
    // The next row.
    (266.9, 55.2, "Oneitem"),
];

const SPACED_LINES_FIXTURE: &[u8] =
    include_bytes!("../../../../tests/fixtures/pptx/issue-2987-spaced-cell-lines.pptx");

/// The same for two tables whose rows are as high as their text. Its line spacing differs
/// from row to row, from 90 to 200%.
const SPACED_LINES_PT: [(f64, f64, &str); 21] = [
    (39.6, 27.2, "One"),
    (67.0, 27.2, "One"),
    (100.1, 27.2, "One"),
    (127.4, 27.2, "Boardattheouterbuoy"),
    (150.5, 27.2, "southofthelightandwait"),
    (183.6, 27.2, "Boardattheouterbuoy"),
    (211.7, 27.2, "southofthelightandwait"),
    (240.0, 27.2, "First"),
    (261.8, 27.2, "Last"),
    (39.6, 257.2, "First"),
    (59.5, 257.2, "Last"),
    (92.9, 257.2, "First"),
    (116.9, 257.2, "Last"),
    (141.8, 257.2, "Boardattheouterbuoy"),
    (158.9, 257.2, "southofthelightandwait"),
    (186.5, 257.2, "First"),
    (221.5, 257.2, "Last"),
    (261.8, 257.2, "One"),
    (295.4, 257.2, "Boardattheouter"),
    (327.4, 257.2, "buoysouthofthelight"),
    (358.3, 257.2, "andwait"),
];

/// The lines of `expected` that the first slide of `fixture` does not have within half a
/// point sideways, or where [`places_of`] does not find them.
fn missing_lines(fixture: &[u8], expected: &[(f64, f64, &str)]) -> Vec<String> {
    let (document, _) = PptxParser
        .parse(fixture, &ConvertOptions::default())
        .unwrap();
    let source = crate::render::typst_gen::generate_typst(&document).unwrap();
    let runs = crate::render::pdf::compiled_text_runs(&source.source, 0).unwrap();
    expected
        .iter()
        .filter(|&&(baseline_pt, left_pt, text)| {
            !places_of(&runs, baseline_pt, text)
                .iter()
                .any(|(start_pt, _)| (start_pt - left_pt).abs() < 0.5)
        })
        .map(|line| format!("{line:?}"))
        .collect()
}

#[test]
fn lists_in_table_cells_have_the_lines_of_powerpoint() {
    let missing: Vec<String> = missing_lines(FIXTURE, &LINES_PT);
    assert!(missing.is_empty(), "{missing:#?}");
}

#[test]
fn only_the_last_line_of_a_cell_leaves_out_added_line_spacing() {
    let missing: Vec<String> = missing_lines(SPACED_LINES_FIXTURE, &SPACED_LINES_PT);
    assert!(missing.is_empty(), "{missing:#?}");
}
