//! Header and footer tables with a picture, merged rows or another table in them take their
//! height above and below the body. Every place was read from an export of Word 16.118 for
//! Mac (issue #3031).
use super::*;

const FIXTURE: &[u8] =
    include_bytes!("../../../../tests/fixtures/docx/issue-3031-header-table-heights.docx");

/// Word's export rounds a line to 0.24pt.
const TOLERANCE_PT: f64 = 0.5;

/// Of each page the first and last line of the body with their baselines.
#[rustfmt::skip]
const BODIES: &[[(&str, f64); 2]] = &[
    [("Bodyofcase1", 117.8), ("Line2", 129.4)], // a picture alone
    [("Bodyofcase2", 120.0), ("Line2", 131.5)], // a picture and text on one line
    [("Bodyofcase3", 129.4), ("Line2", 140.9)], // a picture and a line below it
    [("Bodyofcase4", 117.8), ("Line2", 129.4)], // a picture merged over two short rows
    [("Bodyofcase5", 126.7), ("Line2", 138.2)], // text taller than the rows it covers
    [("Bodyofcase6", 115.9), ("Line2", 127.4)], // text lower than the rows it covers
    [("Bodyofcase7", 117.4), ("Line2", 128.9)], // a table between two lines
    [("Bodyofcase8", 137.8), ("Line2", 149.3)], // a row of at least 80pt
    [("Bodyofcase9", 117.8), ("Line2", 129.4)], // merged rows, the second of at least 40pt
    // Footer tables: a picture, and one merged over two short rows.
    [("Bodyofcase10", 56.9), ("Line16", 229.4)],
    [("Line17", 56.9), ("Line26", 160.3)],
    [("Bodyofcase11", 56.9), ("Line16", 229.4)],
    [("Line17", 56.9), ("Line26", 160.3)],
];

#[test]
fn the_body_clears_header_and_footer_tables_whatever_they_hold() {
    let (document, _) = DocxParser
        .parse(FIXTURE, &ConvertOptions::default())
        .unwrap();
    let output = crate::render::typst_gen::generate_typst(&document).unwrap();
    let mut misplaced: Vec<String> = Vec::new();
    for (index, body) in BODIES.iter().enumerate() {
        let mut runs = crate::render::pdf::compiled_text_runs_with_images(
            &output.source,
            &output.images,
            index,
        )
        .unwrap();
        runs.sort_by(|a, b| {
            (a.baseline_pt, a.left_pt)
                .partial_cmp(&(b.baseline_pt, b.left_pt))
                .unwrap()
        });
        let lines: Vec<(String, f64)> = runs
            .chunk_by(|a, b| (a.baseline_pt - b.baseline_pt).abs() < 0.01)
            .map(|line| {
                let text: String = line.iter().map(|run| run.text.replace(' ', "")).collect();
                (text, line[0].baseline_pt)
            })
            .filter(|(text, _)| text.starts_with("Line") || text.starts_with("Bodyofcase"))
            .collect();
        for (expected, found) in body.iter().zip([lines.first(), lines.last()]) {
            if !found.is_some_and(|(text, baseline_pt)| {
                text == expected.0 && (baseline_pt - expected.1).abs() <= TOLERANCE_PT
            }) {
                misplaced.push(format!(
                    "page {}: {found:?}, in Word {expected:?}",
                    index + 1
                ));
            }
        }
    }
    assert!(misplaced.is_empty(), "{misplaced:#?}");
}
