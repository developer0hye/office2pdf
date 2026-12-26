//! The body of each page starts below the header that the page shows, so the first page of a
//! `w:titlePg` section can start higher or lower than the pages after it. Every place was read
//! from an export of Word 16.118 for Mac (issue #2216).
use super::*;

const FIXTURE: &[u8] =
    include_bytes!("../../../../tests/fixtures/docx/issue-2216-first-page-headers.docx");

/// Word's export rounds a line to 0.24pt.
const TOLERANCE_PT: f64 = 0.5;

/// The first letters of a line without its spaces, its baseline and its left end.
type Line = (&'static str, f64, f64);

/// Of each page the first and last line of the header, the first line of the body in each
/// column, its last line, and the first line of the footer.
#[rustfmt::skip]
const PAGES: &[&[Line]] = &[
    // A header of one line on the first page, and of seven on the others.
    &[("Firstheader1", 45.4, 72.0), ("Section1line1", 81.4, 72.0), ("Section1line17", 265.4, 72.0)],
    &[("Defaultheader1", 45.4, 72.0), ("Defaultheader7", 114.2, 72.0), ("Section1line18", 125.8, 72.0), ("Section1line30", 263.8, 72.0)],
    // The other way round.
    &[("Firstheader1", 45.4, 72.0), ("Firstheader7", 114.2, 72.0), ("Section2line1", 125.8, 72.0), ("Section2line14", 275.3, 72.0)],
    &[("Defaultheader1", 45.4, 72.0), ("Section2line15", 81.4, 72.0), ("Section2line30", 253.9, 72.0)],
    // A table of 100pt on the first page, and of 60pt on the others.
    &[("Firsttable", 45.8, 72.7), ("Section3line1", 157.4, 72.0), ("Section3line11", 272.4, 72.0)],
    &[("Defaulttable", 45.8, 72.7), ("Section3line12", 117.4, 72.0), ("Section3line25", 266.9, 72.0)],
    &[("Defaulttable", 45.8, 72.7), ("Section3line26", 117.4, 72.0)],
    // The first header of the section before, and a table of 90pt.
    &[("Firsttable", 45.8, 72.7), ("Section4line1", 157.4, 72.0), ("Section4line11", 272.4, 72.0)],
    &[("Defaulttable", 45.8, 72.7), ("Section4line12", 147.4, 72.0), ("Section4line23", 273.8, 72.0)],
    &[("Defaulttable", 45.8, 72.7), ("Section4line24", 147.4, 72.0), ("Section4line30", 216.2, 72.0)],
    // Two columns, both of which start lower.
    &[("Firstheader1", 45.4, 72.0), ("Firstheader7", 114.2, 72.0), ("Section5line1", 125.8, 72.0), ("Section5line15", 125.8, 307.4), ("Section5line28", 275.3, 307.4)],
    &[("Defaultheader1", 45.4, 72.0), ("Section5line29", 81.4, 72.0), ("Section5line46", 81.4, 307.4), ("Section5line45", 265.4, 72.0)],
    // A default header of six lines, and on the first page one line and a footer of six lines there.
    &[("Firstheader1", 45.4, 72.0), ("Section6line1", 81.4, 72.0), ("Section6line15", 242.4, 72.0), ("Firstfooter1", 254.4, 72.0)],
    &[("Defaultheader1", 45.4, 72.0), ("Defaultheader6", 102.7, 72.0), ("Section6line16", 114.2, 72.0), ("Section6line24", 206.4, 72.0), ("Defaultfooter1", 311.8, 72.0)],
];

fn is_near(value: f64, expected: f64) -> bool {
    (value - expected).abs() <= TOLERANCE_PT
}

#[test]
fn the_body_starts_below_the_header_of_its_page() {
    let (document, _) = DocxParser
        .parse(FIXTURE, &ConvertOptions::default())
        .unwrap();
    let output = crate::render::typst_gen::generate_typst(&document).unwrap();
    let mut misplaced: Vec<String> = Vec::new();
    for (index, page) in PAGES.iter().enumerate() {
        let mut runs = crate::render::pdf::compiled_text_runs(&output.source, index).unwrap();
        runs.retain(|run| !run.text.trim().is_empty());
        runs.sort_by(|a, b| {
            (a.baseline_pt.round(), a.left_pt)
                .partial_cmp(&(b.baseline_pt.round(), b.left_pt))
                .unwrap()
        });
        let lines: Vec<(String, f64, f64)> = runs
            .chunk_by(|a, b| {
                // The second column is a line of its own.
                (a.baseline_pt - b.baseline_pt).abs() < 0.01 && b.left_pt - a.left_pt < 150.0
            })
            .map(|line| {
                let text: String = line.iter().map(|run| run.text.replace(' ', "")).collect();
                (text, line[0].baseline_pt, line[0].left_pt)
            })
            .collect();
        for (text, baseline_pt, left_pt) in *page {
            let place = lines.iter().find(|(line, _, _)| line == text);
            if !place.is_some_and(|(_, baseline, left)| {
                is_near(*baseline, *baseline_pt) && is_near(*left, *left_pt)
            }) {
                misplaced.push(format!(
                    "page {}: {text} at {:.1?}, in Word at {baseline_pt}",
                    index + 1,
                    place.map(|(_, baseline, left)| (*baseline, *left))
                ));
            }
        }
    }
    assert!(misplaced.is_empty(), "{misplaced:#?}");
}
