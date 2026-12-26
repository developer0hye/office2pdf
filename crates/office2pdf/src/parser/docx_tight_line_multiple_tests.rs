//! Lines whose `w:spacing w:line` is less than 240 of 240ths (`w:lineRule="auto"`), in the
//! text and in table cells (issues #2374 and #2375), and the pictures anchored to such
//! lines and to others in cells (issue #3022).
use super::*;

const FIXTURE: &[u8] =
    include_bytes!("../../../../tests/fixtures/docx/issue-2374-tight-line-multiples.docx");

/// Word's export rounds each line to 0.24pt.
const TOLERANCE_PT: f64 = 0.7;

/// The baselines of each page, read from an export of Word 16.118 for Mac.
#[rustfmt::skip]
const BASELINES_PT: [&[f64]; 5] = [
    // Three paragraphs of Arial 11pt at 228, 192 and 240.
    &[81.8, 93.8, 105.8, 116.2, 126.2, 136.6, 148.6, 161.3, 174.0],
    // 10 and 20pt on one line at 200, an empty paragraph at 120, and text at 216.
    &[87.6, 99.1, 108.7, 125.8, 137.0],
    // Rows of one and two paragraphs at 228 and a wrapped one at 180, and the text below.
    &[81.6, 92.9, 103.9, 113.3, 121.9, 133.0, 144.0],
    // Two paragraphs of 14pt at 200 in rows of 60pt, at the top, in the middle, at the bottom.
    &[83.5, 97.0, 160.6, 174.0, 237.6, 251.0],
    // Rows of two paragraphs: 11pt, 24pt at 168, 11pt at 360, 24pt with 6pt above each, and
    // 11pt in lines of at least 40pt.
    &[82.8, 95.3, 114.0, 133.2, 147.8, 166.8, 204.5, 238.1, 281.3, 321.1, 334.3],
];

/// The top of the picture anchored to the second paragraph of each row of the last page.
const PICTURE_TOPS_PT: [f64; 5] = [85.15, 117.62, 156.41, 209.48, 283.58];

#[test]
fn a_multiple_below_one_tightens_the_lines_as_in_word() {
    let (document, _) = DocxParser
        .parse(FIXTURE, &ConvertOptions::default())
        .unwrap();
    let output = crate::render::typst_gen::generate_typst(&document).unwrap();
    for (index, expected) in BASELINES_PT.iter().enumerate() {
        let runs = crate::render::pdf::compiled_text_runs_with_images(
            &output.source,
            &output.images,
            index,
        )
        .unwrap();
        let mut baselines: Vec<f64> = runs
            .iter()
            .filter(|run| !run.text.trim().is_empty())
            .map(|run| run.baseline_pt)
            .collect();
        baselines.sort_by(f64::total_cmp);
        baselines.dedup_by(|a, b| (*a - *b).abs() < 0.01);
        let is_same: bool = baselines.len() == expected.len()
            && baselines
                .iter()
                .zip(*expected)
                .all(|(ours, words)| (ours - words).abs() <= TOLERANCE_PT);
        assert!(
            is_same,
            "page {}: {baselines:.1?}, in Word {expected:?}",
            index + 1
        );
    }
    let mut tops: Vec<f64> =
        crate::render::pdf::compiled_image_boxes(&output.source, &output.images, 4)
            .unwrap()
            .into_iter()
            .map(|picture| picture.corners[0].1)
            .collect();
    tops.sort_by(f64::total_cmp);
    assert!(
        tops.len() == PICTURE_TOPS_PT.len()
            && tops
                .iter()
                .zip(PICTURE_TOPS_PT)
                .all(|(ours, words)| (ours - words).abs() <= TOLERANCE_PT),
        "{tops:.1?}, in Word {PICTURE_TOPS_PT:?}"
    );
}
