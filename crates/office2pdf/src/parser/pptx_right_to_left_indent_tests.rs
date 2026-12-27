//! Where the lines of a slide paragraph with `rtl="1"` start and end (issue #2991).

use super::*;
use crate::render::pdf::PlacedTextRun;

const FIXTURE: &[u8] =
    include_bytes!("../../../../tests/fixtures/pptx/issue-2991-right-to-left-indents.pptx");

/// The end of a line that stands at its place whatever the widths of the letters are.
#[derive(Debug, Clone, Copy)]
enum Edge {
    Left(f64),
    Right(f64),
    /// Both ends of a centred or stretched line.
    Both(f64, f64),
}
use Edge::{Both, Left, Right};

/// The first baseline of a line, its text without spaces, and its place in PowerPoint for Mac
/// 16.118. The upper left, lower left, upper right and lower right box and the table. The
/// text of a box starts 30 or 380pt from the left of the slide and is 310pt wide.
const LINES_PT: [(f64, &str, Edge); 39] = [
    // Bullets on two levels, `marL` 27 and 63pt, `indent` -27pt.
    (31.0, "•", Right(340.0)),
    (73.0, "•", Right(304.0)),
    (96.0, "•", Right(340.0)),
    (115.0, "westsidequay", Right(313.0)),
    (139.0, "Tugswaitatquaynine", Right(313.0)),
    (139.0, "•", Right(340.0)),
    (162.0, "•", Right(304.0)),
    // Plain paragraphs, `marL` 36pt, `indent` 0, -27 and 27pt, the last two with a line break.
    (256.1, "Liftsaboveninetonnesmovetothe", Right(304.0)),
    (275.0, "westsidequay", Right(304.0)),
    (298.1, "Liftsaboveninetonnesmovetothewest", Right(331.0)),
    (317.0, "sidequay", Right(304.0)),
    (340.1, "Liftsaboveninetonnesmoveto", Right(277.0)),
    (360.0, "thewestsidequay", Right(304.0)),
    (383.0, "Pilotsboard", Right(331.0)),
    (402.0, "attheouterbuoy", Right(304.0)),
    (425.0, "Pilotsboard", Both(111.3, 195.7)),
    (444.0, "attheouterbuoy", Both(106.9, 227.2)),
    // Numbers at the right, left and middle, and justified. The markers at the left and in the
    // middle are left out: PowerPoint puts the space after the last word of the line between
    // the text and the marker, too.
    (31.0, ".1", Right(690.0)),
    (54.0, ".2", Right(690.0)),
    (73.0, "westsidequay", Right(663.0)),
    (96.0, "Liftsaboveninetonnesmovetothe", Left(380.0)),
    (115.0, "westsidequay", Left(380.0)),
    (157.9, "westsidequay", Both(468.6, 574.4)),
    (181.0, "Liftsaboveninetonnesmovetothe", Left(380.0)),
    (181.0, ".5", Right(690.0)),
    (199.9, "westsidequay", Right(663.0)),
    // At the left with a bullet and without, justified, with no `algn`, and with a line break.
    (256.1, "Liftsaboveninetonnesmovetothe", Left(380.0)),
    (275.0, "westsidequay", Left(380.0)),
    (298.1, "Liftsaboveninetonnesmovetothe", Left(380.0)),
    (317.0, "westsidequay", Left(380.0)),
    (340.1, "Liftsaboveninetonnesmovetothe", Both(380.0, 654.0)),
    (360.0, "westsidequay", Right(654.0)),
    (383.0, "Nosideisstated", Left(380.0)),
    (406.1, "Pilotsboard", Left(380.0)),
    (425.0, "attheouterbuoy", Left(380.0)),
    // Table cells: `marL` 36 and `indent` 0pt, 36 and -20pt. The list in the first cell has not
    // PowerPoint's line height (issue #2987).
    (487.7, "Berthplanforthewhole", Right(426.2)),
    (503.5, "monthofMay", Right(426.2)),
    (487.7, "Berthplanforthewhole", Right(666.2)),
    (503.5, "monthofMay", Right(646.2)),
];

/// The places on the line at `baseline_pt` where `text` stands, as its left and right ends.
pub(super) fn places_of(runs: &[PlacedTextRun], baseline_pt: f64, text: &str) -> Vec<(f64, f64)> {
    let mut line: Vec<&PlacedTextRun> = runs
        .iter()
        .filter(|run| (run.baseline_pt - baseline_pt).abs() < 2.0 && !run.text.trim().is_empty())
        .collect();
    line.sort_by(|a, b| a.left_pt.total_cmp(&b.left_pt));
    let mut places: Vec<(f64, f64)> = Vec::new();
    for start in 0..line.len() {
        let mut seen = String::new();
        for run in &line[start..] {
            seen.extend(
                run.text
                    .chars()
                    .filter(|character| !character.is_whitespace()),
            );
            if seen == text {
                places.push((line[start].left_pt, run.ink_end_pt));
            }
            if !text.starts_with(&seen) {
                break;
            }
        }
    }
    places
}

#[test]
fn right_to_left_paragraphs_count_their_margin_from_the_right() {
    let (document, _) = PptxParser
        .parse(FIXTURE, &ConvertOptions::default())
        .unwrap();
    let source = crate::render::typst_gen::generate_typst(&document).unwrap();
    let runs = crate::render::pdf::compiled_text_runs(&source.source, 0).unwrap();
    let is_near = |place: f64, expected: f64| (place - expected).abs() < 1.0;
    let mut wrong: Vec<String> = Vec::new();
    for (baseline_pt, text, edge) in LINES_PT {
        let places = places_of(&runs, baseline_pt, text);
        let is_there: bool = places.iter().any(|&(left_pt, right_pt)| match edge {
            Left(left) => is_near(left_pt, left),
            Right(right) => is_near(right_pt, right),
            Both(left, right) => is_near(left_pt, left) && is_near(right_pt, right),
        });
        if !is_there {
            wrong.push(format!(
                "{text:?} on {baseline_pt} at {places:.1?}, PowerPoint {edge:?}"
            ));
        }
    }
    assert!(wrong.is_empty(), "{wrong:#?}");
}
