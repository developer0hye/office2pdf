//! Bulleted paragraphs with shading or a border (issue #3033). Every place was read from an
//! export of Word 16.118 for Mac.
use super::*;
use crate::render::pdf::{
    PaintedKind, PaintedPrimitive, PlacedTextRun, compiled_paint_sequence, compiled_text_runs,
};

const FIXTURE: &[u8] =
    include_bytes!("../../../../tests/fixtures/docx/issue-3033-framed-bullets.docx");

/// Word's export rounds each edge to 0.24pt, and `TODO(#3027)` a rule takes 0.5pt more room in it.
const TOLERANCE_PT: f64 = 0.9;

fn page() -> (Vec<PlacedTextRun>, Vec<PaintedPrimitive>) {
    let (document, _) = DocxParser
        .parse(FIXTURE, &ConvertOptions::default())
        .unwrap();
    let output = crate::render::typst_gen::generate_typst(&document).unwrap();
    (
        compiled_text_runs(&output.source, 0).unwrap(),
        compiled_paint_sequence(&output.source, &output.images, 0).unwrap(),
    )
}

fn assert_near(what: &str, value_pt: f64, word_pt: f64) {
    assert!(
        (value_pt - word_pt).abs() <= TOLERANCE_PT,
        "{what} is at {value_pt}, in Word at {word_pt}"
    );
}

fn baseline_of(runs: &[PlacedTextRun], text: &str) -> f64 {
    runs.iter()
        .find(|run| run.text.starts_with(text))
        .unwrap_or_else(|| panic!("no line starts with {text}"))
        .baseline_pt
}

#[test]
fn shading_goes_around_the_bullet_and_the_text() {
    let (_, paints) = page();
    let shade = typst::visualize::Color::from_u8(0xDD, 0xEB, 0xF7, 255);
    let fills: Vec<(f64, f64, f64, f64)> = paints
        .iter()
        .filter(|paint| paint.rectangle_fill.as_ref() == Some(&shade))
        .map(|paint| paint.bounds)
        .collect();
    // Three bullets, the second of them two lines high, and one of the second level.
    const AREAS: [(f64, f64, f64); 4] = [
        (70.6, 92.4, 103.9),
        (70.6, 103.9, 127.0),
        (70.6, 127.0, 138.5),
        (106.6, 138.5, 150.0),
    ];
    assert!(fills.len() >= AREAS.len(), "{fills:?}");
    for ((left, top, right, bottom), (word_left, word_top, word_bottom)) in fills.iter().zip(AREAS)
    {
        assert_near("the left edge", *left, word_left);
        assert_near("the right edge", *right, 524.4);
        assert_near("the top", *top, word_top);
        assert_near("the bottom", *bottom, word_bottom);
    }
}

#[test]
fn bullets_with_equal_borders_share_one_box() {
    let (runs, paints) = page();
    let sides: Vec<(f64, f64, f64, f64)> = paints
        .iter()
        .filter(|paint| paint.kind == PaintedKind::Shape)
        .map(|paint| paint.bounds)
        .collect();
    for (first, last) in [
        ("Open the gate", "Ring the bell"),
        ("Count the nets", "Count the lamps"),
        ("Lock the door", "Lock the door"),
    ] {
        let first_pt: f64 = baseline_of(&runs, first);
        let last_pt: f64 = baseline_of(&runs, last);
        for side_pt in [69.1, 525.8] {
            let mut parts: Vec<(f64, f64)> = sides
                .iter()
                .filter(|side| (side.0 - side_pt).abs() < 0.8 || (side.2 - side_pt).abs() < 0.8)
                .map(|side| (side.1, side.3))
                .filter(|(top, bottom)| *bottom > first_pt - 12.0 && *top < last_pt + 5.0)
                .collect();
            parts.sort_by(|a, b| a.partial_cmp(b).unwrap());
            assert!(!parts.is_empty(), "{first}: no line at {side_pt}");
            // Word's box of the bullet from the Symbol font starts 11.5pt above its baseline,
            // not 10.8pt; the tolerance takes the difference.
            assert_near("the top of the box", parts[0].0, first_pt - 10.8);
            let mut end_pt: f64 = parts[0].1;
            for (top, bottom) in parts {
                assert!(
                    top <= end_pt + 0.6,
                    "{first}: the line at {side_pt} ends at {end_pt}"
                );
                end_pt = end_pt.max(bottom);
            }
            assert_near("the bottom of the box", end_pt, last_pt + 3.6);
        }
    }
}

#[test]
fn a_framed_bullet_stands_where_one_without_a_frame_does() {
    let (runs, _) = page();
    for (text, bullet_pt, text_pt) in [
        ("Check the ropes", 72.0, 108.0),
        ("And the back door", 108.0, 144.0),
        ("Open the gate", 72.0, 108.0),
        ("Morning round", 72.0, 108.0),
        ("Lock the door", 72.0, 108.0),
    ] {
        let baseline_pt: f64 = baseline_of(&runs, text);
        let mut line: Vec<(f64, &str)> = runs
            .iter()
            .filter(|run| (run.baseline_pt - baseline_pt).abs() < 0.5)
            .filter(|run| !run.text.trim().is_empty())
            .map(|run| (run.left_pt, run.text.trim()))
            .collect();
        line.sort_by(|a, b| a.0.total_cmp(&b.0));
        assert!(["•", "–"].contains(&line[0].1), "{line:?}");
        assert_near("the bullet", line[0].0, bullet_pt);
        assert_near(text, line[1].0, text_pt);
    }
}
