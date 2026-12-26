//! Bordered and shaded paragraphs whose first line hangs out to the left, as a numbered
//! paragraph's usually does (issue #2318). Every place was read from an export of Word 16.118 for Mac.
use super::*;
use crate::render::pdf::{
    PaintedKind, PaintedPrimitive, compiled_paint_sequence, compiled_text_runs,
};

const FIXTURE: &[u8] =
    include_bytes!("../../../../tests/fixtures/docx/issue-2318-framed-hanging-paragraphs.docx");

/// Word's export rounds each edge to 0.24pt.
const TOLERANCE_PT: f64 = 0.7;

/// `TODO(#3027)` Word gives a rule its whole width, 1pt here, and we half of it, so what comes
/// after a rule stands that much higher.
const MISSING_HALF_RULE_PT: f64 = 0.5;

/// Left, right, top and bottom.
type Edges = (f64, f64, f64, f64);

/// The middle of the four lines of each box, by page.
#[rustfmt::skip]
const BOXES: &[&[Edges]] = &[
    &[
        // Three points without a gap, and two with one.
        (69.1, 525.8, 92.9, 130.6), (69.1, 525.8, 274.1, 306.2),
        // A first line further in does not move the edge.
        (105.1, 525.8, 439.2, 465.1),
    ],
    &[
        // One box, because both frames start at the same place.
        (87.1, 525.8, 90.0, 122.2),
        (87.1, 525.8, 146.6, 160.8), (105.1, 525.8, 168.0, 182.4),
        (87.1, 507.8, 207.1, 221.3), (87.1, 525.8, 228.5, 242.9),
        (87.1, 507.8, 267.6, 299.5), (87.1, 525.8, 324.0, 356.2),
        // An empty paragraph.
        (87.1, 525.8, 409.4, 423.8),
    ],
    &[],
];

/// Areas without a border that are shaded without a gap, by page.
#[rustfmt::skip]
const SHADES: &[&[Edges]] = &[
    &[
        (70.6, 524.4, 151.4, 197.5),
        (70.6, 524.4, 326.9, 344.2), (106.6, 524.4, 344.2, 378.7),
        (97.7, 524.4, 411.6, 434.6), (88.6, 452.4, 469.7, 492.7),
    ],
    // The empty paragraph, and the one that goes on behind a page break without its first line.
    &[(88.6, 524.4, 377.0, 388.6), (88.6, 524.4, 447.8, 459.4)],
    &[(88.6, 524.4, 72.0, 83.5)],
];

#[rustfmt::skip]
const BASELINES: &[&[f64]] = &[
    &[
        87.4, 103.7, 115.4, 127.0, 146.4, 160.8, 172.3, 183.8, 195.4, 212.9, 230.4, 247.9, 265.4,
        284.9, 302.4, 322.1, 336.2, 353.5, 370.8, 394.1, 405.6, 421.0, 432.5, 450.0, 461.5, 479.0,
        490.6, 508.1, 522.5, 534.0, 551.5,
    ],
    &[
        81.4, 100.8, 118.6, 138.0, 157.4, 178.8, 198.5, 217.9, 239.3, 259.0, 278.4, 295.9, 315.4,
        334.8, 352.6, 372.0, 403.9, 439.9, 457.2,
    ],
    &[81.4, 98.9],
];

fn fixture_source() -> crate::render::typst_gen::TypstOutput {
    let (document, _) = DocxParser
        .parse(FIXTURE, &ConvertOptions::default())
        .unwrap();
    crate::render::typst_gen::generate_typst(&document).unwrap()
}

fn shade_color() -> typst::visualize::Color {
    typst::visualize::Color::from_u8(0xDD, 0xEB, 0xF7, 255)
}

/// Whether a line or an edge stands where Word puts it on `page`, but for the missing halves of
/// the rules above it.
fn is_near(value_pt: f64, page: usize, word_pt: f64) -> bool {
    let rules: usize = BOXES[page]
        .iter()
        .map(|&(_, _, top_pt, bottom_pt)| {
            usize::from(top_pt <= word_pt) + usize::from(bottom_pt < word_pt)
        })
        .sum();
    let expected_pt: f64 = word_pt - rules as f64 * MISSING_HALF_RULE_PT;
    (value_pt - expected_pt).abs() <= TOLERANCE_PT
}

/// Where the areas from a top to a bottom end together, if the first starts near `start_pt` and
/// no gap parts them.
fn end_of_joined_areas(mut areas: Vec<(f64, f64)>, page: usize, start_pt: f64) -> Option<f64> {
    areas.sort_by(|a, b| a.partial_cmp(b).unwrap());
    let mut end_pt: Option<f64> = None;
    for (top_pt, bottom_pt) in areas {
        match end_pt {
            None if is_near(top_pt, page, start_pt) => end_pt = Some(bottom_pt),
            Some(end) if top_pt <= end + 0.6 => end_pt = Some(end.max(bottom_pt)),
            _ => {}
        }
    }
    end_pt
}

#[test]
fn paragraphs_with_a_frame_and_a_hanging_line_stand_where_word_puts_them() {
    let output = fixture_source();
    for (page, expected) in BASELINES.iter().enumerate() {
        let mut baselines: Vec<f64> = compiled_text_runs(&output.source, page)
            .unwrap()
            .iter()
            .filter(|run| !run.text.trim().is_empty())
            .map(|run| run.baseline_pt)
            .collect();
        baselines.sort_by(f64::total_cmp);
        baselines.dedup_by(|a, b| (*a - *b).abs() < 0.5);
        assert_eq!(
            baselines.len(),
            expected.len(),
            "page {page}: {baselines:?}"
        );
        for (baseline, expected) in baselines.iter().zip(*expected) {
            assert!(
                is_near(*baseline, page, *expected),
                "page {page}: {baselines:?}"
            );
        }
    }
}

#[test]
fn a_border_starts_at_the_hanging_line_and_goes_around_the_whole_group() {
    let output = fixture_source();
    // Typst draws the sides of a border that differ as outlines, whose paint is not known here,
    // so every shape counts that is not a plain shade.
    let is_part_of_a_border = |paint: &PaintedPrimitive| {
        paint.kind == PaintedKind::Shape && paint.rectangle_fill.as_ref() != Some(&shade_color())
    };
    for (page, boxes) in BOXES.iter().enumerate() {
        let paints: Vec<PaintedPrimitive> =
            compiled_paint_sequence(&output.source, &output.images, page)
                .unwrap()
                .into_iter()
                .filter(is_part_of_a_border)
                .collect();
        for &(left_pt, right_pt, top_pt, bottom_pt) in *boxes {
            for side_pt in [left_pt, right_pt] {
                let end_pt: Option<f64> = end_of_joined_areas(
                    paints
                        .iter()
                        .map(|paint| paint.bounds)
                        .filter(|bounds| {
                            (bounds.0 - side_pt).abs() < 0.8 || (bounds.2 - side_pt).abs() < 0.8
                        })
                        .map(|bounds| (bounds.1, bounds.3))
                        .collect(),
                    page,
                    top_pt,
                );
                assert!(
                    end_pt.is_some_and(|end_pt| is_near(end_pt, page, bottom_pt)),
                    "page {page}: the line at {side_pt} from {top_pt} ends at {end_pt:?}, not at \
                     {bottom_pt}"
                );
            }
        }
        let edges_pt: Vec<f64> = boxes.iter().flat_map(|edges| [edges.0, edges.1]).collect();
        for paint in &paints {
            for side_pt in [paint.bounds.0, paint.bounds.2] {
                // The inner side of a rule stands its width, 1pt, away from the edge.
                assert!(
                    edges_pt
                        .iter()
                        .any(|edge_pt| (side_pt - edge_pt).abs() < 1.3),
                    "page {page}: a piece of a border stands at {:?}",
                    paint.bounds
                );
            }
        }
    }
}

#[test]
fn shading_starts_at_the_hanging_line() {
    let output = fixture_source();
    for (page, shades) in SHADES.iter().enumerate() {
        let fills: Vec<(f64, f64, f64, f64)> =
            compiled_paint_sequence(&output.source, &output.images, page)
                .unwrap()
                .iter()
                .filter(|paint| paint.rectangle_fill.as_ref() == Some(&shade_color()))
                .map(|paint| paint.bounds)
                .collect();
        for &(left_pt, right_pt, top_pt, bottom_pt) in *shades {
            let end_pt: Option<f64> = end_of_joined_areas(
                fills
                    .iter()
                    .filter(|bounds| {
                        (bounds.0 - left_pt).abs() < 0.8 && (bounds.2 - right_pt).abs() < 0.8
                    })
                    .map(|bounds| (bounds.1, bounds.3))
                    .collect(),
                page,
                top_pt,
            );
            assert!(
                end_pt.is_some_and(|end_pt| is_near(end_pt, page, bottom_pt)),
                "page {page}: the shade from {left_pt} to {right_pt} at {top_pt} ends at \
                 {end_pt:?}, not at {bottom_pt}: {fills:?}"
            );
        }
    }
}
