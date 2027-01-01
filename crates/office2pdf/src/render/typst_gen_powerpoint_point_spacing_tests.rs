//! First baselines and line advances with `a:lnSpc/a:spcPts` (#2988).

use super::*;
use crate::internal::{Parser, PptxParser};
use crate::ir::TextBoxVerticalAlign::{self, Bottom, Center, Top};

fn check_baselines(doc: &Document, expected: &[f64]) {
    let fonts = [
        crate::bundled_fonts::selawik_fonts(),
        crate::bundled_fonts::noto_sans_fonts(),
        crate::bundled_fonts::noto_serif_fonts(),
    ]
    .concat();
    let context = crate::render::font_context::resolve_font_search_context_from_fonts(&fonts);
    let source = generate_typst_with_options_and_font_context(
        doc,
        &ConvertOptions::default(),
        Some(&context),
    )
    .unwrap()
    .source;
    let runs = crate::render::pdf::compiled_text_runs_with_fonts(&source, 0, &fonts).unwrap();
    let ys: Vec<f64> = runs.iter().map(|run| run.baseline_pt - 36.0).collect();
    assert_eq!(ys.len(), expected.len(), "{runs:?}");
    assert_eq!(runs[0].family, "Selawik");
    for (&actual, &target) in ys.iter().zip(expected) {
        assert!((actual - target).abs() < 0.01, "{ys:?} vs {expected:?}");
    }
}

#[test]
fn compressed_line_aligns_text_in_different_faces() {
    let deck = include_bytes!("../../../../tests/fixtures/pptx/issue-2988-exact-line-spacing.pptx");
    let (mut doc, _) = PptxParser.parse(deck, &ConvertOptions::default()).unwrap();
    let Page::Fixed(page) = &mut doc.pages[0] else {
        panic!("expected a slide")
    };
    // Keep the test independent of the three system fonts in the visual fixture.
    for (element, family) in page
        .elements
        .iter_mut()
        .zip(["Selawik", "Noto Sans", "Noto Serif"])
    {
        let FixedElementKind::TextBox(frame) = &mut element.kind else {
            panic!("expected a text box")
        };
        let Block::Paragraph(p) = &mut frame.content[0] else {
            panic!("expected a paragraph")
        };
        assert!(matches!(
            p.style.line_spacing,
            Some(LineSpacing::Exact(24.0))
        ));
        p.runs[0].style.font_family = Some(family.into());
    }
    check_baselines(&doc, &[18.0; 3]);
}

fn slide(size: f64, anchor: TextBoxVerticalAlign, heights: &[f64]) -> Document {
    let content = heights
        .iter()
        .map(|&height| {
            let Block::Paragraph(mut p) = make_paragraph("Report") else {
                unreachable!()
            };
            p.runs[0].style.font_size = Some(size);
            p.runs[0].style.font_family = Some("Selawik".into());
            p.style.line_spacing = Some(LineSpacing::Exact(height));
            Block::Paragraph(p)
        })
        .collect();
    make_doc(vec![make_fixed_page(
        480.0,
        300.0,
        vec![make_fixed_text_box(
            24.0,
            36.0,
            420.0,
            200.0,
            Insets::default(),
            anchor,
            content,
        )],
    )])
}

#[test]
fn expanded_lines_keep_their_height_at_each_anchor() {
    for (anchor, expected) in [
        (Top, [60.0, 140.0]),
        (Center, [80.0, 160.0]),
        (Bottom, [100.0, 180.0]),
    ] {
        check_baselines(&slide(36.0, anchor, &[80.0, 80.0]), &expected);
    }
}

#[test]
fn fixed_height_preserves_the_plain_descent_until_the_natural_line() {
    // Selawik's 2210:514 Win metrics leave 8.15pt under a 36pt run.
    // At the natural height of 43.20pt this still seats the baseline at 35pt.
    check_baselines(&slide(36.0, Top, &[36.0, 43.0, 43.2]), &[28.0, 71.0, 114.0]);
}

#[test]
fn one_hundredth_above_the_natural_height_uses_the_expanded_rule() {
    check_baselines(&slide(36.0, Top, &[43.21]), &[32.0]);
}

#[test]
fn fixed_height_rounds_each_position_after_adding_the_story_offset() {
    // The second baseline is 26.5 + 19.875 = 46.375. Rounding the seat first
    // would make that 46.5 and put every other line a point too low.
    check_baselines(&slide(18.0, Top, &[26.5; 4]), &[20.0, 46.0, 73.0, 99.0]);
}
