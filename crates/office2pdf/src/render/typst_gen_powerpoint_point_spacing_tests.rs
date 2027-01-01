//! First baselines and line advances with `a:lnSpc/a:spcPts` (#2988, #3168).

use super::*;
use crate::internal::{Parser, PptxParser};
use crate::ir::TextBoxVerticalAlign::{self, Bottom, Center, Top};

fn placed_text(doc: &Document, top_pt: f64) -> Vec<(String, f64)> {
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
    assert_eq!(runs[0].family, "Selawik");
    runs.into_iter()
        .map(|run| (run.text, run.baseline_pt - top_pt))
        .collect()
}

fn check_baselines(doc: &Document, expected: &[f64]) {
    let ys: Vec<f64> = placed_text(doc, 36.0).into_iter().map(|(_, y)| y).collect();
    assert_eq!(ys.len(), expected.len(), "{ys:?}");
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

/// The three 66pt boxes use 18/12, 12/18 and 18/18pt text on either side of a break.
fn mixed_breaks(height_pt: f64, anchor: TextBoxVerticalAlign) -> Document {
    let deck = include_bytes!("../../../../tests/fixtures/pptx/issue-3168-mixed-breaks.pptx");
    let (mut doc, _) = PptxParser.parse(deck, &ConvertOptions::default()).unwrap();
    let Page::Fixed(page) = &mut doc.pages[0] else {
        panic!("expected a slide")
    };
    for element in &mut page.elements {
        let FixedElementKind::TextBox(frame) = &mut element.kind else {
            panic!("expected a text box")
        };
        frame.vertical_align = anchor;
        let Block::Paragraph(p) = &mut frame.content[0] else {
            panic!("expected a paragraph")
        };
        assert!(matches!(
            p.style.line_spacing,
            Some(LineSpacing::Exact(18.0))
        ));
        p.style.line_spacing = Some(LineSpacing::Exact(height_pt));
        for run in &mut p.runs {
            run.style.font_family = Some("Selawik".into());
        }
    }
    doc
}

fn check_labels(doc: &Document, expected: &[f64]) {
    // Typst can place a space and the words on either side as separate runs.
    let labels = [
        "Class A", "Room 1", "Class B", "Room 2", "Class C", "Room 3",
    ];
    let runs = placed_text(doc, 24.0);
    assert!(expected.len() <= labels.len());
    let mut actual = runs.iter().flat_map(|(s, y)| s.chars().map(|c| (c, *y)));
    for (label, &target) in labels.iter().zip(expected) {
        for ch in label.chars() {
            let (c, y) = actual.next().expect("missing character");
            assert_eq!(c, ch, "{runs:?}");
            assert!(
                (y - target).abs() < 0.01,
                "{label} at {y}, expected {target} in {runs:?}"
            );
        }
    }
    assert_eq!(actual.next(), None);
}

#[test]
fn exact_height_survives_a_break_in_either_size_order() {
    check_labels(
        &mixed_breaks(18.0, Top),
        &[14.0, 32.0, 14.0, 32.0, 14.0, 32.0],
    );
}

#[test]
fn each_hard_line_uses_its_own_size_inside_the_fixed_height() {
    // A 20pt line expands the 12pt text (15pt above the baseline) but
    // compresses the 18pt text (16pt above). Both lines still take 20pt.
    for (anchor, offset) in [(Top, 0.0), (Center, 13.0), (Bottom, 26.0)] {
        let expected = [16.0, 35.0, 15.0, 36.0, 16.0, 36.0].map(|y| y + offset);
        check_labels(&mixed_breaks(20.0, anchor), &expected);
    }
}

#[test]
fn a_blank_hard_line_keeps_the_full_pitch() {
    let mut doc = mixed_breaks(18.0, Top);
    let Page::Fixed(page) = &mut doc.pages[0] else {
        unreachable!()
    };
    page.elements.truncate(1);
    let FixedElementKind::TextBox(frame) = &mut page.elements[0].kind else {
        unreachable!()
    };
    let Block::Paragraph(p) = &mut frame.content[0] else {
        unreachable!()
    };
    p.runs[0].text = "Class A\n\n".into();
    p.runs[0].style.font_size = Some(12.0);
    let mut last = p.runs.last().unwrap().clone();
    last.style.font_size = Some(18.0);
    p.runs.truncate(1);
    p.runs.push(last);
    check_labels(&doc, &[14.0, 50.0]);
}

#[test]
fn centered_table_cell_reserves_two_exact_lines() {
    let mut doc = mixed_breaks(20.0, Top);
    let Page::Fixed(page) = &mut doc.pages[0] else {
        unreachable!()
    };
    page.elements.truncate(1);
    let first = &mut page.elements[0];
    let FixedElementKind::TextBox(frame) = &mut first.kind else {
        unreachable!()
    };
    let cell = TableCell {
        content: std::mem::take(&mut frame.content),
        vertical_align: Some(CellVerticalAlign::Center),
        padding: Some(Insets::default()),
        ..TableCell::default()
    };
    first.kind = FixedElementKind::Table(Table {
        rows: vec![TableRow {
            cells: vec![cell],
            height: Some(first.height),
            minimum_height: None,
            cant_split: false,
        }],
        column_widths: vec![first.width],
        ..Table::default()
    });
    check_labels(&doc, &[29.0, 48.0]);
}
