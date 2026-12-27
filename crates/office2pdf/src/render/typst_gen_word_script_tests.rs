//! Superscripts and subscripts of Word documents on the page. The texts are set in the
//! bundled default font, so every host lays them out alike. That font has superior
//! figures of its own, as Calibri and Aptos do.

use super::*;
use crate::render::pdf::{
    PlacedTextRun, compiled_paint_sequence, compiled_text_runs,
    glyph_advances_em_with_typst_fallback,
};

const FAMILY: &str = "Libertinus Serif";
const SIZE_PT: f64 = 12.0;
/// Of 12pt text in this font, by the rule of `typst_gen_word_script.rs`.
const SCRIPT_SIZE_PT: f64 = 7.0;
const SUPERSCRIPT_RISE_PT: f64 = 4.0;
const SUBSCRIPT_DROP_PT: f64 = 1.0;

fn style() -> TextStyle {
    TextStyle {
        font_family: Some(FAMILY.to_string()),
        font_size: Some(SIZE_PT),
        pair_kerning: Some(crate::ir::PairKerning::Never),
        ..TextStyle::default()
    }
}

fn superscript() -> TextStyle {
    TextStyle {
        vertical_align: Some(VerticalTextAlign::Superscript),
        ..style()
    }
}

fn subscript() -> TextStyle {
    TextStyle {
        vertical_align: Some(VerticalTextAlign::Subscript),
        ..style()
    }
}

fn underlined(style: TextStyle) -> TextStyle {
    TextStyle {
        underline: Some(true),
        ..style
    }
}

fn source(runs: &[(&str, TextStyle)]) -> String {
    let paragraph = Block::Paragraph(Paragraph {
        style: ParagraphStyle::default(),
        runs: runs
            .iter()
            .map(|(text, style)| Run {
                text: text.to_string(),
                style: style.clone(),
                href: None,
                footnote: None,
                inline_box: None,
            })
            .collect(),
    });
    generate_typst(&make_doc(vec![make_flow_page(vec![paragraph])]))
        .unwrap()
        .source
}

fn placed(runs: &[(&str, TextStyle)]) -> Vec<PlacedTextRun> {
    compiled_text_runs(&source(runs), 0).unwrap()
}

fn width_pt(text: &str, size_pt: f64) -> f64 {
    glyph_advances_em_with_typst_fallback(&[FAMILY.into()], false, false, text)
        .expect("the bundled font has these characters")
        .iter()
        .sum::<f64>()
        * size_pt
}

#[track_caller]
fn assert_close(actual: f64, expected: f64) {
    assert!(
        (actual - expected).abs() < 0.01,
        "{actual} instead of {expected}"
    );
}

/// The height of each rule above the baseline of the text, and its thickness.
fn rules(runs: &[(&str, TextStyle)]) -> Vec<(f64, f64)> {
    let baseline_pt: f64 = placed(runs)
        .iter()
        .map(|run| (run.font_size_pt, run.baseline_pt))
        .find(|(size_pt, _)| *size_pt == SIZE_PT)
        .expect("text of the full size")
        .1;
    compiled_paint_sequence(&source(runs), &[], 0)
        .unwrap()
        .into_iter()
        .filter_map(|paint| {
            let (_, top, _, bottom) = paint.bounds;
            Some((
                baseline_pt - (top + bottom) / 2.0,
                paint.stroke?.thickness_pt,
            ))
        })
        .collect()
}

#[test]
fn a_script_is_drawn_with_smaller_regular_glyphs() {
    for (script, rise_pt) in [
        (superscript(), SUPERSCRIPT_RISE_PT),
        (subscript(), -SUBSCRIPT_DROP_PT),
    ] {
        let runs = placed(&[("H", style()), ("2n", script), ("O", style())]);
        let [before, script, after] = &runs[..] else {
            panic!("three runs: {runs:?}");
        };
        assert_eq!(script.text, "2n");
        assert_close(script.font_size_pt, SCRIPT_SIZE_PT);
        assert_close(before.baseline_pt - script.baseline_pt, rise_pt);
        // The figures and letters are the regular ones.
        assert_close(
            script.ink_end_pt - script.left_pt,
            width_pt("2n", SCRIPT_SIZE_PT),
        );
        assert_close(
            after.left_pt - before.left_pt,
            width_pt("H", SIZE_PT) + width_pt("2n", SCRIPT_SIZE_PT),
        );
        assert_close(after.baseline_pt, before.baseline_pt);
    }
}

#[test]
fn the_letters_of_a_script_keep_their_spacing() {
    let spaced = TextStyle {
        letter_spacing: Some(2.0),
        ..superscript()
    };
    let runs = placed(&[("H", style()), ("ab", spaced)]);
    assert_close(
        runs[1].ink_end_pt - runs[1].left_pt,
        width_pt("ab", SCRIPT_SIZE_PT) + 2.0,
    );
}

/// Word gives the automatic space after a script a quarter of the script's size.
#[test]
fn the_automatic_space_after_a_script_is_a_quarter_of_its_size() {
    let source = source(&[("H", style()), ("2\u{E001}", superscript())]);
    assert!(source.contains("spacing: 1.75pt"), "{source}");
}

#[test]
fn a_script_in_a_missing_font_has_the_size_and_place_of_word() {
    let missing = TextStyle {
        font_family: Some("No Such Font".to_string()),
        ..superscript()
    };
    let runs = placed(&[("H", style()), ("2", missing)]);
    assert_close(runs[1].font_size_pt, 7.0);
    assert_close(runs[0].baseline_pt - runs[1].baseline_pt, 5.0);
}

#[test]
fn a_superscript_in_underlined_text_leaves_the_rule_where_it_is() {
    let text = underlined(style());
    let [(depth, thickness)] = rules(&[("Hx", text.clone())])[..] else {
        panic!("one rule");
    };
    let mark = underlined(superscript());
    for runs in [
        vec![("1", text.clone()), ("st", mark.clone())],
        vec![("st", mark.clone()), ("1", text.clone())],
        vec![
            ("1", text.clone()),
            ("s", mark.clone()),
            ("t", mark.clone()),
        ],
    ] {
        let rules = rules(&runs);
        assert_eq!(rules.len(), runs.len());
        for rule in rules {
            assert_close(rule.0, depth);
            assert_close(rule.1, thickness);
        }
    }
}

#[test]
fn a_script_without_underlined_text_beside_it_has_a_rule_of_its_own() {
    let text = underlined(style());
    let [(depth, thickness)] = rules(&[("Hx", text.clone())])[..] else {
        panic!("one rule");
    };
    let scale: f64 = SCRIPT_SIZE_PT / SIZE_PT;
    let own_rule = |rise_pt: f64| (rise_pt + depth * scale, thickness * scale);
    let raised = own_rule(SUPERSCRIPT_RISE_PT);
    let lowered = own_rule(-SUBSCRIPT_DROP_PT);

    let alone = rules(&[("H", style()), ("2", underlined(superscript()))]);
    assert_close(alone[0].0, raised.0);
    assert_close(alone[0].1, raised.1);

    let beside_subscript = rules(&[
        ("H", style()),
        ("2", underlined(superscript())),
        ("3", underlined(subscript())),
    ]);
    assert_close(beside_subscript[0].0, raised.0);
    assert_close(beside_subscript[1].0, lowered.0);

    let in_text = rules(&[
        ("H", text.clone()),
        ("2", underlined(subscript())),
        ("O", text),
    ]);
    assert_close(in_text[0].0, depth);
    assert_close(in_text[1].0, lowered.0);
    assert_close(in_text[2].0, depth);
}

#[test]
fn the_highlight_of_a_script_is_as_high_as_that_of_the_text() {
    let highlighted = |style: TextStyle| TextStyle {
        highlight: Some(Color::new(255, 255, 0)),
        ..style
    };
    let runs = [
        ("H", highlighted(style())),
        ("2", highlighted(superscript())),
        ("3", highlighted(subscript())),
    ];
    let bands: Vec<(f64, f64)> = compiled_paint_sequence(&source(&runs), &[], 0)
        .unwrap()
        .into_iter()
        .filter(|paint| paint.rectangle_fill.is_some())
        .map(|paint| (paint.bounds.1, paint.bounds.3))
        .collect();
    assert_eq!(bands.len(), 3);
    for band in &bands[1..] {
        assert_close(band.0, bands[0].0);
        assert_close(band.1, bands[0].1);
    }
}

/// Measured in Word 16.118.1 for Mac (issue #3036).
#[test]
fn the_decorations_of_raised_text_move_with_its_letters() {
    const RAISE_PT: f64 = 5.0;
    let raised = |style: TextStyle, raise_pt: f64| TextStyle {
        raise_pt: Some(raise_pt),
        ..style
    };
    let text = underlined(style());
    let [(depth, thickness)] = rules(&[("Hx", text.clone())])[..] else {
        panic!("one rule");
    };
    for raise_pt in [RAISE_PT, -RAISE_PT] {
        let alone = rules(&[("H", style()), ("Hx", raised(text.clone(), raise_pt))]);
        assert_close(alone[0].0, raise_pt + depth);
        assert_close(alone[0].1, thickness);
    }

    // One straight rule goes on below raised text, but not beside lowered text.
    let beside_text = rules(&[
        ("H", text.clone()),
        ("Hx", raised(text.clone(), RAISE_PT)),
        ("Hx", raised(text.clone(), -RAISE_PT)),
    ]);
    assert_close(beside_text[1].0, depth);
    assert_close(beside_text[2].0, depth - RAISE_PT);

    let highlighted = TextStyle {
        highlight: Some(Color::new(255, 255, 0)),
        ..style()
    };
    let runs = [
        ("H", highlighted.clone()),
        ("H", raised(highlighted.clone(), RAISE_PT)),
        ("H", raised(highlighted, -RAISE_PT)),
    ];
    let bands: Vec<(f64, f64)> = compiled_paint_sequence(&source(&runs), &[], 0)
        .unwrap()
        .into_iter()
        .filter(|paint| paint.rectangle_fill.is_some())
        .map(|paint| (paint.bounds.1, paint.bounds.3))
        .collect();
    let (top, bottom) = bands[0];
    assert_close(bands[1].0, top - RAISE_PT);
    assert_close(bands[1].1, bottom);
    assert_close(bands[2].0, top);
    assert_close(bands[2].1, bottom + RAISE_PT);
}
