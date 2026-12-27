//! Small capitals of Word and PowerPoint on the page (issue #3035). The texts are set in
//! the bundled default font, so every host lays them out alike. That font has small
//! capitals of its own, which neither program uses.

use super::*;
use crate::ir::{BaselineShiftEm, List, NumberingPattern, PairKerning};
use crate::render::pdf::{
    PlacedTextRun, compiled_heading_texts, compiled_paint_sequence, compiled_text_runs,
    glyph_advances_em_with_typst_fallback,
};

const FAMILY: &str = "Libertinus Serif";
const SIZE_PT: f64 = 12.0;
/// Of 12pt text in Word.
const WORD_SIZE_PT: f64 = 9.5;

fn plain() -> TextStyle {
    TextStyle {
        font_family: Some(FAMILY.to_string()),
        font_size: Some(SIZE_PT),
        pair_kerning: Some(PairKerning::Never),
        ..TextStyle::default()
    }
}

fn small() -> TextStyle {
    TextStyle {
        small_caps: Some(true),
        ..plain()
    }
}

fn run(text: &str, style: TextStyle) -> Run {
    Run {
        text: text.to_string(),
        style,
        href: None,
        footnote: None,
        inline_box: None,
    }
}

fn paragraph(runs: Vec<Run>, style: ParagraphStyle) -> Block {
    Block::Paragraph(Paragraph { style, runs })
}

/// The source of a Word page with `runs`.
fn word_page(runs: Vec<Run>, style: ParagraphStyle) -> String {
    generate_typst(&make_doc(vec![make_flow_page(vec![paragraph(
        runs, style,
    )])]))
    .unwrap()
    .source
}

fn slide(content: Vec<Block>) -> String {
    generate_typst(&make_doc(vec![make_fixed_page(
        400.0,
        300.0,
        vec![make_fixed_text_box(
            10.0,
            10.0,
            300.0,
            100.0,
            Insets::default(),
            crate::ir::TextBoxVerticalAlign::Top,
            content,
        )],
    )]))
    .unwrap()
    .source
}

/// The texts on the first page, without the characters that only shape the lines.
fn placed(source: &str) -> Vec<PlacedTextRun> {
    compiled_text_runs(source, 0)
        .unwrap()
        .into_iter()
        .filter(|run| run.text != "\u{2060}")
        .collect()
}

/// The letters in one size, one after the other.
fn sizes(source: &str) -> Vec<(String, f64)> {
    let mut sizes: Vec<(String, f64)> = Vec::new();
    for run in placed(source) {
        let size_pt: f64 = (run.font_size_pt * 100.0).round() / 100.0;
        match sizes.last_mut() {
            Some((text, last_pt)) if *last_pt == size_pt => text.push_str(&run.text),
            _ => sizes.push((run.text, size_pt)),
        }
    }
    sizes
}

fn word_sizes(text: &str, style: TextStyle) -> Vec<(String, f64)> {
    sizes(&word_page(
        vec![run(text, style)],
        ParagraphStyle::default(),
    ))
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

#[track_caller]
fn assert_sizes(actual: Vec<(String, f64)>, expected: &[(&str, f64)]) {
    let expected: Vec<(String, f64)> = expected
        .iter()
        .map(|(text, size_pt)| (text.to_string(), *size_pt))
        .collect();
    assert_eq!(actual, expected);
}

#[test]
fn a_small_letter_is_a_capital_of_four_fifths_in_half_points() {
    for (size_pt, reduced_pt) in [
        (5.0, 4.0),
        (6.5, 5.0),
        (7.0, 5.5),
        (9.0, 7.0),
        (10.5, 8.5),
        (11.0, 9.0),
        (13.0, 10.5),
        (20.0, 16.0),
        (36.0, 29.0),
    ] {
        let style = TextStyle {
            font_size: Some(size_pt),
            ..small()
        };
        assert_sizes(
            word_sizes("Port", style),
            &[("P", size_pt), ("ORT", reduced_pt)],
        );
    }
}

#[test]
fn a_run_without_a_size_has_four_fifths_of_the_size_around_it() {
    let style = TextStyle {
        font_size: None,
        ..small()
    };
    let sizes = word_sizes("Port", style);
    assert_eq!(sizes[1].0, "ORT");
    assert_close(sizes[1].1, sizes[0].1 * 9.0 / 11.0);
}

#[test]
fn only_small_letters_and_spaces_of_word_are_smaller() {
    const S: f64 = SIZE_PT;
    const R: f64 = WORD_SIZE_PT;
    for (text, expected) in [
        (
            "a1B-c, d",
            vec![("A", R), ("1B-", S), ("C", R), (",", S), (" D", R)],
        ),
        (
            "no\u{A0}break",
            vec![("NO", R), ("\u{A0}", S), ("BREAK", R)],
        ),
        // A letter whose capital has several characters is small, but stays.
        ("Straße", vec![("S", S), ("TRAßE", R)]),
        ("éñ ж π İı", vec![("ÉÑ Ж Π ", R), ("İ", S), ("I", R)]),
        // Letters that have the capital of another one, or a rare one.
        ("mµsſ", vec![("MµSſ", R)]),
    ] {
        assert_sizes(word_sizes(text, small()), &expected);
    }
}

/// East Asian text, numerals and phonetic letters, which the bundled font does not have.
#[test]
fn the_measured_letters_are_the_drawn_ones() {
    let drawn = |text: &str, style: TextStyle| -> Vec<(String, Option<f64>)> {
        let mut drawn: Vec<(String, Option<f64>)> = Vec::new();
        for run in runs_as_drawn(&[run(text, style)]).iter() {
            assert!(run.style.small_caps.is_none() && run.style.all_caps.is_none());
            match drawn.last_mut() {
                Some((text, size_pt)) if *size_pt == run.style.font_size => {
                    text.push_str(&run.text);
                }
                _ => drawn.push((run.text.clone(), run.style.font_size)),
            }
        }
        drawn
    };
    let expected = |pieces: &[(&str, f64)]| -> Vec<(String, Option<f64>)> {
        pieces
            .iter()
            .map(|(text, size_pt)| (text.to_string(), Some(*size_pt)))
            .collect()
    };
    assert_eq!(
        drawn("항구 port 港ⅳɐa", small()),
        expected(&[
            ("항구", SIZE_PT),
            (" PORT ", WORD_SIZE_PT),
            ("港ⅳ", SIZE_PT),
            ("ɐA", WORD_SIZE_PT),
        ])
    );
    let all_capitals = TextStyle {
        all_caps: Some(true),
        ..small()
    };
    assert_eq!(
        drawn("Straße 1", all_capitals),
        expected(&[("STRAßE 1", SIZE_PT)])
    );
    assert!(matches!(
        runs_as_drawn(&[run("Port", plain())]),
        std::borrow::Cow::Borrowed(_)
    ));
}

/// What measures a run asks for its letters until it has no capitals to make.
#[test]
fn an_empty_run_has_no_capitals_left_to_make() {
    let all_capitals = TextStyle {
        all_caps: Some(true),
        ..plain()
    };
    for style in [small(), all_capitals.clone()] {
        let drawn = runs_as_drawn(&[run("", style.clone())]).into_owned();
        assert_eq!(drawn.len(), 1);
        assert_eq!(drawn[0].text, "");
        assert!(drawn[0].style.small_caps.is_none() && drawn[0].style.all_caps.is_none());
    }
}

#[test]
fn all_capitals_win_over_small_ones() {
    let both = TextStyle {
        all_caps: Some(true),
        ..small()
    };
    assert_sizes(word_sizes("Straße", both), &[("STRAßE", SIZE_PT)]);
}

#[test]
fn a_bookmark_has_the_letters_of_the_document() {
    let heading = ParagraphStyle {
        heading_level: Some(1),
        ..ParagraphStyle::default()
    };
    for letter_spacing in [None, Some(1.5)] {
        let style = TextStyle {
            letter_spacing,
            ..small()
        };
        let source = word_page(vec![run("the Port of Call", style)], heading.clone());
        let text: String = placed(&source)
            .iter()
            .map(|run| run.text.as_str())
            .collect();
        assert_eq!(text, "THE PORT OF CALL");
        assert_eq!(
            compiled_heading_texts(&source).unwrap(),
            ["the Port of Call"]
        );
    }
}

/// The baselines of the lines of `text` in a column that has room for one word.
fn baselines(text: &str, style: TextStyle) -> Vec<f64> {
    let narrow = ParagraphStyle {
        indent_right: Some(451.0 - 72.0),
        ..ParagraphStyle::default()
    };
    let mut baselines: Vec<f64> = placed(&word_page(vec![run(text, style)], narrow))
        .iter()
        .map(|run| run.baseline_pt)
        .collect();
    baselines.dedup_by(|a, b| (*a - *b).abs() < 0.01);
    baselines
}

#[test]
fn a_line_of_small_letters_is_as_high_as_one_of_full_letters() {
    let expected: Vec<f64> = baselines("HARBOUR OFFICES KEEPERS", plain());
    assert_eq!(expected.len(), 3);
    let kerned = TextStyle {
        pair_kerning: Some(PairKerning::AtOrAbovePt(8.0)),
        ..small()
    };
    let spaced = TextStyle {
        letter_spacing: Some(0.5),
        ..small()
    };
    for style in [small(), kerned, spaced] {
        let actual: Vec<f64> = baselines("harbour offices keepers", style);
        assert_eq!(actual.len(), expected.len(), "{actual:?}");
        for (actual, expected) in actual.iter().zip(&expected) {
            assert_close(*actual, *expected);
        }
    }
}

#[test]
fn small_capitals_of_a_word_script_have_four_fifths_of_its_size() {
    for (align, rise_pt) in [
        (VerticalTextAlign::Superscript, 4.0),
        (VerticalTextAlign::Subscript, -1.0),
    ] {
        let script = TextStyle {
            vertical_align: Some(align),
            ..small()
        };
        let runs = placed(&word_page(
            vec![run("H", plain()), run("Ab", script)],
            ParagraphStyle::default(),
        ));
        let [text, full, reduced] = &runs[..] else {
            panic!("three runs: {runs:?}");
        };
        assert_eq!((full.text.as_str(), reduced.text.as_str()), ("A", "B"));
        assert_close(full.font_size_pt, 7.0);
        assert_close(reduced.font_size_pt, 5.5);
        for script in [full, reduced] {
            assert_close(text.baseline_pt - script.baseline_pt, rise_pt);
        }
    }
}

#[test]
fn letters_of_two_sizes_keep_the_letter_space_between_them() {
    let spaced = TextStyle {
        letter_spacing: Some(2.0),
        ..small()
    };
    let runs = placed(&word_page(
        vec![run("AbcDe", spaced)],
        ParagraphStyle::default(),
    ));
    let texts: Vec<&str> = runs.iter().map(|run| run.text.as_str()).collect();
    assert_eq!(texts, ["A", "BC", "D", "E"]);
    let advances = [
        width_pt("A", SIZE_PT) + 2.0,
        width_pt("BC", WORD_SIZE_PT) + 4.0,
        width_pt("D", SIZE_PT) + 2.0,
    ];
    for (neighbours, advance_pt) in runs.windows(2).zip(advances) {
        assert_close(neighbours[1].left_pt - neighbours[0].left_pt, advance_pt);
    }
}

/// The room between a space and the letter after it is part of the space, so the letter
/// starts at the margin if its line does.
#[test]
fn a_line_may_end_before_a_capital_of_spaced_small_capitals() {
    let spaced = TextStyle {
        letter_spacing: Some(2.0),
        ..small()
    };
    let narrow = ParagraphStyle {
        indent_right: Some(451.0 - 72.0),
        ..ParagraphStyle::default()
    };
    let runs = placed(&word_page(vec![run("old Harbour", spaced)], narrow));
    let capital = runs.iter().find(|run| run.text == "H").unwrap();
    assert!(capital.baseline_pt > runs[0].baseline_pt + 5.0, "{runs:?}");
    assert_close(capital.left_pt, runs[0].left_pt);
}

/// The lines of `text` in small capitals in a column that is wide enough for `first`, whose
/// last character is a full one.
fn small_lines(text: &str, first: &str) -> Vec<String> {
    let (reduced, full) = first.split_at(first.len() - 1);
    let column_pt: f64 = width_pt(reduced, WORD_SIZE_PT) + width_pt(full, SIZE_PT) + 0.5;
    let style = ParagraphStyle {
        indent_right: Some(451.0 - column_pt),
        ..ParagraphStyle::default()
    };
    let mut lines: Vec<(f64, String)> = Vec::new();
    for run in placed(&word_page(vec![run(text, small())], style)) {
        let letters: String = run.text.replace(['\u{200B}', '\u{2060}'], "");
        match lines.last_mut() {
            Some((baseline_pt, line)) if (*baseline_pt - run.baseline_pt).abs() < 1.0 => {
                line.push_str(&letters);
            }
            _ => lines.push((run.baseline_pt, letters)),
        }
    }
    lines
        .into_iter()
        .map(|(_, line)| line.trim_end().to_string())
        .collect()
}

#[test]
fn lines_of_small_capitals_end_inside_words_where_word_ends_them() {
    assert_eq!(
        small_lines("kind covid-19", "KIND COVID-"),
        ["KIND COVID-", "19"]
    );
    assert_eq!(small_lines("word and/or", "WORD AND/"), ["WORD", "AND/OR"]);
}

/// The left and right end, the middle and the height of each rule and highlight.
fn bands(source: &str) -> Vec<[f64; 4]> {
    let mut bands: Vec<[f64; 4]> = compiled_paint_sequence(source, &[], 0)
        .unwrap()
        .into_iter()
        .filter_map(|paint| {
            let (left, top, right, bottom) = paint.bounds;
            let height_pt: f64 = match paint.stroke {
                Some(stroke) => stroke.thickness_pt,
                None => {
                    paint.rectangle_fill?;
                    bottom - top
                }
            };
            Some([left, right, (top + bottom) / 2.0, height_pt])
        })
        .collect();
    bands.sort_by(|a, b| a[0].total_cmp(&b[0]));
    bands
}

#[test]
fn a_line_through_small_capitals_is_one_line_of_the_full_size() {
    let underlined = |style: TextStyle| TextStyle {
        underline: Some(true),
        ..style
    };
    let struck = |style: TextStyle| TextStyle {
        strikethrough: Some(true),
        ..style
    };
    let highlighted = |style: TextStyle| TextStyle {
        highlight: Some(Color::new(255, 255, 0)),
        ..style
    };
    let decorations: [&dyn Fn(TextStyle) -> TextStyle; 3] = [&underlined, &struck, &highlighted];
    for decorated in decorations {
        for letter_spacing in [None, Some(2.0)] {
            let page = |text: &str, style: TextStyle| {
                let style = TextStyle {
                    letter_spacing,
                    ..decorated(style)
                };
                bands(&word_page(
                    vec![run(text, style)],
                    ParagraphStyle::default(),
                ))
            };
            let full = page("AB CD", plain());
            let bands = page("Ab cD", small());
            assert_eq!(full.len(), 1);
            assert!(bands.len() > 1, "{bands:?}");
            let mut end: f64 = full[0][0];
            for band in bands {
                assert_close(band[0], end);
                assert_close(band[2], full[0][2]);
                assert_close(band[3], full[0][3]);
                end = band[1];
            }
        }
    }
}

/// How much closer the kerned letters of `pair` stand, in ems.
fn kerning_em(pair: &str) -> f64 {
    let ink_width_pt = |pair_kerning: PairKerning| {
        let style = TextStyle {
            pair_kerning: Some(pair_kerning),
            ..plain()
        };
        let source = word_page(vec![run(pair, style)], ParagraphStyle::default());
        let runs = placed(&source);
        runs[0].ink_end_pt - runs[0].left_pt
    };
    let kerning_em: f64 =
        (ink_width_pt(PairKerning::AtOrAbovePt(8.0)) - ink_width_pt(PairKerning::Never)) / SIZE_PT;
    assert!(kerning_em < -0.01, "{pair} {kerning_em}");
    kerning_em
}

#[test]
fn word_kerns_no_letters_of_two_sizes_and_powerpoint_does() {
    let kerned = TextStyle {
        pair_kerning: Some(PairKerning::AtOrAbovePt(8.0)),
        ..small()
    };
    let spaced = TextStyle {
        letter_spacing: Some(2.0),
        ..kerned.clone()
    };
    let advance_pt = |source: &str| {
        let runs = placed(source);
        assert_eq!(runs.len(), 2, "{runs:?}");
        runs[1].left_pt - runs[0].left_pt
    };
    let word = |style: &TextStyle| {
        advance_pt(&word_page(
            vec![run("Av", style.clone())],
            ParagraphStyle::default(),
        ))
    };
    let powerpoint = |style: &TextStyle| {
        advance_pt(&slide(vec![paragraph(
            vec![run("Av", style.clone())],
            ParagraphStyle::default(),
        )]))
    };
    let width_pt: f64 = width_pt("A", SIZE_PT);
    let kerning_pt: f64 = kerning_em("AV") * SIZE_PT;
    assert_close(word(&kerned), width_pt);
    assert_close(word(&spaced), width_pt + 2.0);
    assert_close(powerpoint(&spaced), width_pt + 2.0 + kerning_pt);
    // PowerPoint rounds the advances of a word to its grid.
    let on_grid_pt: f64 = powerpoint(&kerned);
    assert!(
        (on_grid_pt - width_pt - kerning_pt).abs() < 0.13,
        "{on_grid_pt}"
    );
}

/// The strut after the small letters of a word does not take their kerning away.
#[test]
fn word_kerns_small_capitals_of_one_size() {
    let kerned = TextStyle {
        pair_kerning: Some(PairKerning::AtOrAbovePt(8.0)),
        ..small()
    };
    let page = |text: &str, style: TextStyle| {
        let runs = placed(&word_page(
            vec![run(text, style)],
            ParagraphStyle::default(),
        ));
        runs.last().unwrap().ink_end_pt - runs[0].left_pt
    };
    let reduced = TextStyle {
        font_size: Some(WORD_SIZE_PT),
        pair_kerning: Some(PairKerning::AtOrAbovePt(8.0)),
        ..plain()
    };
    assert_close(page("avast to way", kerned), page("AVAST TO WAY", reduced));
}

#[test]
fn small_capitals_of_powerpoint_have_whole_points_and_full_spaces() {
    let sizes_of = |text: &str, size_pt: f64| {
        let style = TextStyle {
            font_size: Some(size_pt),
            ..small()
        };
        sizes(&slide(vec![paragraph(
            vec![run(text, style)],
            ParagraphStyle::default(),
        )]))
        .into_iter()
        .map(|(text, size_pt)| (text, size_pt.round()))
        .collect::<Vec<_>>()
    };
    for (size_pt, reduced_pt) in [(9.0, 7.0), (12.0, 10.0), (13.0, 10.0), (32.0, 26.0)] {
        assert_sizes(
            sizes_of("Port of ß 1µ", size_pt),
            &[
                ("P", size_pt),
                ("ORT", reduced_pt),
                (" ", size_pt),
                ("OF", reduced_pt),
                (" ", size_pt),
                ("ß", reduced_pt),
                (" 1", size_pt),
                ("Μ", reduced_pt),
            ],
        );
    }
}

#[test]
fn a_raised_text_of_powerpoint_has_capitals_of_one_size() {
    let raised = TextStyle {
        baseline_shift: Some(BaselineShiftEm(0.3)),
        ..small()
    };
    let source = slide(vec![paragraph(
        vec![run("H", plain()), run("Two", raised)],
        ParagraphStyle::default(),
    )]);
    // The parser gives raised text its smaller size already.
    assert_sizes(sizes(&source), &[("HTWO", SIZE_PT)]);
    let runs = placed(&source);
    assert!(runs[1].baseline_pt < runs[0].baseline_pt - 1.0, "{runs:?}");
}

#[test]
fn a_line_of_small_letters_in_powerpoint_is_as_high_as_one_of_full_letters() {
    let baselines = |text: &str, style: TextStyle| -> Vec<f64> {
        let line = || paragraph(vec![run(text, style.clone())], ParagraphStyle::default());
        placed(&slide(vec![line(), line()]))
            .iter()
            .map(|run| run.baseline_pt)
            .collect()
    };
    let expected: Vec<f64> = baselines("HHH", plain());
    assert_eq!(expected.len(), 2);
    let actual: Vec<f64> = baselines("hhh", small());
    assert_eq!(actual.len(), 2);
    for (actual, expected) in actual.iter().zip(expected) {
        assert_close(*actual, expected);
    }
}

/// Lines of two sizes are stacked by their own heights only if each of them fits.
#[test]
fn broken_lines_of_small_capitals_are_stacked_as_those_of_full_letters() {
    let baselines = |text: &str, style: TextStyle| -> Vec<f64> {
        let line = |end: &str, size_pt: f64| {
            let style = TextStyle {
                font_size: Some(size_pt),
                ..style.clone()
            };
            run(&format!("{text}{end}"), style)
        };
        let runs = vec![line("\n", 12.5), line("\u{b}", 10.0), line("", 12.5)];
        placed(&slide(vec![paragraph(runs, ParagraphStyle::default())]))
            .iter()
            .map(|run| run.baseline_pt)
            .collect()
    };
    let expected: Vec<f64> = baselines("HHH", plain());
    assert_eq!(expected.len(), 3);
    let actual: Vec<f64> = baselines("hhh", small());
    assert_eq!(actual.len(), 3);
    for (actual, expected) in actual.iter().zip(expected) {
        assert_close(*actual, expected);
    }
}

#[test]
fn the_number_of_a_slide_list_keeps_its_letters() {
    let item = |text: &str| ListItem {
        content: vec![Paragraph {
            style: ParagraphStyle {
                indent_left: Some(36.0),
                indent_first_line: Some(-36.0),
                ..ParagraphStyle::default()
            },
            runs: vec![run(text, small())],
        }],
        level: 0,
        start_at: None,
    };
    let source = slide(vec![Block::List(List {
        kind: ListKind::Ordered,
        items: vec![item("one"), item("two")],
        level_styles: BTreeMap::from([(
            0,
            ListLevelStyle {
                kind: ListKind::Ordered,
                numbering_pattern: Some(NumberingPattern::parse("a)")),
                full_numbering: false,
                marker_text: None,
                marker_style: None,
            },
        )]),
    })]);
    let text: String = placed(&source)
        .iter()
        .map(|run| run.text.as_str())
        .collect();
    assert_eq!(text.replace(char::is_whitespace, ""), "a)ONEb)TWO");
}

/// The lines of headers and of cells, whose heights are reserved before the layout.
#[test]
fn lines_are_counted_with_the_widths_of_the_capitals() {
    let all_capitals = TextStyle {
        all_caps: Some(true),
        ..plain()
    };
    for (style, size_pt) in [(small(), WORD_SIZE_PT), (all_capitals, SIZE_PT)] {
        let width_pt: f64 = width_pt("HARBOUR OFFICE", size_pt);
        let count = |available_pt: f64| {
            let runs = [run("", style.clone()), run("harbour office", style.clone())];
            runs_lines(&runs, available_pt).len()
        };
        assert_eq!(count(width_pt + 0.5), 1);
        assert_eq!(count(width_pt - 0.5), 2);
    }
}

/// What measures text sees small capitals as it sees the same letters typed in two sizes.
#[test]
fn text_is_measured_as_it_is_drawn() {
    const TEXT: &str = "The Keeper of the harbour Lights walks Down everywhere and Lights the \
                        Lamp before the Dark comes over the Bay again";
    let justified = ParagraphStyle {
        alignment: Some(Alignment::Justify),
        ..ParagraphStyle::default()
    };
    let tabs = ParagraphStyle {
        tab_stops: Some(vec![
            TabStop {
                position: 200.0,
                alignment: TabAlignment::Center,
                leader: TabLeader::None,
            },
            TabStop {
                position: 400.0,
                alignment: TabAlignment::Right,
                leader: TabLeader::None,
            },
        ]),
        ..ParagraphStyle::default()
    };
    for (text, style) in [
        (TEXT.repeat(3), justified),
        ("Left\tThe Centre\tTo the Right".to_string(), tabs),
    ] {
        let page = |runs: Vec<Run>| {
            let Page::Flow(page) = make_flow_page(vec![paragraph(runs, style.clone())]) else {
                unreachable!("make_flow_page returns a flow page");
            };
            let mut doc = make_doc(vec![Page::Flow(page)]);
            doc.styles.word_compatibility_mode =
                Some(crate::ir::WordCompatibilityMode::Word2013OrLater);
            let mut letters: Vec<(char, f64, f64)> = Vec::new();
            for run in placed(&generate_typst(&doc).unwrap().source) {
                for (letter, offset_pt) in run.text.chars().zip(&run.glyph_x_offsets_pt) {
                    letters.push((letter, run.left_pt + offset_pt, run.baseline_pt));
                }
            }
            letters
        };
        let no_ligatures = TextStyle {
            ligatures: Some(crate::ir::Ligatures::NONE),
            ..small()
        };
        let runs = vec![run(&text, no_ligatures)];
        let expected = page(runs_as_drawn(&runs).into_owned());
        let actual = page(runs);
        assert_eq!(actual.len(), expected.len());
        for (actual, expected) in actual.iter().zip(&expected) {
            assert_eq!(actual.0, expected.0);
            assert_close(actual.1, expected.1);
        }
    }
}
