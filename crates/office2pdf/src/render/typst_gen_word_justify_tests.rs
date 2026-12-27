//! Which words the lines of a justified Word paragraph hold. The paragraphs are
//! set in the bundled default font, so every host lays them out alike.

use super::*;
use crate::ir::{ColumnLayout, Ligatures, PairKerning, WordCompatibilityMode};
use crate::render::pdf::{
    PlacedTextRun, compiled_text_runs, glyph_advances_em_with_typst_fallback,
};

const FAMILY: &str = "Libertinus Serif";
const SIZE_PT: f64 = 12.0;
const MARGIN_PT: f64 = 72.0;

fn style() -> TextStyle {
    TextStyle {
        font_family: Some(FAMILY.to_string()),
        font_size: Some(SIZE_PT),
        ligatures: Some(Ligatures::NONE),
        pair_kerning: Some(PairKerning::Never),
        ..TextStyle::default()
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

fn width_pt(text: &str, italic: bool) -> f64 {
    glyph_advances_em_with_typst_fallback(&[FAMILY.into()], false, italic, text)
        .expect("the bundled font has these characters")
        .iter()
        .sum::<f64>()
        * SIZE_PT
}

#[derive(Clone)]
struct Probe {
    runs: Vec<Run>,
    measure_pt: f64,
    left_pt: f64,
    first_line_pt: Option<f64>,
    mode: WordCompatibilityMode,
    in_cell: bool,
    is_hyphenated: bool,
}

impl Probe {
    fn new(text: &str, measure_pt: f64) -> Self {
        Self::of(vec![run(text, style())], measure_pt)
    }

    fn of(runs: Vec<Run>, measure_pt: f64) -> Self {
        Self {
            runs,
            measure_pt,
            left_pt: 0.0,
            first_line_pt: None,
            mode: WordCompatibilityMode::Word2013OrLater,
            in_cell: false,
            is_hyphenated: false,
        }
    }

    fn source(&self) -> String {
        let paragraph = Block::Paragraph(Paragraph {
            style: ParagraphStyle {
                alignment: Some(Alignment::Justify),
                indent_left: Some(self.left_pt),
                indent_first_line: self.first_line_pt,
                ..ParagraphStyle::default()
            },
            runs: self.runs.clone(),
        });
        let block: Block = if self.in_cell {
            Block::Table(Table {
                rows: vec![TableRow {
                    cells: vec![TableCell {
                        content: vec![paragraph],
                        padding: Some(Insets {
                            top: 0.0,
                            right: 0.0,
                            bottom: 0.0,
                            left: 0.0,
                        }),
                        ..TableCell::default()
                    }],
                    height: None,
                    minimum_height: None,
                    cant_split: false,
                }],
                column_widths: vec![self.measure_pt],
                ..Table::default()
            })
        } else {
            paragraph
        };
        let Page::Flow(mut page) = make_flow_page(vec![block]) else {
            unreachable!("make_flow_page returns a flow page");
        };
        page.size.width = self.measure_pt + 2.0 * MARGIN_PT;
        page.margins.left = MARGIN_PT;
        page.margins.right = MARGIN_PT;
        page.columns = None::<ColumnLayout>;
        let mut doc = make_doc(vec![Page::Flow(page)]);
        doc.styles.word_compatibility_mode = Some(self.mode);
        doc.styles.hyphenates_automatically = self.is_hyphenated;
        generate_typst(&doc).unwrap().source
    }

    /// The text of each line and where its ink ends, from the start of the measure.
    fn lines(&self) -> Vec<(String, f64)> {
        let source: String = self.source();
        let mut runs: Vec<PlacedTextRun> = compiled_text_runs(&source, 0).unwrap();
        runs.sort_by(|a, b| {
            (a.baseline_pt, a.left_pt)
                .partial_cmp(&(b.baseline_pt, b.left_pt))
                .unwrap()
        });
        let mut lines: Vec<(f64, String, f64)> = Vec::new();
        for run in runs {
            match lines.last_mut() {
                Some((baseline, text, end)) if (*baseline - run.baseline_pt).abs() < 1.0 => {
                    text.push_str(&run.text);
                    *end = run.ink_end_pt - MARGIN_PT;
                }
                _ => lines.push((run.baseline_pt, run.text, run.ink_end_pt - MARGIN_PT)),
            }
        }
        lines
            .into_iter()
            .map(|(_, text, end)| (text.trim().to_string(), end))
            .collect()
    }

    fn line_texts(&self) -> Vec<String> {
        self.lines().into_iter().map(|(text, _)| text).collect()
    }
}

/// Seven words, a word that may stay on their line, and the text after it.
const HEAD: &str = "The keeper of the light walks down";
const LONG_WORD: &str = "everywhere";
const TAIL: &str = "and lights the lamp before the dark comes over the bay again";

/// The measure that the head and `word` pass by `share` of the width of the spaces.
fn measure_passed_by(word: &str, share: f64) -> f64 {
    let line = format!("{HEAD} {word}");
    let spaces: usize = line.matches(' ').count();
    width_pt(&line, false) - share * spaces as f64 * width_pt(" ", false)
}

#[test]
fn a_line_takes_one_more_word_for_a_quarter_of_its_spaces() {
    let text = format!("{HEAD} {LONG_WORD} {TAIL}");
    let kept = Probe::new(&text, measure_passed_by(LONG_WORD, 0.24));
    let lines = kept.lines();
    assert_eq!(lines[0].0, format!("{HEAD} {LONG_WORD}"));
    assert!((lines[0].1 - kept.measure_pt).abs() < 0.02, "{lines:?}");

    let moved = Probe::new(&text, measure_passed_by(LONG_WORD, 0.28));
    let lines = moved.lines();
    assert_eq!(lines[0].0, HEAD);
    assert!((lines[0].1 - moved.measure_pt).abs() < 0.02, "{lines:?}");
}

/// Without the word the spaces would grow less than twice what they lose with it.
#[test]
fn a_short_word_moves_on_when_the_line_is_almost_full_without_it() {
    let text = format!("{HEAD} to {TAIL}");
    let line =
        |share: f64| Probe::new(&text, measure_passed_by("to", share)).line_texts()[0].clone();
    // The word passes the end by `share` of 7 spaces. Without it, 6 spaces share the
    // rest of " to".
    let word_pt: f64 = width_pt(" to", false);
    let space_pt: f64 = width_pt(" ", false);
    let limit: f64 = 0.5 * word_pt / (6.0 + 0.5 * 7.0) / space_pt;
    assert!(limit < 0.25, "{limit}");
    assert_eq!(line(limit - 0.01), format!("{HEAD} to"));
    assert_eq!(line(limit + 0.02), HEAD);
}

#[test]
fn a_document_of_an_older_word_squeezes_no_line() {
    let text = format!("{HEAD} {LONG_WORD} {TAIL}");
    let mut probe = Probe::new(&text, measure_passed_by(LONG_WORD, 0.1));
    assert_eq!(probe.line_texts()[0], format!("{HEAD} {LONG_WORD}"));
    probe.mode = WordCompatibilityMode::Legacy;
    assert_eq!(probe.line_texts()[0], HEAD);
}

#[test]
fn a_squeezed_line_is_found_across_runs_and_after_indents() {
    let italic = TextStyle {
        italic: Some(true),
        ..style()
    };
    let head = "The keeper of the ";
    let slanted = "lighthouse walks";
    let rest = format!(" down {LONG_WORD} {TAIL}");
    let runs = vec![
        run(head, style()),
        run(slanted, italic),
        run(&rest, style()),
    ];
    let line_pt: f64 = width_pt(head, false)
        + width_pt(slanted, true)
        + width_pt(&format!(" down {LONG_WORD}"), false);
    let squeezed_pt: f64 = line_pt - 0.2 * 7.0 * width_pt(" ", false);
    let first_line = format!("{head}{slanted} down {LONG_WORD}");
    let mut probe = Probe::of(runs, squeezed_pt);
    assert_eq!(probe.line_texts()[0], first_line);

    probe.measure_pt = squeezed_pt + 30.0;
    probe.left_pt = 20.0;
    probe.first_line_pt = Some(10.0);
    let lines = probe.lines();
    assert_eq!(lines[0].0, first_line);
    assert!((lines[0].1 - probe.measure_pt).abs() < 0.02, "{lines:?}");

    let mut cell = Probe::of(probe.runs.clone(), squeezed_pt);
    cell.in_cell = true;
    assert_eq!(cell.line_texts()[0], first_line);
}

#[test]
fn a_superscript_takes_the_width_of_its_smaller_glyphs() {
    let superscript = TextStyle {
        vertical_align: Some(VerticalTextAlign::Superscript),
        ..style()
    };
    // Superscripts of 12pt text in this font have 7pt.
    let line_pt: f64 =
        width_pt(&format!("{HEAD} {LONG_WORD}"), false) + width_pt("2468", false) * 7.0 / SIZE_PT;
    let measure_pt: f64 = line_pt - 0.2 * 7.0 * width_pt(" ", false);
    let runs = vec![
        run(HEAD, style()),
        run("2468", superscript),
        run(&format!(" {LONG_WORD} {TAIL}"), style()),
    ];
    let placed = compiled_text_runs(&Probe::of(runs, measure_pt).source(), 0).unwrap();
    let baseline_pt: f64 = placed[0].baseline_pt;
    let last: &PlacedTextRun = placed
        .iter()
        .rfind(|run| (run.baseline_pt - baseline_pt).abs() < 0.01)
        .unwrap();
    assert_eq!(last.text.trim(), LONG_WORD, "{placed:?}");
    assert!(
        (last.ink_end_pt - MARGIN_PT - measure_pt).abs() < 0.02,
        "{last:?}"
    );
}

/// With one of its seven spaces a no-break space, the line cannot lose as much.
#[test]
fn a_no_break_space_is_not_squeezed() {
    let share: f64 = 0.24;
    let text = format!("{HEAD} {LONG_WORD} {TAIL}");
    let glued = text.replacen("The keeper", "The\u{A0}keeper", 1);
    let measure_pt: f64 = measure_passed_by(LONG_WORD, share);
    assert_eq!(
        Probe::new(&text, measure_pt).line_texts()[0],
        format!("{HEAD} {LONG_WORD}")
    );
    assert_eq!(
        Probe::new(&glued, measure_pt).line_texts()[0],
        HEAD.replacen(' ', "\u{A0}", 1)
    );
}

/// The words of the whole text stay, each once and in order.
#[test]
fn a_paragraph_of_squeezed_lines_keeps_its_text() {
    let sentence = "The well-known keeper (aged 57) walks 3.5 miles, up and down, on wet \
                    days too; \u{201C}no-one\u{201D} else does: it is \u{2014} he says \u{2014} his way. ";
    let text: String = sentence.repeat(6);
    for measure_pt in [140.0, 171.0, 203.0, 260.0, 311.0] {
        let lines: Vec<(String, f64)> = Probe::new(&text, measure_pt).lines();
        let joined: String = lines
            .iter()
            .map(|(line, _)| line.as_str())
            .collect::<String>()
            .replace(' ', "");
        assert_eq!(joined, text.replace(' ', ""), "{measure_pt}");
        for (line, end) in &lines[..lines.len() - 1] {
            assert!((end - measure_pt).abs() < 0.02, "{measure_pt} {line} {end}");
        }
    }
}

/// Where the width of a word is not known, Typst breaks the paragraph as before.
#[test]
fn text_of_unknown_width_keeps_the_optimized_breaker() {
    let is_first_fit = |runs: Vec<Run>| {
        Probe::of(runs, 200.0)
            .source()
            .contains(r#"set par(linebreaks: "simple")"#)
    };
    let text = format!("{HEAD} {LONG_WORD} {TAIL}");
    assert!(is_first_fit(vec![run(&text, style())]));
    let small_capitals = TextStyle {
        small_caps: Some(true),
        ..style()
    };
    assert!(is_first_fit(vec![run(&text, small_capitals)]));
    let mut hyphenated = Probe::new(&text, 200.0);
    hyphenated.is_hyphenated = true;
    assert!(!hyphenated.source().contains("linebreaks:"));
    let changed = [
        TextStyle {
            letter_spacing: Some(0.3),
            ..style()
        },
        TextStyle {
            pair_kerning: Some(PairKerning::AtOrAbovePt(8.0)),
            ..style()
        },
        TextStyle {
            ligatures: None,
            ..style()
        },
    ];
    for style in changed {
        assert!(!is_first_fit(vec![run(&text, style.clone())]), "{style:?}");
    }
    for other in ["\u{6C34}", "\u{5D0}", "http://example.org"] {
        assert!(
            !is_first_fit(vec![run(&format!("{text} {other}"), style())]),
            "{other:?}"
        );
    }
}
