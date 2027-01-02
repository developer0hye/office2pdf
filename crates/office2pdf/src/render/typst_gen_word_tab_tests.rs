//! Where the text after a tab stands in a Word paragraph. The paragraphs are
//! set in the bundled default font, so every host lays them out alike.

use super::*;
use crate::ir::{ColumnLayout, TabAlignment, TabLeader, TabStop, WordCompatibilityMode};
use crate::render::pdf::{PlacedTextRun, compiled_text_runs};

const MARGIN_PT: f64 = 72.0;
/// The width of the text area.
const TEXT_PT: f64 = 300.0;
/// Two lines of text; the second leaves more than half of its line free.
const LONG: &str =
    "Several words that fill the first line of this entry and then go on to the next one";

#[derive(Clone)]
struct Probe {
    text: String,
    stops: Vec<TabStop>,
    right_indent: f64,
    is_justified: bool,
    mode: Option<WordCompatibilityMode>,
    default_stop: Option<f64>,
    columns: Option<ColumnLayout>,
}

/// Text on its line, measured from the left margin.
#[derive(Debug, Clone, PartialEq)]
struct Placed {
    text: String,
    left: f64,
    right: f64,
    line: usize,
}

impl Probe {
    fn new(text: &str, stops: &[(f64, TabAlignment)]) -> Self {
        Self {
            text: text.to_string(),
            stops: stops
                .iter()
                .map(|(position, alignment)| TabStop {
                    position: *position,
                    alignment: *alignment,
                    leader: TabLeader::None,
                })
                .collect(),
            right_indent: 0.0,
            is_justified: false,
            mode: Some(WordCompatibilityMode::Word2013OrLater),
            default_stop: None,
            columns: None,
        }
    }

    fn right_indent(mut self, right_indent: f64) -> Self {
        self.right_indent = right_indent;
        self
    }

    fn justified(mut self) -> Self {
        self.is_justified = true;
        self
    }

    fn legacy(mut self) -> Self {
        self.mode = Some(WordCompatibilityMode::Legacy);
        self
    }

    fn page(&self) -> Page {
        let Page::Flow(mut page) = make_flow_page(vec![Block::Paragraph(Paragraph {
            style: ParagraphStyle {
                tab_stops: (!self.stops.is_empty()).then(|| self.stops.clone()),
                indent_right: Some(self.right_indent),
                alignment: self.is_justified.then_some(Alignment::Justify),
                ..ParagraphStyle::default()
            },
            runs: vec![Run {
                text: self.text.clone(),
                style: TextStyle::default(),
                href: None,
                footnote: None,
                inline_box: None,
            }],
        })]) else {
            unreachable!()
        };
        page.size.width = TEXT_PT + 2.0 * MARGIN_PT;
        page.columns = self.columns.clone();
        Page::Flow(page)
    }

    fn runs(&self) -> Vec<PlacedTextRun> {
        let mut doc: Document = make_doc(vec![self.page()]);
        doc.styles.word_compatibility_mode = self.mode;
        doc.styles.default_tab_stop_pt = self.default_stop;
        let source: String = generate_typst(&doc).unwrap().source;
        compiled_text_runs(&source, 0).unwrap()
    }

    /// The text of the paragraph as it stands on its lines, without the marks
    /// that a tab leaves on a line of its own.
    fn placed(&self) -> Vec<Placed> {
        let runs: Vec<PlacedTextRun> = self.runs();
        let mut baselines: Vec<f64> = Vec::new();
        for run in &runs {
            if !baselines
                .iter()
                .any(|at| (at - run.baseline_pt).abs() < 0.5)
            {
                baselines.push(run.baseline_pt);
            }
        }
        baselines.sort_by(f64::total_cmp);
        runs.into_iter()
            .filter(|run| !run.text.trim_matches(['\u{2060}', ' ']).is_empty())
            .map(|run| Placed {
                line: baselines
                    .iter()
                    .position(|at| (at - run.baseline_pt).abs() < 0.5)
                    .unwrap(),
                left: run.left_pt - MARGIN_PT,
                right: run.ink_end_pt - MARGIN_PT,
                text: run.text.trim().to_string(),
            })
            .collect()
    }

    fn find(&self, text: &str) -> Placed {
        let placed: Vec<Placed> = self.placed();
        placed
            .iter()
            .find(|run| run.text == text)
            .unwrap_or_else(|| panic!("no {text:?} in {placed:?}"))
            .clone()
    }
}

#[track_caller]
fn assert_at(actual: f64, expected: f64, of: &Placed) {
    assert!(
        (actual - expected).abs() < 0.05,
        "expected {expected}, got {actual}: {of:?}"
    );
}

#[test]
fn a_tab_goes_to_the_first_stop_after_the_text_before_it() {
    use TabAlignment::{Center, Left, Right};

    let probe = Probe::new("Name:\tValue", &[]);
    let value: Placed = probe.find("Value");
    assert_at(value.left, 36.0, &value);

    let probe = Probe::new(
        "Col1\tCol2\tCol3\tCol4",
        &[(72.0, Left), (150.0, Center), (216.0, Right)],
    );
    let [second, third, fourth] = ["Col2", "Col3", "Col4"].map(|text| probe.find(text));
    assert_at(second.left, 72.0, &second);
    assert_at((third.left + third.right) / 2.0, 150.0, &third);
    assert_at(fourth.right, 216.0, &fourth);

    // Past the last stop the default ones go on.
    let probe = Probe::new("A\tB\tC", &[(100.0, Left)]);
    let [second, third] = ["B", "C"].map(|text| probe.find(text));
    assert_at(second.left, 100.0, &second);
    assert_at(third.left, 108.0, &third);
}

#[test]
fn a_default_stop_is_as_wide_as_the_document_says() {
    let mut probe = Probe::new("Label\tValue", &[]);
    probe.default_stop = Some(40.0);
    let value: Placed = probe.find("Value");
    assert_at(value.left, 40.0, &value);

    // Tabs one after the other each take one stop, also where the stops have
    // no exact binary value (issue #2289).
    let letters: [&str; 8] = ["a", "b", "c", "d", "e", "f", "g", "h"];
    let mut probe = Probe::new(&format!("\t{}", letters.join("\t")), &[]);
    probe.default_stop = Some(35.4);
    for (index, letter) in letters.iter().enumerate() {
        let placed: Placed = probe.find(letter);
        assert_at(placed.left, 35.4 * (index + 1) as f64, &placed);
        assert_eq!(placed.line, 0, "{placed:?}");
    }
    let mut probe = Probe::new("\t\t\t\t\t\t\tseven", &[]);
    probe.default_stop = Some(35.4);
    let seven: Placed = probe.find("seven");
    assert_at(seven.left, 35.4 * 7.0, &seven);
}

#[test]
fn a_document_grid_widens_the_default_stops() {
    // Without w:defaultTabStop, Word in an East Asian language takes 800
    // twips, elsewhere 720 (issue #393).
    let Page::Flow(mut page) = Probe::new("A\tValue", &[]).page() else {
        unreachable!()
    };
    page.line_grid_pitch = Some(18.0);
    page.line_grid_snaps_lines = true;
    let source: String = generate_typst(&make_doc(vec![Page::Flow(page)]))
        .unwrap()
        .source;
    let runs: Vec<PlacedTextRun> = compiled_text_runs(&source, 0).unwrap();
    let value: &PlacedTextRun = runs.iter().find(|run| run.text == "Value").unwrap();
    assert!((value.left_pt - MARGIN_PT - 40.0).abs() < 0.05, "{value:?}");
}

/// The part of the text that ends at the stop, as in exports of Word 16.118.1 and
/// PowerPoint for Mac, except for the two numbers with a decimal comma.
#[test]
fn a_decimal_stop_takes_the_first_decimal_sign_or_the_end_of_the_number() {
    for (number, whole) in [
        ("1,234.56", "1,234"),
        ("12.345", "12"),
        ("0.125", "0"),
        ("1,234", "1,234"),
        ("1,234.567", "1,234"),
        ("1.234.567", "1"),
        ("(12.345)", "(12"),
        ("12%", "12"),
        ("12.345 kg", "12"),
        ("5 of 12.5", "5"),
        ("total", "total"),
        ("1.234,56", "1.234"),
        ("12,5", "12"),
    ] {
        let whole: Placed = Probe::new(whole, &[]).find(whole);
        let probe = Probe::new(
            &format!("Total\t{number}"),
            &[(180.0, TabAlignment::Decimal)],
        );
        let number: Placed = probe.find(number);
        assert_at(number.left, 180.0 - whole.right, &number);
    }
}

#[test]
fn a_leader_fills_the_space_of_the_tab() {
    let mut probe = Probe::new("Heading\t12", &[(144.0, TabAlignment::Right)]);
    probe.stops[0].leader = TabLeader::Dot;
    let heading: Placed = probe.find("Heading");
    let number: Placed = probe.find("12");
    assert_at(number.right, 144.0, &number);
    let dots: Vec<Placed> = probe
        .placed()
        .into_iter()
        .filter(|run| run.text.chars().all(|ch| ch == '.'))
        .collect();
    assert!(dots.len() > 20, "{dots:?}");
    assert!(
        dots.iter()
            .all(|dot| dot.left > heading.right - 0.05 && dot.right < number.left + 0.05),
        "{dots:?}"
    );
}

#[test]
fn a_text_box_keeps_the_leader_of_a_line_that_holds_only_a_tab() {
    let mut line: Paragraph = Paragraph {
        style: ParagraphStyle::default(),
        runs: vec![Run {
            text: "\t".to_string(),
            style: TextStyle::default(),
            href: None,
            footnote: None,
            inline_box: None,
        }],
    };
    line.style.tab_stops = Some(vec![TabStop {
        position: 144.0,
        alignment: TabAlignment::Left,
        leader: TabLeader::Dot,
    }]);
    line.style.paragraph_mark_text_style = Some(Box::default());
    let text_box = FloatingTextBox {
        content: vec![Block::Paragraph(line)],
        wrap_mode: WrapMode::InFront,
        width: 200.0,
        height: 48.0,
        fill: None,
        stroke: None,
        shape_rotation_deg: None,
        padding: Insets::default(),
        vertical_align: TextBoxVerticalAlign::Top,
        clip_text: false,
        vertical_anchor: FrameAnchor::Text,
        vertical_position_align: None,
        horizontal_align: None,
        horizontal_anchor: FrameAnchor::Text,
        offset_x: 0.0,
        offset_y: 0.0,
    };
    let page: Page = make_flow_page(vec![Block::FloatingTextBox(text_box)]);
    let source: String = generate_typst(&make_doc(vec![page])).unwrap().source;
    let runs: Vec<PlacedTextRun> = compiled_text_runs(&source, 0).unwrap();
    let dots: usize = runs.iter().map(|run| run.text.matches('.').count()).sum();
    assert!(dots > 20, "{runs:?}");
}

#[test]
fn a_tab_after_text_that_wraps_goes_on_from_its_last_line() {
    use TabAlignment::{Center, Left, Right};

    let last_line = |probe: &Probe| -> Placed {
        probe
            .placed()
            .into_iter()
            .find(|run| run.line == 1)
            .expect("the text fills two lines")
    };
    for probe in [
        Probe::new(&format!("{LONG}\t12"), &[(TEXT_PT, Right)]),
        Probe::new(&format!("{LONG}\t12"), &[(TEXT_PT, Right)]).legacy(),
    ] {
        let title: Placed = last_line(&probe);
        let number: Placed = probe.find("12");
        assert!(title.left.abs() < 0.05 && title.right < 200.0, "{title:?}");
        assert_eq!(number.line, 1);
        assert_at(number.right, TEXT_PT, &number);
    }

    // Each kind of stop, and more than one tab on that line.
    let probe = Probe::new(
        &format!("{LONG}\tmid\t12"),
        &[(200.0, Center), (TEXT_PT, Right)],
    );
    let [mid, number] = ["mid", "12"].map(|text| probe.find(text));
    assert_eq!((mid.line, number.line), (1, 1));
    assert_at((mid.left + mid.right) / 2.0, 200.0, &mid);
    assert_at(number.right, TEXT_PT, &number);
    let probe = Probe::new(&format!("{LONG}\tnext"), &[(210.0, Left)]);
    let next: Placed = probe.find("next");
    assert_eq!(next.line, 1);
    assert_at(next.left, 210.0, &next);

    // Without a stop, the next multiple of 36pt after the last word.
    let probe = Probe::new(&format!("{LONG}\tnext"), &[]);
    let (title, next): (Placed, Placed) = (last_line(&probe), probe.find("next"));
    assert_eq!(next.line, 1);
    assert_at(
        next.left,
        ((title.right / 36.0).floor() + 1.0) * 36.0,
        &next,
    );

    // The text after a tab wraps too, and a tab follows it.
    let probe = Probe::new(
        &format!("Start\t{LONG}\t12"),
        &[(60.0, Left), (TEXT_PT, Right)],
    );
    let number: Placed = probe.find("12");
    assert_eq!(number.line, 1);
    assert_at(number.right, TEXT_PT, &number);
}

/// Typst lays a document out at most five times, so a tab must not wait for the
/// layout of the ones before it.
#[test]
fn each_of_many_tabs_after_text_that_wraps_finds_its_stop() {
    const TABS: usize = 12;
    let text: String = (0..TABS)
        .map(|index| format!("{LONG}\tstop{index} "))
        .collect();
    let probe = Probe::new(&text, &[(250.0, TabAlignment::Left)]);
    for (probe, is_justified) in [(probe.clone(), false), (probe.justified(), true)] {
        let placed: Vec<Placed> = probe.placed();
        for index in 0..TABS {
            let name: String = format!("stop{index}");
            let field: &Placed = placed
                .iter()
                .find(|run| run.text.starts_with(&name))
                .unwrap_or_else(|| panic!("no {name} in {placed:#?}"));
            assert_eq!(field.line, 2 * index + 1, "{placed:#?}");
            // TODO(justified tabs): the spaces before a tab are stretched too,
            // so only the last line of a justified paragraph shows the stop.
            if is_justified && index + 1 < TABS {
                assert_at(field.right, TEXT_PT, field);
            } else {
                assert_at(field.left, 250.0, field);
            }
        }
    }
}

#[test]
fn text_at_a_stop_in_the_right_indent_stays_on_the_line() {
    use TabAlignment::{Left, Right};

    // Long text that ends 27pt before the stop, past the end of the line for
    // a number.
    let near = "Words set to end close to the edge of this text column with";
    let end: f64 = Probe::new(near, &[]).find(near).right;
    assert!((260.0..270.0).contains(&end), "{end}");

    for stop in [TEXT_PT, 285.0] {
        for text in ["Short", near, LONG] {
            let probe = Probe::new(&format!("{text}\t12"), &[(stop, Right)]).right_indent(30.0);
            let number: Placed = probe.find("12");
            assert_eq!(number.line, usize::from(text == LONG), "{text}");
            assert_at(number.right, stop, &number);
        }
    }
    let probe = Probe::new("Short\tleft", &[(280.0, Left)]).right_indent(30.0);
    let left: Placed = probe.find("left");
    assert_eq!(left.line, 0);
    assert_at(left.left, 280.0, &left);
}

#[test]
fn an_aligned_stop_past_the_margin_acts_at_the_end_of_the_line() {
    let probe = |text: &str| Probe::new(text, &[(330.0, TabAlignment::Right)]);
    for text in ["Short\t12".to_string(), format!("{LONG}\t12")] {
        let number: Placed = probe(&text).find("12");
        assert_at(number.right, TEXT_PT, &number);
        let number: Placed = probe(&text).right_indent(30.0).find("12");
        assert_at(number.right, 270.0, &number);
        // Word up to 2010 keeps the stop where it is.
        for right_indent in [0.0, 30.0] {
            let number: Placed = probe(&text).right_indent(right_indent).legacy().find("12");
            assert_at(number.right, 330.0, &number);
        }
    }
}

#[test]
fn a_tab_moves_to_the_next_line_with_a_word_that_does_not_fit() {
    use TabAlignment::Right;

    let near = "Words set to end close to the edge of this text column with a";
    let end: f64 = Probe::new(near, &[]).find(near).right;
    assert!((262.0..295.0).contains(&end), "{end}");
    let text: String = format!("{near}\t12345678");
    let number: Placed = Probe::new(&text, &[(TEXT_PT, Right)]).find("12345678");
    assert_eq!(number.line, 1);
    assert_at(number.right, TEXT_PT, &number);

    // Word up to 2010 lets it pass the margin.
    let number: Placed = Probe::new(&text, &[(TEXT_PT, Right)])
        .legacy()
        .find("12345678");
    assert_eq!(number.line, 0);
    assert_at(number.left, end, &number);

    // Default stops after text that ends at the margin wrap the same way, and
    // up to Word 2010 run on past it.
    let text = "a\tb\tc\td";
    let probe = Probe::new(text, &[(TEXT_PT, Right)]);
    for (line, letter) in ["b", "c", "d"].into_iter().enumerate() {
        let placed: Placed = probe.find(letter);
        assert_eq!(placed.line, line, "{placed:?}");
        assert_at(placed.right, TEXT_PT, &placed);
    }
    let probe = probe.legacy();
    let [third, fourth] = ["c", "d"].map(|letter| probe.find(letter));
    assert_eq!((third.line, fourth.line), (0, 0));
    assert_at(third.left, 324.0, &third);
    assert_at(fourth.left, 360.0, &fourth);
}

#[test]
fn spaces_beside_a_tab_count_for_the_position_only_before_it() {
    let word: Placed = Probe::new("Left", &[]).find("Left");
    let stops = [
        (word.right + 1.0, TabAlignment::Left),
        (100.0, TabAlignment::Left),
    ];
    // The space passes the first stop (issue #2344).
    let end: Placed = Probe::new("Left \tEnd", &stops).find("End");
    assert_at(end.left, 100.0, &end);
    let end: Placed = Probe::new("Left\tEnd", &stops).find("End");
    assert_at(end.left, word.right + 1.0, &end);

    // The spaces after a number do not move it off its stop.
    let number: Placed = Probe::new("Left\t12   ", &[(TEXT_PT, TabAlignment::Right)]).find("12");
    assert_eq!(number.line, 0);
    assert_at(number.right, TEXT_PT, &number);
}

#[test]
fn a_tab_after_a_line_break_counts_from_its_own_line() {
    // Issue #2451.
    let probe = Probe::new("A first line of text\ntwo\tNext", &[]);
    let next: Placed = probe.find("Next");
    assert_eq!(next.line, 1);
    assert_at(next.left, 36.0, &next);

    // The same where the break stands after a tab.
    let probe = Probe::new(
        "Label\tRight\nsecond\tEnd",
        &[(TEXT_PT, TabAlignment::Right)],
    );
    let [right, end] = ["Right", "End"].map(|text| probe.find(text));
    assert_eq!((right.line, end.line), (0, 1));
    assert_at(right.right, TEXT_PT, &right);
    assert_at(end.right, TEXT_PT, &end);
}

#[test]
fn tabs_in_columns_end_at_the_column() {
    for text in ["Short\t12", "Some words that need two lines\t12"] {
        let mut probe = Probe::new(text, &[(200.0, TabAlignment::Right)]);
        probe.columns = Some(ColumnLayout {
            num_columns: 2,
            spacing: 20.0,
            column_widths: None,
            column_gaps: None,
            has_separator: false,
        });
        let number: Placed = probe.find("12");
        assert_at(number.right, 140.0, &number);
    }
}

#[test]
fn a_last_line_that_holds_only_tabs_keeps_its_height() {
    let baseline_below = |text: &str| -> f64 {
        let Page::Flow(mut page) = Probe::new(text, &[]).page() else {
            unreachable!()
        };
        page.content.push(make_paragraph("Below"));
        let source: String = generate_typst(&make_doc(vec![Page::Flow(page)]))
            .unwrap()
            .source;
        let runs: Vec<PlacedTextRun> = compiled_text_runs(&source, 0).unwrap();
        runs.iter()
            .find(|run| run.text == "Below")
            .unwrap()
            .baseline_pt
    };
    let one: f64 = baseline_below("one");
    let two: f64 = baseline_below("one\ntwo");
    let tabs: f64 = baseline_below(&format!("one{}", "\t".repeat(9)));
    assert!(two > one + 5.0);
    assert!((tabs - two).abs() < 0.05, "{tabs} != {two}");
}
