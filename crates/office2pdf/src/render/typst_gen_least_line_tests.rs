//! Lines under a `w:lineRule="atLeast"` (issue #2285). Word for Mac 16.118 gives each line
//! the larger of its natural height and the stated one, and puts what the rule adds above
//! the baseline, so the space below the baseline does not change. The last test is about a
//! spacing multiple below single on a line with a large list label (issue #2374).

use super::*;
use crate::ir::LineSpacing;
use crate::render::pdf::{compiled_text_runs, font_line_metrics_em};

const FAMILY: &str = "Libertinus Serif";

fn run(text: &str, size: f64) -> Run {
    Run {
        text: text.to_string(),
        style: TextStyle {
            font_family: Some(FAMILY.to_string()),
            font_size: Some(size),
            ..TextStyle::default()
        },
        href: None,
        footnote: None,
        inline_box: None,
    }
}

fn paragraph(runs: Vec<Run>, least: Option<f64>) -> Paragraph {
    Paragraph {
        style: ParagraphStyle {
            line_spacing: least.map(LineSpacing::AtLeast),
            space_before: Some(0.0),
            space_after: Some(0.0),
            ..ParagraphStyle::default()
        },
        runs,
    }
}

fn in_cell(content: Vec<Block>) -> Vec<Block> {
    vec![Block::Table(Table {
        column_widths: vec![300.0],
        rows: vec![TableRow {
            height: None,
            minimum_height: None,
            cant_split: false,
            cells: vec![TableCell {
                content,
                ..TableCell::default()
            }],
        }],
        ..Table::default()
    })]
}

/// The baselines of the runs `labels` in points.
fn baselines<const N: usize>(blocks: Vec<Block>, labels: [&str; N]) -> [f64; N] {
    let source: String = generate_typst(&make_doc(vec![make_flow_page(blocks)]))
        .unwrap()
        .source;
    let runs = compiled_text_runs(&source, 0).unwrap();
    labels.map(|label| {
        runs.iter()
            .find(|run| run.text.contains(label))
            .unwrap_or_else(|| panic!("{label} is not drawn:\n{source}"))
            .baseline_pt
    })
}

fn natural_line_pt(size: f64) -> f64 {
    font_line_metrics_em(FAMILY).unwrap().2 * size
}

fn assert_near(actual: f64, expected: f64, case: &str) {
    assert!(
        (actual - expected).abs() < 0.02,
        "{case}: {actual}pt, expected {expected}pt"
    );
}

#[test]
fn a_line_is_at_least_as_high_as_stated_and_grows_above_its_baseline() {
    for cell in [false, true] {
        for size in [8.0, 24.0] {
            let lines = |least: Option<f64>| {
                let blocks = vec![
                    Block::Paragraph(paragraph(vec![run("First\nSecond", size)], least)),
                    Block::Paragraph(paragraph(vec![run("Third", 10.0)], None)),
                ];
                baselines(
                    if cell { in_cell(blocks) } else { blocks },
                    ["First", "Second", "Third"],
                )
            };
            let natural = lines(None);
            for least in [1.15, 6.0, 18.0, 40.0] {
                let case = format!("{size}pt under {least}pt, in a cell: {cell}");
                let extra: f64 = (least - natural_line_pt(size)).max(0.0);
                let [first, second, third] = lines(Some(least));
                assert_near(first, natural[0] + extra, &format!("first line, {case}"));
                assert_near(
                    second - first,
                    natural[1] - natural[0] + extra,
                    &format!("second line, {case}"),
                );
                assert_near(
                    third - second,
                    natural[2] - natural[1],
                    &format!("next paragraph, {case}"),
                );
            }
        }
    }
}

/// The least height is one for the whole paragraph, but only its 8pt line is lower.
#[test]
fn each_line_of_mixed_sizes_meets_the_least_height_on_its_own() {
    const LEAST: f64 = 18.0;
    for cell in [false, true] {
        let lines = |least: Option<f64>| {
            let blocks = vec![
                Block::Paragraph(paragraph(
                    vec![run("Small\n", 8.0), run("Large\n", 24.0), run("Last", 8.0)],
                    least,
                )),
                Block::Paragraph(paragraph(vec![run("Next", 10.0)], None)),
            ];
            let blocks = if cell { in_cell(blocks) } else { blocks };
            baselines(blocks, ["Small", "Large", "Last", "Next"])
        };
        let natural = lines(None);
        let extra: f64 = LEAST - natural_line_pt(8.0);
        let actual = lines(Some(LEAST));
        // One raised line above the first baseline, none more at the large line, and one
        // more at the last.
        for (index, raised) in [1.0, 1.0, 2.0, 2.0].into_iter().enumerate() {
            assert_near(
                actual[index],
                natural[index] + raised * extra,
                &format!("line {index}, in a cell: {cell}"),
            );
        }
    }
}

#[test]
fn an_empty_paragraph_is_at_least_as_high_as_stated() {
    let next = |least: Option<f64>| {
        let mut empty: Paragraph = paragraph(Vec::new(), least);
        empty.style.paragraph_mark_text_style = Some(Box::new(run("", 10.0).style));
        let blocks = vec![
            Block::Paragraph(paragraph(vec![run("Before", 10.0)], None)),
            Block::Paragraph(empty),
            Block::Paragraph(paragraph(vec![run("After", 10.0)], None)),
        ];
        let [before, after] = baselines(blocks, ["Before", "After"]);
        after - before
    };
    let natural: f64 = next(None);
    assert_near(next(Some(2.0)), natural, "under 2pt");
    assert_near(
        next(Some(30.0)),
        natural + 30.0 - natural_line_pt(10.0),
        "under 30pt",
    );
}

#[test]
fn list_items_are_at_least_as_high_as_stated() {
    const GAP: f64 = 6.0;
    let item = |text: &str, least: f64| {
        let mut content = paragraph(vec![run(text, 13.0)], Some(least));
        content.style.space_after = Some(GAP);
        ListItem {
            content: vec![content],
            level: 0,
            start_at: None,
        }
    };
    for least in [2.0, 18.0, 40.0] {
        let list = Block::List(List {
            kind: crate::ir::ListKind::Ordered,
            items: vec![item("First", least), item("Second", least)],
            level_styles: Default::default(),
        });
        let [first, second] = baselines(vec![list], ["First", "Second"]);
        assert_near(
            second - first,
            least.max(natural_line_pt(13.0)) + GAP,
            &format!("under {least}pt"),
        );
    }
}

/// A list label larger than its text raises the line by its own ascent. A spacing multiple
/// below single takes from that line what it takes from a line of the text alone: with a
/// 24pt label beside 10pt text, Word's line is 24.6pt high at `w:line="240"` and 20.8pt at
/// 160, and a line of the text 11.5pt and 7.7pt.
#[test]
fn a_tight_multiple_shortens_a_line_with_a_large_label_by_the_share_of_its_text() {
    let pitches = |multiple: f64| -> (f64, f64) {
        let line = |runs: Vec<Run>, has_label: bool| {
            let mut line = paragraph(runs, None);
            line.style.line_spacing = Some(LineSpacing::Proportional(multiple));
            line.style.has_inline_list_number = has_label;
            Block::Paragraph(line)
        };
        let blocks = vec![
            line(vec![run("One", 10.0)], false),
            line(vec![run("Two", 10.0)], false),
            line(vec![run("1.\t", 24.0), run("Three", 10.0)], true),
        ];
        let [one, two, three] = baselines(blocks, ["One", "Two", "Three"]);
        (two - one, three - two)
    };
    let (single, single_labelled) = pitches(1.0);
    let (tight, tight_labelled) = pitches(160.0 / 240.0);
    assert!(
        single - tight > 3.0,
        "text lines {single:.2} and {tight:.2}pt"
    );
    assert!(
        ((single_labelled - tight_labelled) - (single - tight)).abs() < 0.05,
        "labelled lines {single_labelled:.2} and {tight_labelled:.2}pt, \
         text lines {single:.2} and {tight:.2}pt"
    );
}
