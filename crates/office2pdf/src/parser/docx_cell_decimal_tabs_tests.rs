use super::*;
use crate::ir::{Run, TabLeader, TextStyle};

fn stop(position: f64, alignment: TabAlignment) -> TabStop {
    TabStop {
        position,
        alignment,
        leader: TabLeader::None,
    }
}

fn cell_text(style: ParagraphStyle, runs: &[&str]) -> Vec<String> {
    let mut cell = vec![Block::Paragraph(Paragraph {
        style,
        runs: runs
            .iter()
            .map(|text| Run {
                text: text.to_string(),
                style: TextStyle::default(),
                href: None,
                footnote: None,
                inline_box: None,
            })
            .collect(),
    })];
    write_implied_decimal_tabs(&mut cell);
    let Some(Block::Paragraph(paragraph)) = cell.pop() else {
        unreachable!("the cell holds one paragraph");
    };
    paragraph.runs.into_iter().map(|run| run.text).collect()
}

fn with_stops(stops: &[TabStop]) -> ParagraphStyle {
    ParagraphStyle {
        tab_stops: Some(stops.to_vec()),
        ..ParagraphStyle::default()
    }
}

#[test]
fn a_tab_is_written_on_each_line_before_a_single_decimal_stop() {
    let style = with_stops(&[stop(100.0, TabAlignment::Decimal)]);
    assert_eq!(cell_text(style.clone(), &["12", ".5"]), ["\t12", ".5"]);
    assert_eq!(cell_text(style.clone(), &["", "\t12.5"]), ["", "\t\t12.5"]);
    assert_eq!(
        cell_text(style, &["12.5\n", "1.25"]),
        ["\t12.5\n", "\t1.25"]
    );
}

/// Word 16.118.1 with a stop at 100pt: a line that starts at or past the stop
/// stays where it is, and a hanging first line passes the stop at the indent.
#[test]
fn a_line_takes_the_tabs_that_lead_from_its_start_to_the_stop() {
    for (left, first_line, expected) in [
        (0.0, 0.0, "\t12.5\n\t1.25"),
        (20.0, 10.0, "\t12.5\n\t1.25"),
        (20.0, -20.0, "\t\t12.5\n\t1.25"),
        (120.0, -100.0, "\t12.5\n1.25"),
        (100.0, 0.0, "12.5\n1.25"),
        (0.0, 120.0, "12.5\n\t1.25"),
    ] {
        let style = ParagraphStyle {
            indent_left: Some(left),
            indent_first_line: Some(first_line),
            ..with_stops(&[stop(100.0, TabAlignment::Decimal)])
        };
        assert_eq!(
            cell_text(style, &["12.5\n1.25"]),
            [expected],
            "{left} {first_line}"
        );
    }
}

#[test]
fn a_right_to_left_paragraph_keeps_its_text() {
    let style = ParagraphStyle {
        direction: Some(TextDirection::Rtl),
        ..with_stops(&[stop(100.0, TabAlignment::Decimal)])
    };
    assert_eq!(cell_text(style, &["12.5"]), ["12.5"]);
}

#[test]
fn another_stop_or_none_leaves_the_text_at_the_cell_edge() {
    let decimal = stop(100.0, TabAlignment::Decimal);
    for stops in [
        vec![],
        vec![stop(100.0, TabAlignment::Right)],
        vec![stop(40.0, TabAlignment::Left), decimal],
        vec![decimal, stop(150.0, TabAlignment::Left)],
        vec![decimal, stop(150.0, TabAlignment::Decimal)],
    ] {
        assert_eq!(cell_text(with_stops(&stops), &["12.5"]), ["12.5"]);
    }
}
