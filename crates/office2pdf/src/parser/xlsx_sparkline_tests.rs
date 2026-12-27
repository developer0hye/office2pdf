//! The sparklines of a sheet, read from hand-written parts.

use super::cond_fmt_rule_tests::{Sheet, first_table, styles, workbook_with_styles};
use super::*;
use crate::ir::{SparklineEdge, SparklineInfo, SparklineKind};

const SERIES: Color = Color {
    r: 0x37,
    g: 0x60,
    b: 0x92,
};
const LOW: Color = Color { r: 1, g: 0, b: 0 };
const HIGH: Color = Color { r: 2, g: 0, b: 0 };
const FIRST: Color = Color { r: 3, g: 0, b: 0 };
const LAST: Color = Color { r: 4, g: 0, b: 0 };
const NEGATIVE: Color = Color { r: 5, g: 0, b: 0 };
const MARKERS: Color = Color { r: 6, g: 0, b: 0 };
const AXIS: Color = Color { r: 7, g: 0, b: 0 };

/// The colours in the order that Excel writes them.
const COLORS: &str = r#"<x14:colorSeries rgb="FF376092"/><x14:colorNegative rgb="FF050000"/><x14:colorAxis rgb="FF070000"/><x14:colorMarkers rgb="FF060000"/><x14:colorFirst rgb="FF030000"/><x14:colorLast rgb="FF040000"/><x14:colorHigh rgb="FF020000"/><x14:colorLow rgb="FF010000"/>"#;

const MIXED: [Option<f64>; 5] = [Some(3.0), Some(-2.0), None, Some(7.0), Some(1.0)];

/// The sparklines of one group with these attributes: F1 for [`MIXED`] and F2
/// for a row of 2, 4 and 20.
fn pair(attributes: &str) -> [SparklineInfo; 2] {
    pair_with("", attributes)
}

/// The same with these `<cols>` in the sheet.
fn pair_with(columns: &str, attributes: &str) -> [SparklineInfo; 2] {
    of_sources(columns, attributes, ["A1:E1", "A2:E2"])
        .map(|sparkline| sparkline.expect("a sparkline in column F"))
}

/// The same for the cells `sources`.
fn of_sources(columns: &str, attributes: &str, sources: [&str; 2]) -> [Option<SparklineInfo>; 2] {
    let sparkline = |row: usize| {
        format!(
            "<x14:sparkline><xm:f>Data!{}</xm:f><xm:sqref>F{row}</xm:sqref></x14:sparkline>",
            sources[row - 1]
        )
    };
    let group: String = format!(
        r#"<extLst><ext uri="{{05C60535-1F16-4fd2-B633-F4F36F0B64E0}}"><x14:sparklineGroups><x14:sparklineGroup{attributes}>{COLORS}<x14:sparklines>{}{}</x14:sparklines></x14:sparklineGroup></x14:sparklineGroups></ext></extLst>"#,
        sparkline(1),
        sparkline(2)
    );
    let table: Table = first_table(&workbook_with_styles(
        &[Sheet {
            name: "Data",
            cells: &[
                ("A1", "3"),
                ("B1", "-2"),
                ("D1", "7"),
                ("E1", "1"),
                ("A2", "2"),
                ("B2", "4"),
                ("C2", "20"),
            ],
            before_cells: columns,
            rules: group,
            ..Sheet::default()
        }],
        "",
        &styles("", ""),
    ));
    [0, 1].map(|row| {
        let cell: &TableCell = &table.rows[row].cells[5];
        cell.sparkline.clone()
    })
}

#[test]
fn a_right_to_left_group_turns_its_values_around() {
    let [sparkline, _] = pair(r#" type="column" displayEmptyCellsAs="gap" rightToLeft="1""#);
    let mut expected = MIXED;
    expected.reverse();
    assert_eq!(sparkline.values, expected);
}

#[test]
fn a_place_without_a_value_keeps_its_width() {
    let [gap, _] = pair(r#" displayEmptyCellsAs="gap""#);
    assert_eq!(gap.values, MIXED);
    let [span, _] = pair(r#" displayEmptyCellsAs="span""#);
    assert_eq!(span.values, MIXED);
    let [zero, _] = pair("");
    assert_eq!(zero.values[2], Some(0.0));
}

#[test]
fn a_group_says_what_its_sparklines_draw() {
    let [line, _] = pair(r#" displayEmptyCellsAs="gap""#);
    assert_eq!(
        line,
        SparklineInfo {
            point_colors: vec![None; 5],
            ..SparklineInfo::line(MIXED.to_vec(), SERIES)
        }
    );
    let [column, _] =
        pair(r#" type="column" lineWeight="2.25" displayEmptyCellsAs="span" displayXAxis="1""#);
    assert_eq!(
        column,
        SparklineInfo {
            kind: SparklineKind::Column,
            line_weight_pt: 2.25,
            axis_color: Some(AXIS),
            joins_gaps: true,
            ..line
        }
    );
    let [blocks, _] = pair(r#" type="stacked""#);
    assert_eq!(blocks.kind, SparklineKind::WinLoss);
}

#[test]
fn a_point_takes_the_first_mark_that_fits() {
    let all: &str = r#" markers="1" high="1" low="1" first="1" last="1" negative="1" displayEmptyCellsAs="gap""#;
    let [line, _] = pair(all);
    assert_eq!(
        line.point_colors,
        [Some(FIRST), Some(LOW), None, Some(HIGH), Some(LAST)]
    );
    let [negative, rising] = pair(r#" markers="1" negative="1" displayEmptyCellsAs="gap""#);
    assert_eq!(
        negative.point_colors,
        [
            Some(MARKERS),
            Some(NEGATIVE),
            None,
            Some(MARKERS),
            Some(MARKERS)
        ]
    );
    assert_eq!(rising.point_colors[3..], [None, None]);
    // Only a line has a marker at each point.
    let [columns, _] = pair(r#" type="column" markers="1" high="1" displayEmptyCellsAs="gap""#);
    assert_eq!(columns.point_colors, [None, None, None, Some(HIGH), None]);
    // The colours go along with the values.
    let [turned, _] = pair(r#" first="1" rightToLeft="1" displayEmptyCellsAs="gap""#);
    assert_eq!(turned.point_colors, [None, None, None, None, Some(FIRST)]);
}

#[test]
fn the_edges_come_from_the_group_or_are_stated() {
    use SparklineEdge::{Group, OwnValues, Stated};
    let edges = |attributes: &str| {
        pair(attributes).map(|sparkline| (sparkline.lower_edge, sparkline.upper_edge))
    };
    assert_eq!(edges(""), [(OwnValues, OwnValues); 2]);
    assert_eq!(
        edges(r#" minAxisType="group" maxAxisType="group""#),
        [(Group(-2.0), Group(20.0)); 2]
    );
    assert_eq!(
        edges(r#" minAxisType="custom" manualMin="1.5" manualMax="9""#),
        [(Stated(1.5), OwnValues); 2]
    );
}

#[test]
fn hidden_cells_have_no_place() {
    let hidden = |attributes: &str| {
        let [sparkline, _] = pair_with(
            r#"<cols><col min="2" max="3" width="9" hidden="1"/></cols>"#,
            attributes,
        );
        sparkline.values
    };
    assert_eq!(
        hidden(r#" displayEmptyCellsAs="gap""#),
        [Some(3.0), Some(7.0), Some(1.0)]
    );
    assert_eq!(
        hidden(r#" displayEmptyCellsAs="gap" displayHidden="1""#),
        MIXED
    );
}

/// The cells of a sheet are too many to be read for one sparkline.
#[test]
fn a_source_longer_than_a_column_is_left_out() {
    let [whole_sheet, whole_row] = of_sources("", "", ["A1:XFD1048576", "A2:XFD2"]);
    assert!(whole_sheet.is_none());
    assert_eq!(
        whole_row.expect("a sparkline of a row").values.len(),
        16_384
    );
}
