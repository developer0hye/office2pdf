//! The data bars of a sheet, read from hand-written parts.
//!
//! The lengths and axes are those that Excel for Mac 16.118 prints for the
//! same values and bounds.

use super::cond_fmt_rule_tests::{Sheet, block, first_table, styles, workbook_with_styles};
use super::*;
use crate::ir::{DataBarAxis, DataBarInfo};

const BLUE: Color = Color {
    r: 0x63,
    g: 0x8E,
    b: 0xC6,
};
const RED: Color = Color { r: 255, g: 0, b: 0 };
const GREEN: Color = Color {
    r: 0,
    g: 0xB0,
    b: 0x50,
};
const MIXED: [&str; 5] = ["-7", "-3", "1", "4", "13"];
const POSITIVE: [&str; 5] = ["2", "4", "6", "8", "10"];
const FROM_LOWEST: &str = r#"<cfvo type="min"/><cfvo type="max"/>"#;
const AUTOMATIC: &str = r#"<x14:cfvo type="autoMin"/><x14:cfvo type="autoMax"/>"#;
const NEGATIVE_COLORS: &str =
    r#"<x14:negativeFillColor rgb="FFFF0000"/><x14:axisColor rgb="FF000000"/>"#;

/// The rule of the main part, joined to the extension by its id.
fn main_rule(attributes: &str, bounds: &str) -> String {
    block(
        "A1:A5",
        &format!(
            r#"<cfRule type="dataBar" priority="1"><dataBar{attributes}>{bounds}<color rgb="FF638EC6"/></dataBar><extLst><ext uri="{{B025F937-C7B1-47D3-B67F-A62EFF666E3E}}"><x14:id>{{BAR}}</x14:id></ext></extLst></cfRule>"#
        ),
    )
}

/// The part of the rule in the extension. `rule` holds attributes that only a
/// rule of its own has.
fn extension_rule(rule: &str, attributes: &str, content: &str) -> String {
    format!(
        r#"<x14:conditionalFormatting><x14:cfRule type="dataBar" id="{{BAR}}"{rule}><x14:dataBar minLength="0" maxLength="100"{attributes}>{content}</x14:dataBar></x14:cfRule><xm:sqref>A1:A5</xm:sqref></x14:conditionalFormatting>"#
    )
}

fn column(values: &[&str], rules: String, extension_rules: String) -> Table {
    let references: Vec<String> = (1..=values.len()).map(|row| format!("A{row}")).collect();
    let cells: Vec<(&str, &str)> = references
        .iter()
        .map(String::as_str)
        .zip(values.iter().copied())
        .collect();
    first_table(&workbook_with_styles(
        &[
            Sheet {
                name: "Bars",
                cells: &cells,
                rules,
                extension_rules,
                ..Sheet::default()
            },
            Sheet {
                name: "Limits",
                cells: &[("A1", "4"), ("A2", "8")],
                ..Sheet::default()
            },
        ],
        "",
        &styles("", ""),
    ))
}

fn bars(table: &Table) -> Vec<Option<DataBarInfo>> {
    table
        .rows
        .iter()
        .map(|row| row.cells[0].data_bar.clone())
        .collect()
}

/// The length of each bar in percent of the cell, negative where the bar runs
/// back, and the place of its axis.
fn lengths(table: &Table) -> Vec<Option<(f64, Option<f64>)>> {
    let rounded = |value: f64| (value * 10.0).round() / 10.0;
    bars(table)
        .iter()
        .map(|bar| {
            let bar: &DataBarInfo = bar.as_ref()?;
            let sign: f64 = if bar.is_reversed { -1.0 } else { 1.0 };
            let axis: Option<f64> = bar.axis.as_ref().map(|axis| rounded(axis.position_pct));
            Some((sign * rounded(bar.fill_pct), axis))
        })
        .collect()
}

#[test]
fn the_extension_adds_an_axis_and_a_color_for_negative_bars() {
    let table: Table = column(
        &MIXED,
        main_rule("", FROM_LOWEST),
        extension_rule(
            "",
            r#" gradient="0""#,
            &format!("{AUTOMATIC}{NEGATIVE_COLORS}"),
        ),
    );
    let bar = |color: Color, fill_pct: f64| {
        Some(DataBarInfo {
            is_gradient: false,
            is_reversed: color == RED,
            axis: Some(DataBarAxis {
                position_pct: 35.0,
                color: Some(Color::black()),
            }),
            ..DataBarInfo::new(color, fill_pct)
        })
    };
    assert_eq!(
        bars(&table),
        [
            bar(RED, 35.0),
            bar(RED, 15.0),
            bar(BLUE, 5.0),
            bar(BLUE, 20.0),
            bar(BLUE, 65.0),
        ]
    );
}

#[test]
fn automatic_bounds_take_the_zero_in() {
    let classic: Table = column(&POSITIVE, main_rule("", FROM_LOWEST), String::new());
    assert_eq!(
        bars(&classic),
        [10.0, 30.0, 50.0, 70.0, 90.0].map(|length| Some(DataBarInfo::new(BLUE, length)))
    );
    let with = |values: &[&str], bounds: &str| {
        let extension: String = extension_rule("", "", bounds);
        lengths(&column(values, main_rule("", FROM_LOWEST), extension))
    };
    assert_eq!(
        with(&POSITIVE, AUTOMATIC),
        [20.0, 40.0, 60.0, 80.0, 100.0].map(|length| Some((length, None)))
    );
    // The lowest value is the bound itself, which leaves no bar.
    assert_eq!(
        with(&POSITIVE, r#"<x14:cfvo type="min"/><x14:cfvo type="max"/>"#),
        [
            None,
            Some((25.0, None)),
            Some((50.0, None)),
            Some((75.0, None)),
            Some((100.0, None))
        ]
    );
    let below_zero: String = format!("{AUTOMATIC}{NEGATIVE_COLORS}");
    assert_eq!(
        with(&["-8", "-6", "-4", "-2"], &below_zero),
        [-100.0, -75.0, -50.0, -25.0].map(|length| Some((length, None)))
    );
}

#[test]
fn the_axis_can_stand_in_the_middle_or_be_left_out() {
    let with = |attribute: &str| {
        lengths(&column(
            &MIXED,
            main_rule("", FROM_LOWEST),
            extension_rule("", attribute, &format!("{AUTOMATIC}{NEGATIVE_COLORS}")),
        ))
    };
    let share = |value: f64| (value / 26.0 * 1000.0).round() / 10.0;
    assert_eq!(
        with(r#" axisPosition="middle""#),
        [-7.0, -3.0, 1.0, 4.0, 13.0].map(|value| Some((share(value), Some(50.0))))
    );
    assert_eq!(
        with(r#" axisPosition="none""#),
        [
            None,
            Some((20.0, None)),
            Some((40.0, None)),
            Some((55.0, None)),
            Some((100.0, None))
        ]
    );
}

/// The bars on both sides of zero share out the shortest length. Bars that
/// all run to the left keep it, and an axis stands where they end.
#[test]
fn stated_lengths_count_from_zero_on_either_side() {
    let with = |values: &[&str], attribute: &str, bounds: &str| {
        lengths(&column(
            values,
            main_rule(r#" minLength="10" maxLength="90""#, FROM_LOWEST),
            extension_rule("", attribute, &format!("{bounds}{NEGATIVE_COLORS}")),
        ))
    };
    let growing: [&str; 4] = ["0", "2", "5", "10"];
    assert_eq!(
        with(&growing, r#" axisPosition="none""#, AUTOMATIC),
        [10.0, 26.0, 50.0, 90.0].map(|length| Some((length, None)))
    );
    assert_eq!(
        with(&growing, "", AUTOMATIC),
        [5.0, 21.0, 45.0, 85.0].map(|length| Some((length, None)))
    );
    assert_eq!(
        with(&["-7", "-3", "0", "4", "13"], "", AUTOMATIC),
        [-33.0, -17.0, 5.0, 21.0, 57.0].map(|length| Some((length, Some(38.0))))
    );
    assert_eq!(
        with(&["-8", "-4", "0"], "", AUTOMATIC),
        [-85.0, -45.0, 5.0].map(|length| Some((length, Some(90.0))))
    );
    let own_bounds: &str = r#"<x14:cfvo type="min"/><x14:cfvo type="max"/>"#;
    assert_eq!(
        with(&["2", "6", "10"], "", own_bounds),
        [10.0, 50.0, 90.0].map(|length| Some((length, None)))
    );
    assert_eq!(
        with(&["-8", "-5", "-2"], "", own_bounds),
        [-90.0, -50.0, -10.0].map(|length| Some((length, Some(90.0))))
    );
}

/// The main part states the lengths. Without them Excel takes those of the
/// extension only if they are the whole cell.
#[test]
fn other_lengths_of_the_extension_do_not_count() {
    let with = |main: &str, extension: &str| {
        let rule: String = extension_rule("", r#" axisPosition="none""#, AUTOMATIC)
            .replace(r#" minLength="0" maxLength="100""#, extension);
        lengths(&column(&["0", "10"], main_rule(main, FROM_LOWEST), rule))
            .into_iter()
            .map(|bar| bar.map_or(0.0, |(length, _)| length))
            .collect::<Vec<f64>>()
    };
    let (whole, part) = (
        r#" minLength="0" maxLength="100""#,
        r#" minLength="20" maxLength="60""#,
    );
    assert_eq!(with("", whole), [0.0, 100.0]);
    assert_eq!(with("", part), [10.0, 90.0]);
    assert_eq!(with(part, whole), [20.0, 60.0]);
    assert_eq!(with(whole, part), [0.0, 100.0]);
}

/// Between two equal bounds nothing is left to share out.
#[test]
fn equal_bounds_tell_only_the_side_of_a_value() {
    let with = |values: &[&str], bound: &str| {
        lengths(&column(
            values,
            main_rule(
                "",
                &format!(r#"<cfvo type="num" val="{bound}"/><cfvo type="num" val="{bound}"/>"#),
            ),
            extension_rule(
                "",
                "",
                &format!(
                    r#"<x14:cfvo type="num"><xm:f>{bound}</xm:f></x14:cfvo><x14:cfvo type="num"><xm:f>{bound}</xm:f></x14:cfvo>{NEGATIVE_COLORS}"#
                ),
            ),
        ))
    };
    assert_eq!(
        with(&["4", "5", "6"], "5"),
        [None, Some((50.0, None)), Some((100.0, None))]
    );
    assert_eq!(
        with(&["-7", "-5", "1"], "-5"),
        [Some((-100.0, None)), Some((-50.0, None)), None]
    );
}

/// Neither a bar nor the axis shows beside what is not a number, and a
/// negative bar without a colour leaves its place empty.
#[test]
fn cells_without_a_number_and_bars_without_a_color_stay_empty() {
    let of = |values: &[&str], colors: &str| {
        lengths(&column(
            values,
            main_rule("", FROM_LOWEST),
            extension_rule("", "", &format!("{AUTOMATIC}{colors}")),
        ))
    };
    assert_eq!(
        of(&["-5", "", "'text", "TRUE", "5"], NEGATIVE_COLORS),
        [
            Some((-50.0, Some(50.0))),
            None,
            None,
            None,
            Some((50.0, Some(50.0)))
        ]
    );
    assert_eq!(
        of(&["-5", "5"], ""),
        [Some((-0.0, Some(50.0))), Some((50.0, Some(50.0)))]
    );
}

#[test]
fn an_outline_takes_the_colors_that_are_stated_for_it() {
    let outlines = |attributes: &str| -> Vec<Option<Color>> {
        let colors: &str = r#"<x14:borderColor rgb="FF00B050"/><x14:negativeFillColor rgb="FFFF0000"/><x14:negativeBorderColor rgb="FFFF0000"/>"#;
        bars(&column(
            &["-1", "1"],
            main_rule("", FROM_LOWEST),
            extension_rule("", attributes, &format!("{AUTOMATIC}{colors}")),
        ))
        .into_iter()
        .map(|bar| bar.expect("a bar").border_color)
        .collect()
    };
    assert_eq!(outlines(""), [None, None]);
    assert_eq!(outlines(r#" border="1""#), [Some(GREEN), Some(GREEN)]);
    assert_eq!(
        outlines(r#" border="1" negativeBarBorderColorSameAsPositive="0""#),
        [Some(RED), Some(GREEN)]
    );
}

/// Excel writes a bar whose bounds stand on another sheet into the extension
/// alone.
#[test]
fn a_bar_of_the_extension_alone_is_a_rule_of_its_own() {
    let bounds: &str = r#"<x14:cfvo type="num"><xm:f>Limits!$A$1</xm:f></x14:cfvo><x14:cfvo type="num"><xm:f>Limits!$A$2</xm:f></x14:cfvo><x14:fillColor rgb="FF00B050"/>"#;
    let table: Table = column(
        &POSITIVE,
        String::new(),
        extension_rule(
            r#" priority="1""#,
            r#" direction="rightToLeft" gradient="0""#,
            bounds,
        ),
    );
    let bar = |fill_pct: f64| {
        Some(DataBarInfo {
            is_gradient: false,
            is_right_to_left: true,
            ..DataBarInfo::new(GREEN, fill_pct)
        })
    };
    assert_eq!(
        bars(&table),
        [None, None, bar(50.0), bar(100.0), bar(100.0)]
    );
}

#[test]
fn a_bar_can_stand_without_its_value() {
    let table: Table = column(
        &POSITIVE,
        main_rule(r#" showValue="0""#, FROM_LOWEST),
        String::new(),
    );
    assert!(bars(&table).iter().all(Option::is_some));
    let mut texts = table.rows.iter().map(|row| cell_text(&row.cells[0]));
    assert!(texts.all(|text| text.is_empty()));
    let with_text: Table = column(
        &["1", "'note"],
        main_rule(r#" showValue="0""#, FROM_LOWEST),
        String::new(),
    );
    assert_eq!(cell_text(&with_text.rows[1].cells[0]), "note");
}
