//! The icons of a sheet, read from hand-written parts.
//!
//! Which icon a value takes is what Excel for Mac 16.118 prints for the same
//! rules.

use super::cond_fmt_rule_tests::{Sheet, block, first_table, styles, workbook_with_styles};
use super::*;
use crate::ir::{
    ICON_ARROW_DOWN, ICON_ARROW_RIGHT, ICON_ARROW_UP, ICON_BOXES, ICON_CHECK, ICON_CIRCLE,
    ICON_CROSS, ICON_DASH, ICON_DIAMOND, ICON_DISC_CHECK, ICON_DISC_CROSS, ICON_DISC_MARK,
    ICON_FLAG, ICON_HALF_STAR, ICON_LIGHT, ICON_MARK, ICON_QUARTERS, ICON_RATINGS, ICON_STAR,
    ICON_TRIANGLE_DOWN, ICON_TRIANGLE_UP, ICON_WARNING,
};

const VALUES: [&str; 5] = ["1", "2", "3", "4", "5"];

fn rule(content: &str) -> String {
    block(
        "A1:A5",
        &format!(r#"<cfRule type="iconSet" priority="1">{content}</cfRule>"#),
    )
}

fn extension_rule(content: &str) -> String {
    format!(
        r#"<x14:conditionalFormatting><x14:cfRule type="iconSet" priority="1" id="{{ICONS}}">{content}</x14:cfRule><xm:sqref>A1:A5</xm:sqref></x14:conditionalFormatting>"#
    )
}

/// A set whose icons start at the numbers from 1 on.
fn set(name: &str, attributes: &str) -> String {
    let count: usize = name[..1].parse().expect("sets begin with their size");
    let thresholds: String = (0..count)
        .map(|index| format!(r#"<cfvo type="num" val="{}"/>"#, index + 1))
        .collect();
    format!(r#"<iconSet iconSet="{name}"{attributes}>{thresholds}</iconSet>"#)
}

/// The same set as the extension writes it.
fn extension_set(name: &str, attributes: &str, icons: &str) -> String {
    let count: usize = name[..1].parse().expect("sets begin with their size");
    let thresholds: String = (0..count)
        .map(|index| {
            format!(
                r#"<x14:cfvo type="num"><xm:f>{}</xm:f></x14:cfvo>"#,
                index + 1
            )
        })
        .collect();
    format!(r#"<x14:iconSet iconSet="{name}"{attributes}>{thresholds}{icons}</x14:iconSet>"#)
}

fn column(values: &[&str], rules: String, extension_rules: String) -> Table {
    let references: Vec<String> = (1..=values.len()).map(|row| format!("A{row}")).collect();
    let cells: Vec<(&str, &str)> = references
        .iter()
        .map(String::as_str)
        .zip(values.iter().copied())
        .collect();
    let sheet = Sheet {
        name: "Icons",
        cells: &cells,
        rules,
        extension_rules,
        ..Sheet::default()
    };
    first_table(&workbook_with_styles(&[sheet], "", &styles("", "")))
}

/// The icon of each cell, without a value for a cell that has none.
fn icons(table: &Table) -> Vec<&str> {
    table
        .rows
        .iter()
        .map(|row| row.cells[0].icon_text.as_deref().unwrap_or(""))
        .collect()
}

#[test]
fn every_set_has_its_own_icons() {
    let sets: [(&str, &[&str]); 9] = [
        ("3TrafficLights2", &[ICON_LIGHT; 3]),
        ("3Signs", &[ICON_DIAMOND, ICON_WARNING, ICON_CIRCLE]),
        (
            "3Symbols",
            &[ICON_DISC_CROSS, ICON_DISC_MARK, ICON_DISC_CHECK],
        ),
        ("3Symbols2", &[ICON_CROSS, ICON_MARK, ICON_CHECK]),
        ("3Flags", &[ICON_FLAG; 3]),
        ("4RedToBlack", &[ICON_CIRCLE; 4]),
        ("4Rating", &ICON_RATINGS[1..]),
        ("5Rating", &ICON_RATINGS),
        ("5Quarters", &ICON_QUARTERS),
    ];
    for (name, expected) in sets {
        let table = column(
            &VALUES[..expected.len()],
            rule(&set(name, "")),
            String::new(),
        );
        assert_eq!(icons(&table), expected, "{name}");
    }
    let sets_of_the_extension: [(&str, &[&str]); 3] = [
        ("3Stars", &[ICON_STAR, ICON_HALF_STAR, ICON_STAR]),
        (
            "3Triangles",
            &[ICON_TRIANGLE_DOWN, ICON_DASH, ICON_TRIANGLE_UP],
        ),
        ("5Boxes", &ICON_BOXES),
    ];
    for (name, expected) in sets_of_the_extension {
        let rule: String = extension_rule(&extension_set(name, "", ""));
        let table = column(&VALUES[..expected.len()], String::new(), rule);
        assert_eq!(icons(&table), expected, "{name}");
    }
}

/// The discs of the traffic lights are shaded like the arrows, and those of
/// `4RedToBlack` have one colour.
#[test]
fn discs_are_shaded_or_have_one_color() {
    let outlines = |name: &str, count: usize| -> Vec<Option<Color>> {
        column(&VALUES[..count], rule(&set(name, "")), String::new())
            .rows
            .iter()
            .map(|row| row.cells[0].icon_shading.map(|shading| shading.outline))
            .collect()
    };
    let hues = [
        Some(Color::new(0x90, 0x27, 0x1B)),
        Some(Color::new(0xD8, 0x71, 0x03)),
        Some(Color::new(0x25, 0x5E, 0x1B)),
    ];
    assert_eq!(outlines("3TrafficLights1", 3), hues);
    assert_eq!(outlines("3Arrows", 3), hues);
    assert_eq!(outlines("4RedToBlack", 4), [None; 4]);
}

#[test]
fn a_set_can_be_turned_around() {
    let table = column(
        &["1", "2", "3"],
        rule(&set("3Arrows", r#" reverse="1""#)),
        String::new(),
    );
    assert_eq!(
        icons(&table),
        [ICON_ARROW_UP, ICON_ARROW_RIGHT, ICON_ARROW_DOWN]
    );
}

/// `gte="0"` starts an icon above its threshold.
#[test]
fn a_threshold_can_leave_out_its_own_value() {
    let thresholds: &str = r#"<iconSet iconSet="3Arrows"><cfvo type="num" val="0"/><cfvo type="num" val="2" gte="0"/><cfvo type="num" val="3"/></iconSet>"#;
    let table = column(&["2", "2.5", "3"], rule(thresholds), String::new());
    assert_eq!(
        icons(&table),
        [ICON_ARROW_DOWN, ICON_ARROW_RIGHT, ICON_ARROW_UP]
    );
}

#[test]
fn a_rule_can_pick_each_icon() {
    let picked: &str = r#"<x14:cfIcon iconSet="3Flags" iconId="0"/><x14:cfIcon iconSet="NoIcons" iconId="0"/><x14:cfIcon iconSet="3Symbols" iconId="2"/>"#;
    let content: String = extension_set("3Arrows", r#" custom="1""#, picked);
    let table = column(&["1", "2", "3"], String::new(), extension_rule(&content));
    assert_eq!(icons(&table), [ICON_FLAG, "", ICON_DISC_CHECK]);
}

#[test]
fn icons_can_stand_without_the_numbers() {
    let table = column(
        &["1", "'text", "3"],
        rule(&set("3TrafficLights1", r#" showValue="0""#)),
        String::new(),
    );
    assert_eq!(icons(&table), [ICON_CIRCLE, "", ICON_CIRCLE]);
    let texts: Vec<String> = table
        .rows
        .iter()
        .map(|row| cell_text(&row.cells[0]))
        .collect();
    assert_eq!(texts, ["", "text", ""]);
    // The size of the icon still follows the font of the cell.
    let Block::Paragraph(paragraph) = &table.rows[0].cells[0].content[0] else {
        panic!("a cell holds a paragraph");
    };
    assert!(paragraph.runs[0].style.font_size.is_some());
}

/// A number that shows stands at the right. An icon without it does so only
/// where the cell says so.
#[test]
fn an_icon_without_its_number_keeps_the_stated_alignment() {
    let formats: &str = r#"<xf fontId="0" applyAlignment="1"><alignment horizontal="center"/></xf><xf fontId="0" applyAlignment="1"><alignment horizontal="right"/></xf><xf fontId="0" applyAlignment="1"><alignment horizontal="centerContinuous"/></xf>"#;
    let alignments = |options: &str| -> Vec<Option<Alignment>> {
        let sheet = Sheet {
            name: "Icons",
            cells: &[("A1", "1"), ("A2:1", "2"), ("A3:2", "3"), ("A4:3", "3")],
            rules: rule(&set("3Arrows", options)),
            ..Sheet::default()
        };
        first_table(&workbook_with_styles(&[sheet], "", &styles(formats, "")))
            .rows
            .iter()
            .map(|row| match row.cells[0].content.as_slice() {
                [Block::Paragraph(paragraph)] => paragraph.style.alignment,
                _ => panic!("a cell holds a paragraph"),
            })
            .collect()
    };
    let (center, right) = (Some(Alignment::Center), Some(Alignment::Right));
    assert_eq!(alignments(""), [right, center, right, center]);
    assert_eq!(alignments(r#" showValue="0""#), [None, center, right, None]);
}

/// Beside an icon of 11pt a value starts 11pt further in. A centred one stays
/// in the middle of the cell, and moves by half of the icon where it wraps.
#[test]
fn an_icon_takes_room_from_the_value() {
    let formats: &str = r#"<xf fontId="0" applyAlignment="1"><alignment horizontal="left"/></xf><xf fontId="0" applyAlignment="1"><alignment horizontal="center"/></xf><xf fontId="0" applyAlignment="1"><alignment horizontal="center" wrapText="1"/></xf>"#;
    let left_insets = |rules: String| -> Vec<f64> {
        let sheet = Sheet {
            name: "Icons",
            cells: &[("A1", "1"), ("A2:1", "2"), ("A3:2", "3"), ("A4:3", "4")],
            rules,
            ..Sheet::default()
        };
        first_table(&workbook_with_styles(&[sheet], "", &styles(formats, "")))
            .rows
            .iter()
            .map(|row| {
                let padding: Option<Insets> = row.cells[0].padding;
                padding.map_or(XLSX_CELL_PADDING.left, |padding| padding.left)
            })
            .collect()
    };
    let with_icons: Vec<f64> = left_insets(rule(&set("4Arrows", "")));
    let expected: Vec<f64> = left_insets(String::new())
        .iter()
        .zip([11.0, 11.0, 0.0, 10.0])
        .map(|(inset, room)| inset + room)
        .collect();
    assert_eq!(with_icons, expected);
}
