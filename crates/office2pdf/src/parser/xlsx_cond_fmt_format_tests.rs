//! What a conditional format gives the cells it matches, read from
//! hand-written parts.
//!
//! What each test expects is what Excel for Mac 16.118 prints for the same
//! formats.

use super::cond_fmt_rule_tests::{Sheet, block, first_table, styles, workbook_with_styles};
use super::*;

/// The cell formats 1 to 4: bold on yellow, red ink, a medium black box and a
/// percentage. The formats 1 and 3 test what a rule can take away.
const CELL_FORMATS: &str = r#"
    <xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1"/>
    <xf numFmtId="0" fontId="2" fillId="0" borderId="0" xfId="0" applyFont="1"/>
    <xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1"/>
    <xf numFmtId="9" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>"#;

const YELLOW: Color = Color {
    r: 255,
    g: 255,
    b: 0,
};
const RED: Color = Color { r: 255, g: 0, b: 0 };

/// The table of a sheet whose first column is formatted by one rule for each
/// of `formats`, the first with the highest priority.
fn formatted(cells: &[(&str, &str)], sqref: &str, formats: &[&str]) -> Table {
    formatted_with(cells, sqref, formats, "")
}

fn formatted_with(
    cells: &[(&str, &str)],
    sqref: &str,
    formats: &[&str],
    before_rules: &str,
) -> Table {
    let rules: String = (0..formats.len())
        .map(|index| {
            format!(
                r#"<cfRule type="expression" dxfId="{index}" priority="{}"><formula>TRUE</formula></cfRule>"#,
                index + 1
            )
        })
        .collect();
    let formats: String = formats
        .iter()
        .map(|format| format!("<dxf>{format}</dxf>"))
        .collect();
    let data: Vec<u8> = workbook_with_styles(
        &[Sheet {
            name: "Data",
            cells,
            before_rules,
            rules: block(sqref, &rules),
            ..Sheet::default()
        }],
        "",
        &styles(CELL_FORMATS, &formats),
    );
    first_table(&data)
}

fn run(cell: &TableCell) -> &Run {
    let Some(Block::Paragraph(paragraph)) = cell.content.first() else {
        panic!("expected a paragraph, got {:?}", cell.content);
    };
    &paragraph.runs[0]
}

fn texts(table: &Table) -> Vec<String> {
    table
        .rows
        .iter()
        .map(|row| cell_text(&row.cells[0]))
        .collect()
}

#[test]
fn a_rule_can_state_the_number_format() {
    let cells: &[(&str, &str)] = &[
        ("A1", "0.5"),
        ("A2:4", "0.25"),
        ("A3", "'text"),
        ("A4", "T"),
    ];
    let percent: &str = r#"<numFmt numFmtId="170" formatCode="0.0%"/>"#;
    let quoted: &str = r#"<numFmt numFmtId="171" formatCode="0.00&quot; m&quot;"/>"#;
    assert_eq!(
        texts(&formatted(cells, "A1:A4", &[percent, quoted])),
        ["50.0%", "25.0%", "text", "TRUE"]
    );
    assert_eq!(
        texts(&formatted(cells, "A1:A4", &[quoted, percent])),
        ["0.50 m", "0.25 m", "text", "TRUE"],
        "the first rule that states a format wins"
    );
    let hidden: &str = r#"<numFmt numFmtId="172" formatCode=";;;"/>"#;
    assert_eq!(texts(&formatted(cells, "A1:A2", &[hidden]))[..2], ["", ""]);
    let exponent: &str = r#"<numFmt numFmtId="173" formatCode="0.00E+00"/>"#;
    assert_eq!(
        texts(&formatted(&[("A1", "-2000")], "A1", &[exponent])),
        ["-2.00E+03"]
    );
}

/// The ink that a section of the format names wins over the font of the cell,
/// but not over that of a rule.
#[test]
fn the_section_ink_of_a_rule_stands_below_its_font() {
    let format: &str = r#"<numFmt numFmtId="170" formatCode="[Blue]0;[Red]0"/>"#;
    let black: &str = r#"<font><color rgb="FF000000"/></font>"#;
    let cells: &[(&str, &str)] = &[("A1:2", "1"), ("A2:2", "-1")];
    let colors = |formats: &[&str]| -> Vec<Option<Color>> {
        formatted(cells, "A1:A2", formats)
            .rows
            .iter()
            .map(|row| run(&row.cells[0]).style.color)
            .collect()
    };
    assert_eq!(colors(&[]), [Some(RED), Some(RED)]);
    assert_eq!(colors(&[format]), [Some(Color::new(0, 0, 255)), Some(RED)]);
    assert_eq!(colors(&[format, black]), [Some(Color::black()); 2]);
    assert_eq!(
        colors(&[r#"<font><color auto="1"/></font>"#]),
        [Some(Color::black()); 2]
    );
}

#[test]
fn a_rule_can_state_every_property_of_the_font() {
    let table: Table = formatted(
        &[("A1", "'text")],
        "A1",
        &[
            r#"<font><i/><u/><name val="Courier New"/></font>"#,
            r#"<font><i val="0"/><strike/><sz val="16"/></font>"#,
        ],
    );
    let style: &TextStyle = &run(&table.rows[0].cells[0]).style;
    assert_eq!(style.italic, Some(true));
    assert_eq!(style.underline, Some(true));
    assert_eq!(style.strikethrough, Some(true));
    assert_eq!(style.bold, None);
    assert_eq!(style.font_family.as_deref(), Some("Courier New"));
    assert_eq!(style.font_size, Some(16.0));

    let regular: Table = formatted(
        &[("A1:1", "'text")],
        "A1",
        &[r#"<font><b val="0"/><u val="none"/></font>"#],
    );
    let style: &TextStyle = &run(&regular.rows[0].cells[0]).style;
    assert_ne!(style.bold, Some(true), "the rule takes the weight away");
    assert_ne!(style.underline, Some(true));
}

/// A fill without a pattern or with an automatic colour is a statement too: it
/// takes the fill of the cell away and holds back the rules that come later.
#[test]
fn a_rule_can_take_the_fill_away() {
    let red: &str = r#"<fill><patternFill><bgColor rgb="FFFF0000"/></patternFill></fill>"#;
    let none: &str =
        r#"<fill><patternFill patternType="none"><bgColor rgb="FF00FF00"/></patternFill></fill>"#;
    let automatic: &str = r#"<fill><patternFill><bgColor auto="1"/></patternFill></fill>"#;
    let foreground: &str =
        r#"<fill><patternFill patternType="solid"><fgColor rgb="FF00FF00"/></patternFill></fill>"#;
    let fill =
        |formats: &[&str]| formatted(&[("A1:1", "1")], "A1", formats).rows[0].cells[0].background;
    assert_eq!(fill(&[]), Some(YELLOW));
    assert_eq!(fill(&[red]), Some(RED));
    assert_eq!(fill(&[none, red]), None);
    assert_eq!(fill(&[automatic, red]), None);
    // A solid fill is painted in its background colour, so this one states
    // nothing.
    assert_eq!(fill(&[foreground]), Some(YELLOW));
    assert_eq!(fill(&[foreground, red]), Some(RED));
}

/// The width and colour of each side: top, right, bottom, left.
fn sides(cell: &TableCell) -> [Option<(bool, Color)>; 4] {
    let border: CellBorder = cell.border.clone().unwrap_or_default();
    [border.top, border.right, border.bottom, border.left]
        .map(|side| side.map(|side| (side.width > 1.0, side.color)))
}

const THIN_RED: Option<(bool, Color)> = Some((false, RED));
const MEDIUM_BLACK: Option<(bool, Color)> = Some((true, Color { r: 0, g: 0, b: 0 }));

/// The line of a rule stands in place of the cell's own and of the one that
/// the neighbour has on the same edge.
#[test]
fn a_side_of_a_rule_replaces_the_line_between_two_cells() {
    let boxed: Vec<String> = ["A", "B", "C"]
        .iter()
        .flat_map(|column| (1..=3).map(move |row| format!("{column}{row}:3")))
        .collect();
    let cells: Vec<(&str, &str)> = boxed.iter().map(|cell| (cell.as_str(), "1")).collect();
    let thin: &str = r#"<border><left style="thin"><color rgb="FFFF0000"/></left><right style="thin"><color rgb="FFFF0000"/></right><top style="thin"><color rgb="FFFF0000"/></top><bottom/></border>"#;
    let table: Table = formatted(&cells, "B2", &[thin]);
    let at = |column: usize, row: usize| sides(&table.rows[row - 1].cells[column - 1]);
    assert_eq!(at(2, 2), [THIN_RED, THIN_RED, None, THIN_RED]);
    let plain = [MEDIUM_BLACK; 4];
    assert_eq!(at(1, 1), plain);
    assert_eq!(at(2, 1), [plain[0], plain[1], None, plain[3]], "above");
    assert_eq!(at(3, 2), [plain[0], plain[1], plain[2], None], "right");
    assert_eq!(at(2, 3), [None, plain[1], plain[2], plain[3]], "below");
    assert_eq!(at(1, 2), [plain[0], None, plain[2], plain[3]], "left");
}

/// A rule over a merged range draws a box around all of it.
#[test]
fn a_rule_frames_a_merged_range() {
    let side = |name: &str| format!(r#"<{name} style="thin"><color rgb="FFFF0000"/></{name}>"#);
    let all: String = ["left", "right", "top", "bottom"].map(side).concat();
    let table: Table = formatted_with(
        &[("A1", "'merged"), ("B2", ""), ("C3", "1")],
        "A1:B2",
        &[&format!("<border>{all}</border>")],
        r#"<mergeCells count="1"><mergeCell ref="A1:B2"/></mergeCells>"#,
    );
    assert_eq!(sides(&table.rows[0].cells[0]), [THIN_RED; 4]);
}
