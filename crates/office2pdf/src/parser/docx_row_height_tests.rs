//! The heights of table rows: least and exact heights, the margins of the cells and the
//! rules between the rows (issues #3061 and #3079). The heights were measured in Word 16.118 for
//! Mac.

use super::*;
use crate::render::pdf::{PlacedTextRun, compiled_text_runs};

const W: &str = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
/// Word's margins of 5pt above and 3pt below the text of each cell.
const MARGINS: &str = r#"<w:tblCellMar><w:top w:w="100" w:type="dxa"/><w:bottom w:w="60" w:type="dxa"/></w:tblCellMar>"#;

fn rule(side: &str, kind: &str, eighths_of_a_point: u32) -> String {
    format!(
        r#"<w:{side} w:val="{kind}" w:sz="{eighths_of_a_point}" w:space="0" w:color="000000"/>"#
    )
}

/// The same rule above, between and below all rows.
fn rules(kind: &str, eighths_of_a_point: u32) -> String {
    let sides: String = ["top", "bottom", "insideH"]
        .map(|side| rule(side, kind, eighths_of_a_point))
        .concat();
    format!("<w:tblBorders>{sides}</w:tblBorders>")
}

fn height(points: u32, kind: &str) -> String {
    format!(r#"<w:trHeight w:val="{}" w:hRule="{kind}"/>"#, points * 20)
}

/// Four rows of two cells. `cell` gives the properties of the cell in a row and column.
struct Rows<'a> {
    table_properties: &'a str,
    row_properties: &'a str,
    cell: &'a dyn Fn(usize, usize) -> String,
}

/// The baselines of the text in both columns and of the paragraph below the table.
#[derive(Debug)]
struct Baselines {
    rows: Vec<f64>,
    second_column: Vec<f64>,
    below: f64,
}

impl Rows<'_> {
    fn baselines(&self) -> Baselines {
        let text = |text: &str| {
            format!(
                r#"<w:p><w:r><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="20"/></w:rPr><w:t>{text}</w:t></w:r></w:p>"#
            )
        };
        let rows: String = (0..4)
            .map(|row| {
                let cells: String = (0..2)
                    .map(|column| {
                        format!(
                            r#"<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/>{}</w:tcPr>{}</w:tc>"#,
                            (self.cell)(row, column),
                            text(&format!("r{row}c{column}"))
                        )
                    })
                    .collect();
                format!(
                    "<w:tr><w:trPr>{}</w:trPr>{cells}</w:tr>",
                    self.row_properties
                )
            })
            .collect();
        let document = format!(
            r#"<w:document xmlns:w="{W}"><w:body><w:tbl><w:tblPr><w:tblW w:w="4000" w:type="dxa"/>{}</w:tblPr><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>{rows}</w:tbl>{}<w:sectPr><w:pgSz w:w="11900" w:h="16840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr></w:body></w:document>"#,
            self.table_properties,
            text("below")
        );
        let styles = format!(r#"<w:styles xmlns:w="{W}"/>"#);
        let notes = format!(r#"<w:footnotes xmlns:w="{W}"/>"#);
        let data: Vec<u8> = build_docx_with_notes_xml(&document, &styles, &notes);
        let (document, _) = DocxParser.parse(&data, &ConvertOptions::default()).unwrap();
        let source: String = crate::render::typst_gen::generate_typst(&document)
            .unwrap()
            .source;
        let runs: Vec<PlacedTextRun> = compiled_text_runs(&source, 0).unwrap();
        let baseline_of = |text: &str| -> f64 {
            runs.iter()
                .find(|run| run.text == text)
                .unwrap_or_else(|| panic!("{text} is on the page: {runs:?}"))
                .baseline_pt
        };
        let column = |column: usize| -> Vec<f64> {
            (0..4)
                .map(|row| baseline_of(&format!("r{row}c{column}")))
                .collect()
        };
        Baselines {
            rows: column(0),
            second_column: column(1),
            below: baseline_of("below"),
        }
    }
}

fn plain_rows(table_properties: &str, row_properties: &str) -> Baselines {
    Rows {
        table_properties,
        row_properties,
        cell: &|_, _| String::new(),
    }
    .baselines()
}

#[track_caller]
fn assert_near(actual: f64, expected: f64, what: &str) {
    assert!(
        (actual - expected).abs() < 0.02,
        "{what}: {actual} instead of {expected}"
    );
}

/// The distance between two rows of one line without rules.
fn line_pt() -> f64 {
    let plain: Baselines = plain_rows("", "");
    plain.rows[1] - plain.rows[0]
}

#[test]
fn every_row_takes_the_whole_rule_above_it() {
    let line_pt: f64 = line_pt();
    let plain: Baselines = plain_rows("", "");
    for (kind, eighths, rule_pt) in [
        ("single", 4, 0.5),
        ("single", 12, 1.5),
        ("single", 24, 3.0),
        ("dashed", 12, 1.5),
        // Two lines and the gap between them.
        ("double", 4, 1.5),
        ("double", 12, 4.5),
    ] {
        let what = format!("{kind} {eighths}");
        let ruled: Baselines = plain_rows(&rules(kind, eighths), "");
        // The text of the first row stands below the rule above the table.
        assert_near(ruled.rows[0], plain.rows[0] + rule_pt, &what);
        for pair in ruled.rows.windows(2) {
            assert_near(pair[1] - pair[0], line_pt + rule_pt, &what);
        }
        assert_near(ruled.below, plain.below + 5.0 * rule_pt, &what);
    }
}

#[test]
fn a_rule_of_either_neighbor_moves_the_whole_row() {
    let plain: Baselines = plain_rows("", "");
    for (what, row, side) in [
        ("the upper side of a cell of the third row", 2, "top"),
        ("the lower side of a cell of the second row", 1, "bottom"),
    ] {
        let ruled: Baselines = Rows {
            table_properties: "",
            row_properties: "",
            cell: &|cell_row, column| {
                if (cell_row, column) == (row, 1) {
                    format!("<w:tcBorders>{}</w:tcBorders>", rule(side, "single", 24))
                } else {
                    String::new()
                }
            },
        }
        .baselines();
        for (index, moved_pt) in [0.0, 0.0, 3.0, 3.0].into_iter().enumerate() {
            assert_near(ruled.rows[index], plain.rows[index] + moved_pt, what);
        }
        assert_near(ruled.below, plain.below + 3.0, what);
    }
}

#[test]
fn the_wider_of_two_rules_on_a_boundary_counts_once() {
    let plain: Baselines = plain_rows("", "");
    let ruled: Baselines = Rows {
        table_properties: "",
        row_properties: "",
        cell: &|row, _| match row {
            1 => format!(
                "<w:tcBorders>{}</w:tcBorders>",
                rule("bottom", "single", 24)
            ),
            2 => format!("<w:tcBorders>{}</w:tcBorders>", rule("top", "single", 4)),
            _ => String::new(),
        },
    }
    .baselines();
    assert_near(ruled.rows[2], plain.rows[2] + 3.0, "3pt below, 0.5pt above");
}

#[test]
fn a_least_height_comes_on_top_of_margins_and_rule() {
    for (table_properties, extra_pt) in [
        (String::new(), 0.0),
        (rules("single", 24), 3.0),
        (MARGINS.to_string(), 8.0),
        (format!("{}{MARGINS}", rules("single", 24)), 11.0),
    ] {
        let rows: Baselines = plain_rows(&table_properties, &height(40, "atLeast"));
        for pair in rows.rows.windows(2) {
            assert_near(pair[1] - pair[0], 40.0 + extra_pt, &table_properties);
        }
    }
}

#[test]
fn an_exact_height_holds_the_rule_and_the_upper_margin() {
    for (table_properties, extra_pt) in [
        (String::new(), 0.0),
        (rules("single", 24), 0.0),
        (MARGINS.to_string(), 3.0),
        (format!("{}{MARGINS}", rules("single", 24)), 3.0),
    ] {
        let rows: Baselines = plain_rows(&table_properties, &height(40, "exact"));
        for pair in rows.rows.windows(2) {
            assert_near(pair[1] - pair[0], 40.0 + extra_pt, &table_properties);
        }
    }
    // The rule below the last row comes on top of its height.
    let plain: Baselines = plain_rows("", &height(40, "exact"));
    let ruled: Baselines = plain_rows(&rules("single", 24), &height(40, "exact"));
    assert_near(ruled.below, plain.below + 3.0, "the paragraph below");
}

#[test]
fn the_widest_margins_of_a_row_count() {
    let rows: Baselines = Rows {
        table_properties: "",
        row_properties: &height(40, "atLeast"),
        cell: &|_, column| {
            let (above, below) = if column == 0 { (100, 60) } else { (40, 180) };
            format!(
                r#"<w:tcMar><w:top w:w="{above}" w:type="dxa"/><w:bottom w:w="{below}" w:type="dxa"/></w:tcMar>"#
            )
        },
    }
    .baselines();
    // 5pt of the first cell and 9pt of the second one.
    assert_near(rows.rows[1] - rows.rows[0], 54.0, "the row");
}

#[test]
fn the_margins_of_the_table_count_only_where_a_cell_takes_them() {
    let own = |_: usize, _: usize| {
        r#"<w:tcMar><w:top w:w="40" w:type="dxa"/><w:bottom w:w="40" w:type="dxa"/></w:tcMar>"#
            .to_string()
    };
    for (row_properties, plain_pt, margins_pt) in [
        (String::new(), line_pt(), 4.0),
        (height(40, "atLeast"), 40.0, 4.0),
        (height(40, "exact"), 40.0, 2.0),
    ] {
        let rows: Baselines = Rows {
            table_properties: MARGINS,
            row_properties: &row_properties,
            cell: &own,
        }
        .baselines();
        assert_near(
            rows.rows[1] - rows.rows[0],
            plain_pt + margins_pt,
            &row_properties,
        );
    }
}

#[test]
fn a_cell_of_any_alignment_takes_the_widest_margins_of_its_row() {
    // Cell margins of 12pt above in the first column and 2pt in the second one.
    let first_text = |own_above: usize, alignment: &str| -> f64 {
        Rows {
            table_properties: "",
            row_properties: &height(40, "atLeast"),
            cell: &|_, column| {
                let (above, alignment) = match column {
                    0 => (240, ""),
                    _ => (own_above, alignment),
                };
                format!(
                    r#"<w:tcMar><w:top w:w="{above}" w:type="dxa"/><w:bottom w:w="40" w:type="dxa"/></w:tcMar>{alignment}"#
                )
            },
        }
        .baselines()
        .second_column[0]
    };
    for alignment in [
        "",
        r#"<w:vAlign w:val="center"/>"#,
        r#"<w:vAlign w:val="bottom"/>"#,
    ] {
        assert_near(
            first_text(40, alignment),
            first_text(240, alignment),
            alignment,
        );
    }
}

#[test]
fn text_is_centered_in_the_room_below_the_rule() {
    let cell = |_: usize, _: usize| r#"<w:vAlign w:val="center"/>"#.to_string();
    let first_row = |table_properties: &str, height_kind: &str| -> f64 {
        Rows {
            table_properties,
            row_properties: &height(30, height_kind),
            cell: &cell,
        }
        .baselines()
        .rows[0]
    };
    let ruled: String = rules("single", 24);
    // Under a least height the whole of it lies below the rule, an exact one holds the rule.
    for (kind, moved_pt) in [("atLeast", 3.0), ("exact", 1.5)] {
        assert_near(
            first_row(&ruled, kind),
            first_row("", kind) + moved_pt,
            kind,
        );
    }
}
