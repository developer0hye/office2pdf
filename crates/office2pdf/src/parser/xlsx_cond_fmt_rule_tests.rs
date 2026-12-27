//! Which cells a conditional format paints, read from hand-written parts.
//!
//! What each test expects is what Excel for Mac 16.118 prints for the same
//! values.

use std::collections::BTreeMap;

use super::*;

/// The fills of the differential formats 0, 1 and 2.
const RED: Color = Color { r: 255, g: 0, b: 0 };
const GREEN: Color = Color { r: 0, g: 255, b: 0 };
const BLUE: Color = Color { r: 0, g: 0, b: 255 };

const DXFS: &str = r#"
    <dxf><fill><patternFill><bgColor rgb="FFFF0000"/></patternFill></fill></dxf>
    <dxf><fill><patternFill><bgColor rgb="FF00FF00"/></patternFill></fill></dxf>
    <dxf><fill><patternFill><bgColor rgb="FF0000FF"/></patternFill></fill></dxf>
    <dxf><font><b/></font></dxf>"#;

#[derive(Default)]
pub(super) struct Sheet<'a> {
    pub(super) name: &'a str,
    /// Each cell by its reference, with the number of its cell format behind a
    /// colon where it has one.
    pub(super) cells: &'a [(&'a str, &'a str)],
    /// What stands before the cells, such as `<cols>`.
    pub(super) before_cells: &'a str,
    /// What stands between the cells and the rules, such as `<mergeCells>`.
    pub(super) before_rules: &'a str,
    /// The `<conditionalFormatting>` blocks.
    pub(super) rules: String,
    /// The `<x14:conditionalFormatting>` blocks.
    pub(super) extension_rules: String,
}

/// One cell: a number, `TRUE`, an error such as `#N/A`, a text behind a `'`,
/// `=` for a formula that answers an empty text, or nothing for a cell that is
/// there but blank.
fn cell_xml(reference: &str, value: &str) -> String {
    let (reference, format) = reference.split_once(':').unwrap_or((reference, "0"));
    let (kind, content) = match value.chars().next() {
        None => return format!(r#"<c r="{reference}" s="{format}"/>"#),
        Some('\'') => ("str", format!("<v>{}</v>", &value[1..])),
        Some('=') => ("str", "<f>\"\"</f><v></v>".to_string()),
        Some('#') => ("e", format!("<v>{value}</v>")),
        Some('T') => ("b", "<v>1</v>".to_string()),
        Some(_) => ("n", format!("<v>{value}</v>")),
    };
    format!(r#"<c r="{reference}" s="{format}" t="{kind}">{content}</c>"#)
}

fn worksheet_xml(sheet: &Sheet<'_>) -> String {
    let mut rows: BTreeMap<u32, String> = BTreeMap::new();
    for (reference, value) in sheet.cells {
        let address: &str = reference.split(':').next().unwrap_or_default();
        let (_, row) = parse_cell_ref(address).expect("a cell reference");
        rows.entry(row)
            .or_default()
            .push_str(&cell_xml(reference, value));
    }
    let rows: String = rows
        .iter()
        .map(|(row, cells)| format!(r#"<row r="{row}">{cells}</row>"#))
        .collect();
    let extension: String = if sheet.extension_rules.is_empty() {
        String::new()
    } else {
        format!(
            r#"<extLst><ext uri="{{78C0D931-6437-407d-A8EE-F0AAD7539E65}}"><x14:conditionalFormattings>{}</x14:conditionalFormattings></ext></extLst>"#,
            sheet.extension_rules
        )
    };
    format!(
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main">{}<sheetData>{rows}</sheetData>{}{}{extension}</worksheet>"#,
        sheet.before_cells, sheet.before_rules, sheet.rules
    )
}

fn workbook(sheets: &[Sheet<'_>], defined_names: &str) -> Vec<u8> {
    workbook_with_styles(sheets, defined_names, &styles("", DXFS))
}

/// A stylesheet with the cell formats that follow format 0, over these fonts,
/// fills and borders: 1 is bold, a yellow fill and a medium box, and font 2 is
/// red.
pub(super) fn styles(cell_formats: &str, differential_formats: &str) -> String {
    let medium: String = ["left", "right", "top", "bottom"]
        .map(|side| format!(r#"<{side} style="medium"><color rgb="FF000000"/></{side}>"#))
        .concat();
    format!(
        r#"<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="3"><font><sz val="10"/><name val="Arial"/></font><font><b/><sz val="10"/><name val="Arial"/></font><font><sz val="10"/><color rgb="FFFF0000"/><name val="Arial"/></font></fonts><fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FFFFFF00"/></patternFill></fill></fills><borders count="2"><border><left/><right/><top/><bottom/><diagonal/></border><border>{medium}<diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>{cell_formats}</cellXfs><dxfs>{differential_formats}</dxfs></styleSheet>"#
    )
}

pub(super) fn workbook_with_styles(
    sheets: &[Sheet<'_>],
    defined_names: &str,
    styles_xml: &str,
) -> Vec<u8> {
    use std::io::Write;

    let mut zip = zip::ZipWriter::new(Cursor::new(Vec::new()));
    let mut part = |name: &str, content: String| {
        zip.start_file(name, zip::write::SimpleFileOptions::default())
            .expect("start entry");
        zip.write_all(content.as_bytes()).expect("write entry");
    };
    let numbered = |pattern: &str| -> String {
        sheets
            .iter()
            .enumerate()
            .map(|(index, sheet)| {
                pattern
                    .replace("{n}", &(index + 1).to_string())
                    .replace("{name}", sheet.name)
            })
            .collect()
    };
    part(
        "[Content_Types].xml",
        format!(
            r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>{}</Types>"#,
            numbered(
                r#"<Override PartName="/xl/worksheets/sheet{n}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>"#
            )
        ),
    );
    part(
        "_rels/.rels",
        r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>"#.to_string(),
    );
    part(
        "xl/workbook.xml",
        format!(
            r#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets>{}</sheets><definedNames>{defined_names}</definedNames></workbook>"#,
            numbered(r#"<sheet name="{name}" sheetId="{n}" r:id="rId{n}"/>"#)
        ),
    );
    part(
        "xl/_rels/workbook.xml.rels",
        format!(
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">{}<Relationship Id="rId99" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>"#,
            numbered(
                r#"<Relationship Id="rId{n}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet{n}.xml"/>"#
            )
        ),
    );
    part("xl/styles.xml", styles_xml.to_string());
    for (index, sheet) in sheets.iter().enumerate() {
        part(
            &format!("xl/worksheets/sheet{}.xml", index + 1),
            worksheet_xml(sheet),
        );
    }
    zip.finish().expect("finish zip").into_inner()
}

pub(super) fn block(sqref: &str, rules: &str) -> String {
    format!(r#"<conditionalFormatting sqref="{sqref}">{rules}</conditionalFormatting>"#)
}

/// The first sheet of a workbook, which both ways of reading it must agree on.
pub(super) fn first_table(data: &[u8]) -> Table {
    let options = ConvertOptions::default();
    let (whole, _) = XlsxParser.parse(data, &options).expect("the package opens");
    let (chunks, _) = XlsxParser
        .parse_streaming(data, &options, 1000)
        .expect("the package streams");
    let table = |document: &Document| match &document.pages[0] {
        Page::Sheet(page) => page.table.clone(),
        other => panic!("expected a sheet page, got {other:?}"),
    };
    let whole: Table = table(&whole);
    assert_eq!(
        format!("{:?}", whole.rows),
        format!("{:?}", table(&chunks[0]).rows),
        "a streamed sheet reads its rules like any other"
    );
    let (parts, _) = XlsxParser
        .parse_streaming(data, &options, 1)
        .expect("the package streams row by row");
    let painted = |rows: &[TableRow]| -> Vec<String> {
        rows.iter()
            .flat_map(|row| &row.cells)
            .map(|cell| {
                format!(
                    "{} {:?} {:?} {:?} {:?} {:?}",
                    cell_text(cell),
                    cell.background,
                    cell.data_bar,
                    cell.sparkline,
                    cell.icon_text,
                    cell.icon_shading
                )
            })
            .collect()
    };
    // The rows of the other sheets come after those of the first one.
    let rows: Vec<TableRow> = parts
        .iter()
        .flat_map(|part| table(part).rows)
        .take(whole.rows.len())
        .collect();
    assert_eq!(
        painted(&whole.rows),
        painted(&rows),
        "a rule sees the cells of all parts"
    );
    whole
}

/// The cells that carry a fill, each with its colour.
fn fills(data: &[u8]) -> Vec<(String, Color)> {
    let table: Table = first_table(data);
    let mut fills: Vec<(String, Color)> = Vec::new();
    for column in 0..table.rows[0].cells.len() {
        for (row, cells) in table.rows.iter().enumerate() {
            if let Some(color) = cells.cells[column].background {
                let letter = char::from(b'A' + column as u8);
                fills.push((format!("{letter}{}", row + 1), color));
            }
        }
    }
    fills
}

/// The cells of one sheet that `rules` fill, as one list of addresses.
fn filled_by(cells: &[(&str, &str)], rules: String) -> String {
    let data: Vec<u8> = workbook(
        &[Sheet {
            name: "Data",
            cells,
            rules,
            ..Sheet::default()
        }],
        "",
    );
    let cells: Vec<String> = fills(&data).into_iter().map(|(cell, _)| cell).collect();
    cells.join(" ")
}

/// A column with a value of every kind: a blank cell in row 4, none at all in
/// row 5, an empty text in row 6 and spaces in row 7.
const KINDS: &[(&str, &str)] = &[
    ("A1", "'apple"),
    ("A2", "0"),
    ("A3", "5"),
    ("A4", ""),
    ("A6", "="),
    ("A7", "'  "),
    ("A8", "#N/A"),
    ("A9", "TRUE"),
    ("A10", "'zebra"),
];

#[test]
fn a_rank_counts_the_numbers_of_all_ranges() {
    let cells: &[(&str, &str)] = &[
        ("A1", "10"),
        ("A2", "20"),
        ("A3", "30"),
        ("A4", "'99"),
        ("C1", "30"),
        ("C2", "40"),
        ("C3", "5"),
        ("C4", "TRUE"),
    ];
    let ranked = |attributes: &str| {
        filled_by(
            cells,
            block(
                "A1:A4 C1:C4",
                &format!(r#"<cfRule type="top10" dxfId="0" priority="1" {attributes}/>"#),
            ),
        )
    };
    // Both thirties share the second place.
    assert_eq!(ranked(r#"rank="2""#), "A3 C1 C2");
    assert_eq!(ranked(r#"rank="2" bottom="1""#), "A1 C3");
    // A third of six numbers is two; one hundredth is still one.
    assert_eq!(ranked(r#"rank="40" percent="1""#), "A3 C1 C2");
    assert_eq!(ranked(r#"rank="1" percent="1""#), "C2");
    assert_eq!(ranked(r#"rank="50""#), "A1 A2 A3 C1 C2 C3");
}

#[test]
fn an_average_rule_reads_which_side_it_asks_for() {
    // The average is 10 and the standard deviation of the five is 8.5; that
    // of a sample would be 9.5 and leave out 1 and 19.
    let cells: &[(&str, &str)] = &[
        ("A1", "0"),
        ("A2", "1"),
        ("A3", "10"),
        ("A4", "19"),
        ("A5", "20"),
        ("A6", "'text"),
        ("A7", ""),
    ];
    let averaged = |attributes: &str| {
        filled_by(
            cells,
            block(
                "A1:A7",
                &format!(r#"<cfRule type="aboveAverage" dxfId="0" priority="1" {attributes}/>"#),
            ),
        )
    };
    assert_eq!(averaged(""), "A4 A5", "the attribute is true when absent");
    assert_eq!(averaged(r#"aboveAverage="0""#), "A1 A2");
    assert_eq!(averaged(r#"equalAverage="1""#), "A3 A4 A5");
    assert_eq!(averaged(r#"stdDev="1""#), "A4 A5");
    assert_eq!(averaged(r#"stdDev="1" aboveAverage="0""#), "A1 A2");
    assert_eq!(averaged(r#"stdDev="2""#), "");
}

#[test]
fn duplicate_and_unique_values_ignore_case_and_blank_cells() {
    let cells: &[(&str, &str)] = &[
        ("A1", "'Pear"),
        ("A2", "'pear"),
        ("A3", "'plum"),
        ("A4", "2"),
        ("A5", "'2"),
        ("A6", "3"),
        ("A7", ""),
        ("A9", "#N/A"),
        ("A10", "#N/A"),
    ];
    let marked = |kind: &str| {
        filled_by(
            cells,
            block(
                "A1:A10",
                &format!(r#"<cfRule type="{kind}" dxfId="0" priority="1"/>"#),
            ),
        )
    };
    assert_eq!(marked("duplicateValues"), "A1 A2 A4 A5 A9 A10");
    assert_eq!(marked("uniqueValues"), "A3 A6");
}

#[test]
fn blank_and_error_rules_see_cells_that_are_not_there() {
    let marked = |kind: &str| {
        filled_by(
            KINDS,
            block(
                "A1:A10",
                &format!(
                    r#"<cfRule type="{kind}" dxfId="0" priority="1"><formula>1=2</formula></cfRule>"#
                ),
            ),
        )
    };
    assert_eq!(marked("containsBlanks"), "A4 A5 A6 A7");
    assert_eq!(marked("notContainsBlanks"), "A1 A2 A3 A8 A9 A10");
    assert_eq!(marked("containsErrors"), "A8");
    assert_eq!(marked("notContainsErrors"), "A1 A2 A3 A4 A5 A6 A7 A9 A10");
}

/// A `cellIs` rule compares like a formula: numbers come before texts and
/// texts before booleans, and a blank cell is 0 beside a number and empty
/// beside a text.
#[test]
fn a_comparison_orders_values_of_different_kinds() {
    let compared = |operator: &str, operands: &[&str]| {
        let formulas: String = operands
            .iter()
            .map(|operand| format!("<formula>{operand}</formula>"))
            .collect();
        filled_by(
            KINDS,
            block(
                "A1:A10",
                &format!(
                    r#"<cfRule type="cellIs" dxfId="0" priority="1" operator="{operator}">{formulas}</cfRule>"#
                ),
            ),
        )
    };
    assert_eq!(compared("lessThan", &["5"]), "A2 A4 A5");
    assert_eq!(compared("equal", &["0"]), "A2 A4 A5");
    assert_eq!(compared("greaterThan", &["5"]), "A1 A6 A7 A9 A10");
    assert_eq!(compared("equal", &["\"\""]), "A4 A5 A6");
    assert_eq!(
        compared("notEqual", &["\"APPLE\""]),
        "A2 A3 A4 A5 A6 A7 A9 A10"
    );
    assert_eq!(compared("between", &["1", "5"]), "A3");
    assert_eq!(compared("between", &["5", "1"]), "A3", "in either order");
    assert_eq!(compared("notBetween", &["0", "5"]), "A1 A6 A7 A9 A10");
    assert_eq!(compared("equal", &["$A$3"]), "A3", "another cell");
    assert_eq!(compared("greaterThan", &["A1"]), "", "the cell itself");
}

#[test]
fn an_operand_can_stand_on_another_sheet_or_behind_a_name() {
    let limits: &[(&str, &str)] = &[("B2", "20")];
    let values: &[(&str, &str)] = &[("A1", "10"), ("A2", "20"), ("A3", "30")];
    for operand in ["'Upper limits'!$B$2", "'UPPER LIMITS'!$B$2", "Limit"] {
        let rule: String = format!(
            r#"<cfRule type="cellIs" dxfId="0" priority="1" operator="greaterThan"><formula>{operand}</formula></cfRule>"#
        );
        let data: Vec<u8> = workbook(
            &[
                Sheet {
                    name: "Data",
                    cells: values,
                    rules: block("A1:A3", &rule),
                    ..Sheet::default()
                },
                Sheet {
                    name: "Upper limits",
                    cells: limits,
                    ..Sheet::default()
                },
            ],
            r#"<definedName name="Limit">'Upper limits'!$B$2</definedName>"#,
        );
        assert_eq!(fills(&data), [("A3".to_string(), RED)], "{operand}");
    }
    // A sheet that is not there answers nothing, not the cell of this one.
    let missing: &str = r#"<cfRule type="cellIs" dxfId="0" priority="1" operator="lessThan"><formula>Gone!$A$3</formula></cfRule>"#;
    assert_eq!(filled_by(values, block("A1:A3", missing)), "");
}

/// Excel paints a text rule by its formula. The formula ignores case, and
/// `notContainsText` holds for cells that carry nothing at all.
#[test]
fn a_text_rule_is_decided_by_its_formula() {
    let marked = |kind: &str, formula: &str| {
        filled_by(
            KINDS,
            block(
                "A1:A10",
                &format!(
                    r#"<cfRule type="{kind}" dxfId="0" priority="1" operator="{kind}" text="other"><formula>{formula}</formula></cfRule>"#
                ),
            ),
        )
    };
    assert_eq!(
        marked("containsText", r#"NOT(ISERROR(SEARCH("APPLE",A1)))"#),
        "A1"
    );
    assert_eq!(
        marked("notContainsText", r#"ISERROR(SEARCH("apple",A1))"#),
        "A2 A3 A4 A5 A6 A7 A8 A9 A10"
    );
    assert_eq!(marked("beginsWith", r#"LEFT(A1,LEN("AP"))="AP""#), "A1");
    assert_eq!(marked("endsWith", r#"RIGHT(A1,LEN("BRA"))="BRA""#), "A10");
}

#[test]
fn an_expression_counts_over_an_area_of_cells() {
    let cells: &[(&str, &str)] = &[
        ("A1", "'x"),
        ("A2", "'y"),
        ("A3", "'x"),
        ("B1", "1"),
        ("B2", "2"),
        ("B3", "3"),
    ];
    let marked = |formula: &str| {
        filled_by(
            cells,
            block(
                "A1:A3",
                &format!(
                    r#"<cfRule type="expression" dxfId="0" priority="1"><formula>{formula}</formula></cfRule>"#
                ),
            ),
        )
    };
    assert_eq!(marked("COUNTIF($A$1:$A$3,A1)&gt;1"), "A1 A3");
    assert_eq!(marked("B1=MAX(B:B)"), "A3");
    assert_eq!(marked("SUM(B$1:B1)&gt;=3"), "A2 A3");
}

/// The formula is written for the corner of all ranges together, here `A2`.
#[test]
fn a_formula_starts_at_the_corner_of_all_ranges() {
    let cells: &[(&str, &str)] = &[
        ("A2", "1"),
        ("A5", "0"),
        ("B4", "0"),
        ("B5", "0"),
        ("C2", "0"),
        ("C3", "1"),
    ];
    let rule: &str =
        r#"<cfRule type="expression" dxfId="0" priority="1"><formula>A2=1</formula></cfRule>"#;
    assert_eq!(filled_by(cells, block("B4:B5 C2:C3 A5", rule)), "C3");
}

/// The rule with the lower number wins, whichever block it stands in.
#[test]
fn rules_of_all_blocks_share_one_order() {
    let always = |dxf: u32, priority: u32| {
        format!(
            r#"<cfRule type="expression" dxfId="{dxf}" priority="{priority}"><formula>TRUE</formula></cfRule>"#
        )
    };
    let cells: &[(&str, &str)] = &[("A1", "1"), ("A2", "2")];
    let data = |rules: String| {
        workbook(
            &[Sheet {
                name: "Data",
                cells,
                rules,
                ..Sheet::default()
            }],
            "",
        )
    };
    let in_order: Vec<u8> = data(block("A1:A2", &always(1, 1)) + &block("A1", &always(0, 2)));
    let reversed: Vec<u8> = data(block("A1", &always(0, 2)) + &block("A1:A2", &always(1, 1)));
    for package in [in_order, reversed] {
        assert_eq!(
            fills(&package),
            [("A1".to_string(), GREEN), ("A2".to_string(), GREEN)]
        );
    }
    // A property the first rule leaves open comes from the next one.
    let table: Table = first_table(&data(block("A1:A2", &(always(3, 1) + &always(2, 2)))));
    let cell: &TableCell = &table.rows[0].cells[0];
    assert_eq!(cell.background, Some(BLUE));
    let Block::Paragraph(paragraph) = &cell.content[0] else {
        panic!("expected a paragraph");
    };
    assert_eq!(paragraph.runs[0].style.bold, Some(true));
}

/// `stopIfTrue` ends the walk for the cells the rule matches, with or without
/// a format of its own, and holds back a colour scale as well.
#[test]
fn a_rule_can_stop_all_later_ones() {
    let stop: &str = r#"<cfRule type="cellIs" priority="1" stopIfTrue="1" operator="equal"><formula>2</formula></cfRule>"#;
    let fill: &str =
        r#"<cfRule type="expression" dxfId="0" priority="2"><formula>TRUE</formula></cfRule>"#;
    let scale: &str = r#"<cfRule type="colorScale" priority="2"><colorScale><cfvo type="min"/><cfvo type="max"/><color rgb="FFFF0000"/><color rgb="FF0000FF"/></colorScale></cfRule>"#;
    let cells: &[(&str, &str)] = &[("A1", "1"), ("A2", "2"), ("A3", "3")];
    for later in [fill, scale] {
        assert_eq!(
            filled_by(cells, block("A1:A3", later) + &block("A1:A3", stop)),
            "A1 A3"
        );
    }
}

/// Excel writes a rule that refers to another sheet into the extension of the
/// worksheet, with its formula, ranges and format in elements of their own.
#[test]
fn rules_of_the_extension_take_part_like_all_others() {
    let extension: &str = r#"<x14:conditionalFormatting>
      <x14:cfRule type="cellIs" priority="1" operator="greaterThan" id="{00000000-0000-4000-8000-000000000001}">
        <xm:f>Limits!$A$1</xm:f>
        <x14:dxf><fill><patternFill><bgColor rgb="FF0000FF"/></patternFill></fill></x14:dxf>
      </x14:cfRule>
      <xm:sqref>A1:A2 A4</xm:sqref>
    </x14:conditionalFormatting>"#;
    let everywhere: &str =
        r#"<cfRule type="expression" dxfId="1" priority="2"><formula>TRUE</formula></cfRule>"#;
    let data: Vec<u8> = workbook(
        &[
            Sheet {
                name: "Data",
                cells: &[("A1", "10"), ("A2", "30"), ("A3", "30"), ("A4", "30")],
                rules: block("A1:A3", everywhere),
                extension_rules: extension.to_string(),
                ..Sheet::default()
            },
            Sheet {
                name: "Limits",
                cells: &[("A1", "20")],
                ..Sheet::default()
            },
        ],
        "",
    );
    assert_eq!(
        fills(&data),
        [
            ("A1".to_string(), GREEN),
            ("A2".to_string(), BLUE),
            ("A3".to_string(), GREEN),
            ("A4".to_string(), BLUE),
        ]
    );
}

/// A rule over whole columns prints no more of them, but fills the cells
/// without a value between those that have one.
#[test]
fn rules_fill_blank_cells_without_printing_more_of_them() {
    let rule: &str =
        r#"<cfRule type="expression" dxfId="0" priority="1"><formula>TRUE</formula></cfRule>"#;
    let data: Vec<u8> = workbook(
        &[Sheet {
            name: "Data",
            cells: &[("A1", "1"), ("B3", "2"), ("D9", "")],
            rules: block("A2:XFD1048576", rule),
            ..Sheet::default()
        }],
        "",
    );
    let table: Table = first_table(&data);
    assert_eq!((table.rows.len(), table.rows[0].cells.len()), (3, 2));
    let filled: Vec<String> = fills(&data).into_iter().map(|(cell, _)| cell).collect();
    assert_eq!(filled, ["A2", "A3", "B2", "B3"]);
}

/// The anchors of a colour scale can be formulas and its colours can come from
/// the theme or the palette.
#[test]
fn a_color_scale_reads_anchors_from_cells() {
    let scale = |thresholds: &str, colors: &str| {
        let data: Vec<u8> = workbook(
            &[Sheet {
                name: "Data",
                cells: &[
                    ("A1", "0"),
                    ("A2", "50"),
                    ("A3", "100"),
                    ("A4", "'50"),
                    ("B1", "50"),
                    ("B2", "100"),
                ],
                rules: block(
                    "A1:A4",
                    &format!(
                        r#"<cfRule type="colorScale" priority="1"><colorScale>{thresholds}{colors}</colorScale></cfRule>"#
                    ),
                ),
                ..Sheet::default()
            }],
            "",
        );
        let colors: Vec<Color> = fills(&data).into_iter().map(|(_, color)| color).collect();
        colors
    };
    let half: Color = Color::new(128, 0, 128);
    let red_to_blue: &str = r#"<color rgb="FFFF0000"/><color rgb="FF0000FF"/>"#;
    assert_eq!(
        scale(r#"<cfvo type="min"/><cfvo type="max"/>"#, red_to_blue),
        [RED, half, BLUE],
        "a text takes no colour"
    );
    assert_eq!(
        scale(
            r#"<cfvo type="num" val="$B$1"/><cfvo type="formula" val="$B$1+$B$2"/>"#,
            red_to_blue
        ),
        [RED, RED, half]
    );
    // The higher anchor counts as the last one, wherever it stands.
    assert_eq!(
        scale(
            r#"<cfvo type="num" val="100"/><cfvo type="num" val="0"/>"#,
            red_to_blue
        ),
        [RED, half, BLUE]
    );
    // Every number is at the last anchor where all anchors are the same.
    assert_eq!(
        scale(
            r#"<cfvo type="num" val="0"/><cfvo type="num" val="0"/>"#,
            red_to_blue
        ),
        [BLUE, BLUE, BLUE]
    );
    // Where the first two are, the numbers on them take the first colour.
    assert_eq!(
        scale(
            r#"<cfvo type="min"/><cfvo type="num" val="0"/><cfvo type="max"/>"#,
            r#"<color rgb="FFFF0000"/><color rgb="FF00FF00"/><color rgb="FF0000FF"/>"#
        ),
        [RED, Color::new(0, 128, 128), BLUE]
    );
    // Entry 10 of the palette is red and entry 12 blue.
    assert_eq!(
        scale(
            r#"<cfvo type="min"/><cfvo type="max"/>"#,
            r#"<color indexed="10"/><color indexed="12"/>"#
        ),
        [RED, half, BLUE]
    );
    let themed: Vec<Color> = scale(
        r#"<cfvo type="min"/><cfvo type="max"/>"#,
        r#"<color theme="0"/><color theme="4" tint="0.5"/>"#,
    );
    assert_eq!(themed.len(), 3, "theme colours resolve");
    assert_ne!(themed[0], themed[2]);
}
