//! The line on every edge of nine tables, read from an export of PowerPoint for Mac 16.118
//! (issue #2974), and the fills and text of their style regions.

use super::*;

const FIXTURE: &[u8] =
    include_bytes!("../../../../tests/fixtures/pptx/issue-2974-table-lines.pptx");

/// The edges of each table from top to bottom: the horizontal ones above a row, the
/// vertical ones of the row, and so on. Each is a colour and a width in points.
const LINES: [[&str; 9]; 9] = [
    // No style.
    [
        "k1 k1 k1",
        "k1 k1 k1 k1",
        "k1 k1 k1",
        "k1 k1 k1 k1",
        "k1 k1 k1",
        "k1 k1 k1 k1",
        "k1 k1 k1",
        "k1 k1 k1 k1",
        "k1 k1 k1",
    ],
    // "No Style, Table Grid", not defined in the file.
    [
        "t1 t1 t1",
        "t1 t1 t1 t1",
        "t1 t1 t1",
        "t1 t1 t1 t1",
        "t1 t1 t1",
        "t1 t1 t1 t1",
        "t1 t1 t1",
        "t1 t1 t1 t1",
        "t1 t1 t1",
    ],
    // "Medium Style 2 - Accent 1", not defined in the file.
    [
        "w1 w1 w1",
        "w1 w1 w1 w1",
        "w3 w3 w3",
        "w1 w1 w1 w1",
        "w1 w1 w1",
        "w1 w1 w1 w1",
        "w1 w1 w1",
        "w1 w1 w1 w1",
        "w1 w1 w1",
    ],
    // Lines of a header row, a first column and two row bands.
    [
        "a1 a1 a1",
        "a1 b3 a1 a1",
        "r3 r3 r3",
        "a1 b3 a1 a1",
        "o2 o2 o2",
        "a1 b3 a1 a1",
        "p2 p2 p2",
        "a1 b3 a1 a1",
        "b2 b2 b2",
    ],
    // A band that erases lines, a header row with an outline and inner lines.
    [
        "o2 o2 o2",
        "r2 b2 b2 g2",
        "p2 p2 p2",
        "a1 a1 a1 a1",
        ". . .",
        "a1 a1 a1 a1",
        ". . .",
        "a1 a1 a1 a1",
        ". . .",
    ],
    // A style that states no line.
    [
        "k1 k1 k1",
        "k1 k1 k1 k1",
        "k1 k1 k1",
        "k1 k1 k1 k1",
        "k1 k1 k1",
        "k1 k1 k1 k1",
        "k1 k1 k1",
        "k1 k1 k1 k1",
        "k1 k1 k1",
    ],
    // Lines that cells state, on one side of an edge or the other.
    [
        "k1 k1 k1",
        "k1 r3 k1 k1",
        "k1 k1 k1",
        "k1 k1 k1 k1",
        "r3 k1 k1",
        "k1 k1 k1 k1",
        "k1 k1 .",
        ". . k1 k1",
        "k1 k1 k1",
    ],
    // A merged title over cells that state their upper lines.
    [
        "r3 r3 r3",
        "k1 . . k1",
        "r3 g2 g2",
        "k1 k1 k1 k1",
        "k1 k1 k1",
        "k1 k1 k1 k1",
        "k1 k1 k1",
        "k1 k1 k1 k1",
        "k1 k1 k1",
    ],
    // A merged block, with the style that has no lines.
    [
        ". . .",
        ". . . .",
        ". g2 .",
        ". g2 . r3",
        ". . .",
        ". . . r3",
        ". r3 g2",
        ". . . .",
        ". . .",
    ],
];

fn table_element(element: &FixedElement) -> &Table {
    match &element.kind {
        FixedElementKind::Table(table) => table,
        other => panic!("expected a table, got {other:?}"),
    }
}

fn tables() -> Vec<Table> {
    let (document, _) = PptxParser
        .parse(FIXTURE, &ConvertOptions::default())
        .unwrap();
    first_fixed_page(&document)
        .elements
        .iter()
        .map(|element| table_element(element).clone())
        .collect()
}

fn code(line: &Option<BorderSide>) -> Option<String> {
    let line = line.as_ref()?;
    let color: &str = match (line.color.r, line.color.g, line.color.b) {
        (0, 0, 0) => "k",
        (0x70, 0x30, 0xA0) => "t",
        (0x99, 0x99, 0x99) => "a",
        (0xFF, 0, 0) => "r",
        (0, 0xAA, 0) => "g",
        (0, 0, 0xFF) => "b",
        (0xFF, 0x99, 0) => "o",
        (0x80, 0, 0x80) => "p",
        (0xFF, 0xFF, 0xFF) => "w",
        other => panic!("unexpected colour {other:?}"),
    };
    Some(format!("{color}{}", line.width))
}

/// The lines that the cells draw, each on all the unit edges along its cell.
fn drawn_lines(table: &Table) -> Vec<String> {
    let columns: usize = table.column_widths.len();
    let mut horizontal: Vec<Vec<Option<String>>> = vec![vec![None; columns]; table.rows.len() + 1];
    let mut vertical: Vec<Vec<Option<String>>> = vec![vec![None; columns + 1]; table.rows.len()];
    for (r, row) in table.rows.iter().enumerate() {
        for (c, cell) in row.cells.iter().enumerate() {
            let Some(border) = &cell.border else {
                continue;
            };
            let (last_row, last_column) = (r + cell.row_span as usize, c + cell.col_span as usize);
            for (edge, line) in [(r, &border.top), (last_row, &border.bottom)] {
                if let Some(line) = code(line) {
                    horizontal[edge][c..last_column].fill(Some(line));
                }
            }
            for (edge, line) in [(c, &border.left), (last_column, &border.right)] {
                if let Some(line) = code(line) {
                    for places in &mut vertical[r..last_row] {
                        places[edge] = Some(line.clone());
                    }
                }
            }
        }
    }
    let text = |edges: &[Option<String>]| {
        edges
            .iter()
            .map(|line| line.as_deref().unwrap_or("."))
            .collect::<Vec<_>>()
            .join(" ")
    };
    let mut lines: Vec<String> = Vec::new();
    for (row, edges) in horizontal.iter().enumerate() {
        lines.push(text(edges));
        lines.extend(vertical.get(row).map(|edges| text(edges)));
    }
    lines
}

#[test]
fn every_edge_has_the_line_that_powerpoint_draws() {
    let tables = tables();
    assert_eq!(tables.len(), LINES.len());
    for (index, (table, expected)) in tables.iter().zip(LINES).enumerate() {
        assert_eq!(drawn_lines(table), expected, "table {}", index + 1);
    }
}

/// Each property comes from the last region to paint that states it. From the last to the
/// first: header row, first column, column band, row band, whole table.
#[test]
fn fills_and_text_come_from_the_last_region_that_states_them() {
    let table = &tables()[5];
    let fill = |row: usize, column: usize| table.rows[row].cells[column].background.unwrap();
    let (header, plain) = (Color::new(0xCC, 0x99, 0x66), Color::new(0xEE, 0xEE, 0xEE));
    let (row_band, column_band) = (Color::new(0xFF, 0xFF, 0x99), Color::new(0x99, 0xFF, 0x99));
    let expected = [
        [header, header, header],
        [row_band, column_band, row_band],
        [plain, column_band, plain],
        [row_band, column_band, row_band],
    ];
    for (row, expected) in expected.iter().enumerate() {
        for (column, expected) in expected.iter().enumerate() {
            assert_eq!(fill(row, column), *expected, "row {row}, column {column}");
        }
    }

    let style = |table: &Table, row: usize, column: usize| -> TextStyle {
        match &table.rows[row].cells[column].content[0] {
            Block::Paragraph(paragraph) => paragraph.runs[0].style.clone(),
            other => panic!("unexpected {other:?}"),
        }
    };
    let corner = style(table, 0, 0);
    assert_eq!(corner.bold, Some(true));
    assert_eq!(corner.color, Some(Color::new(0, 0, 0xFF)));
    let header = style(table, 0, 1);
    assert_eq!(header.bold, None);
    assert_eq!(header.color, Some(Color::new(0x33, 0x33, 0x33)));

    // Text for which nothing states a colour takes that of the theme.
    let theme_text = Color::new(0x70, 0x30, 0xA0);
    for index in [0, 1, 3, 8] {
        assert_eq!(style(&tables()[index], 1, 1).color, Some(theme_text));
    }
}
