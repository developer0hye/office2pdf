use super::matching::SheetCells;
use super::rules::parse_sqref;
use super::*;
use crate::parser::xlsx_formula::{Area, CellSource};

#[test]
fn test_parse_sqref_single_range() {
    let ranges = parse_sqref("A1:C3");
    assert_eq!(ranges.len(), 1);
    assert_eq!(ranges[0].start_col, 1);
    assert_eq!(ranges[0].start_row, 1);
    assert_eq!(ranges[0].end_col, 3);
    assert_eq!(ranges[0].end_row, 3);
}

#[test]
fn test_parse_sqref_single_cell() {
    let ranges = parse_sqref("B5");
    assert_eq!(ranges.len(), 1);
    assert_eq!(ranges[0].start_col, 2);
    assert_eq!(ranges[0].start_row, 5);
    assert_eq!(ranges[0].end_col, 2);
    assert_eq!(ranges[0].end_row, 5);
}

#[test]
fn test_parse_sqref_multiple_ranges() {
    let ranges = parse_sqref("A1:B2 D4:E5");
    assert_eq!(ranges.len(), 2);
}

#[test]
fn test_interpolate_color_extremes() {
    let white = Color::new(255, 255, 255);
    let red = Color::new(255, 0, 0);

    let at_min = interpolate_color(white, red, 0.0);
    assert_eq!(at_min, white);

    let at_max = interpolate_color(white, red, 1.0);
    assert_eq!(at_max, red);
}

#[test]
fn test_interpolate_color_midpoint() {
    let white = Color::new(255, 255, 255);
    let red = Color::new(255, 0, 0);

    let mid = interpolate_color(white, red, 0.5);
    assert_eq!(mid.r, 255);
    assert_eq!(mid.g, 128);
    assert_eq!(mid.b, 128);
}

/// The column of a table is found by its name, without the header row and the
/// totals around its values.
#[test]
fn a_table_column_is_its_body() {
    use umya_spreadsheet::structs::{Table, TableColumn};

    let mut book = umya_spreadsheet::new_file();
    let mut body = |has_header: bool, totals: u32| {
        let sheet = book.get_sheet_mut(&0).expect("a sheet");
        sheet
            .get_cell_mut("C4")
            .set_value(if has_header { "Amount" } else { "7" });
        let mut table = Table::new("tblSales", ("B4", "C9"));
        table.add_column(TableColumn::new("Item"));
        table.add_column(TableColumn::new("Amount"));
        table.set_totals_row_count(totals);
        sheet.get_tables_mut().clear();
        sheet.add_table(table);
        let cells = SheetCells::new(&book, book.get_sheet(&0).expect("a sheet"));
        assert_eq!(cells.table_column("tblSales", "Paid"), None);
        assert_eq!(cells.table_column("tblCosts", "Amount"), None);
        cells.table_column("TBLSALES", "amount")
    };
    let rows = |start: u32, end: u32| {
        Some(Area {
            sheet: Some("Sheet1".to_string()),
            start: (3, start),
            end: (3, end),
        })
    };
    assert_eq!(body(true, 0), rows(5, 9));
    assert_eq!(body(true, 1), rows(5, 8));
    assert_eq!(body(false, 0), rows(4, 9));
}
