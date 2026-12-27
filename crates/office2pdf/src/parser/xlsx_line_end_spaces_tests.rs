use std::io::Cursor;

use crate::ir::{Block, Page};
use crate::parser::Parser;
use crate::parser::xlsx::XlsxParser;

/// The text of the one cell of a workbook, as the parser hands it over run by run.
fn parsed_runs(setup: impl FnOnce(&mut umya_spreadsheet::Cell)) -> Vec<String> {
    let mut book = umya_spreadsheet::new_file();
    setup(book.get_sheet_mut(&0).unwrap().get_cell_mut("A1"));
    let mut cursor = Cursor::new(Vec::new());
    umya_spreadsheet::writer::xlsx::write_writer(&book, &mut cursor).unwrap();
    let (document, _) = XlsxParser
        .parse(&cursor.into_inner(), &crate::ConvertOptions::default())
        .expect("the workbook should parse");
    let Page::Sheet(sheet) = &document.pages[0] else {
        panic!("a workbook parses to a sheet page");
    };
    let Block::Paragraph(paragraph) = &sheet.table.rows[0].cells[0].content[0] else {
        panic!("the cell holds a paragraph");
    };
    paragraph.runs.iter().map(|run| run.text.clone()).collect()
}

fn align(cell: &mut umya_spreadsheet::Cell, horizontal: &str, wraps: bool) {
    use umya_spreadsheet::HorizontalAlignmentValues as Horizontal;
    let alignment = cell.get_style_mut().get_alignment_mut();
    alignment.set_horizontal(match horizontal {
        "center" => Horizontal::Center,
        "right" => Horizontal::Right,
        _ => Horizontal::Left,
    });
    alignment.set_wrap_text(wraps);
}

fn rich_text(pieces: &[(&str, bool)]) -> umya_spreadsheet::RichText {
    let mut rich = umya_spreadsheet::RichText::default();
    for (text, states_a_font) in pieces {
        let mut element = umya_spreadsheet::TextElement::default();
        element.set_text(*text);
        if *states_a_font {
            element.get_run_properties_mut().set_bold(true);
        }
        rich.add_rich_text_elements(element);
    }
    rich
}

/// Excel for Mac 16.118 prints `Total ` and `Total  ` in wrapped cells where it
/// prints `Total`, centred and right-aligned, and `Amount  ` before a line feed
/// where it prints `Amount`. In an unwrapped cell each of these spaces moves the
/// text, so there the parser has to keep them.
#[test]
fn spaces_hang_at_the_line_ends_of_a_wrapped_cell_only() {
    for horizontal in ["center", "right"] {
        for (text, wraps, expected) in [
            ("Total ", true, "Total"),
            ("Total  ", true, "Total"),
            (" Total sum ", true, " Total sum"),
            ("Amount  \nTotal \nItem", true, "Amount\nTotal\nItem"),
            ("Total ", false, "Total "),
            ("Total  ", false, "Total  "),
        ] {
            let runs: Vec<String> = parsed_runs(|cell| {
                cell.set_value(text);
                align(cell, horizontal, wraps);
            });
            assert_eq!(runs, [expected], "{text:?}, {horizontal}, wrapText {wraps}");
        }
    }
}

/// The place of left-aligned text does not depend on its width, and a cell of
/// nothing but spaces has no line that could end in them.
#[test]
fn spaces_stay_where_they_place_nothing() {
    for (text, horizontal) in [("Total ", "left"), ("  ", "right")] {
        let runs: Vec<String> = parsed_runs(|cell| {
            cell.set_value(text);
            align(cell, horizontal, true);
        });
        assert_eq!(runs, [text], "{text:?}, {horizontal}");
    }
}

/// Rich text lets the spaces hang in an unwrapped cell too, over the ends of
/// its runs, but only once a run states a font: `<r><t>It</t></r><r><t>em
/// </t></r>` prints like the plain `Item `.
#[test]
fn spaces_hang_at_the_end_of_rich_text_that_states_a_font() {
    for (pieces, expected) in [
        (vec![("To", false), ("tal ", true)], vec!["To", "tal"]),
        (vec![("Total ", true), (" ", true)], vec!["Total"]),
        (vec![("To", false), ("tal ", false)], vec!["To", "tal "]),
        (vec![("Item ", true), ("A ", false)], vec!["Item ", "A"]),
    ] {
        let runs: Vec<String> = parsed_runs(|cell| {
            cell.get_cell_value_mut().set_rich_text(rich_text(&pieces));
            align(cell, "right", false);
        });
        assert_eq!(runs, expected, "{pieces:?}");
    }
}
