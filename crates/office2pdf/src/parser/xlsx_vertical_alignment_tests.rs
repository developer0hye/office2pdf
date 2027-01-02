use super::*;
use CellVerticalAlign::{Center, Top};

// Only the first label has a style index. Both occurrences of the heading
// should be centred in the 32pt tracks (issue #3199).
const STOCK: &[u8] =
    include_bytes!("../../../../tests/fixtures/xlsx/issue-3199-default-vertical-alignment.xlsx");

fn column(doc: &Document) -> impl Iterator<Item = Option<CellVerticalAlign>> + '_ {
    get_sheet_page(doc, 0)
        .table
        .rows
        .iter()
        .map(|row| row.cells[0].vertical_align)
}

fn parse(data: &[u8]) -> Vec<Option<CellVerticalAlign>> {
    let (doc, _) = XlsxParser.parse(data, &ConvertOptions::default()).unwrap();
    column(&doc).collect()
}

fn change_styles(edit: impl Fn(&str) -> String) -> Vec<u8> {
    rewrite_zip_parts(STOCK, |name| name == "xl/styles.xml", edit)
}

#[test]
fn unindexed_cells_follow_the_first_format() {
    assert_eq!(parse(STOCK), [Some(Center); 6]);
    for (value, expected) in [("top", Some(Top)), ("bottom", None)] {
        let data = change_styles(|xml| xml.replace("center", value));
        assert_eq!(parse(&data), [expected; 6]);
    }
}

#[test]
fn default_alignment_is_read_from_the_cell_format_independently_of_normal() {
    // The cell schema defaults the missing index to zero. Calc differs
    // when the independently formatted entry disagrees with Normal (#3204).
    let data = change_styles(|xml| {
        xml.replace(
            r#"xfId="0"><alignment vertical="center""#,
            r#"xfId="0" applyAlignment="1"><alignment vertical="top""#,
        )
    });
    assert_eq!(parse(&data), [Some(Top); 6]);
}

#[test]
fn absent_fonts_do_not_discard_alignment() {
    let data = change_styles(|xml| {
        let (head, rest) = xml.split_once("<fonts").unwrap();
        let (_, tail) = rest.split_once("</fonts>").unwrap();
        format!("{head}{tail}").replace(r#" fontId="0""#, "")
    });
    assert_eq!(parse(&data), [Some(Center); 6]);
}

fn plain_then_top() -> Vec<u8> {
    change_styles(|xml| {
        xml.replace(r#"><alignment vertical="center"/></xf>"#, "/>")
            .replace(
                r#"applyFont="1"/>"#,
                r#"applyAlignment="1"><alignment vertical="top"/></xf>"#,
            )
    })
}

#[test]
fn a_plain_first_format_does_not_pick_up_a_later_alignment() {
    assert_eq!(parse(&plain_then_top()), [None; 6]);
}

#[test]
fn explicitly_selected_plain_style_can_clear_a_column_alignment() {
    let data = rewrite_zip_parts(
        &plain_then_top(),
        |name| name == "xl/worksheets/sheet1.xml",
        |xml| {
            xml.replace("<col ", r#"<col style="1" "#)
                .replace(r#"<row r="2""#, r#"<row r="2" s="0" customFormat="1""#)
        },
    );
    assert_eq!(
        parse(&data),
        [None, None, Some(Top), Some(Top), Some(Top), Some(Top)]
    );
}

#[test]
fn vertical_defaults_survive_streaming_boundaries() {
    let (chunks, _) = XlsxParser
        .parse_streaming(STOCK, &ConvertOptions::default(), 2)
        .unwrap();
    assert_eq!(chunks.len(), 3);
    let alignments: Vec<_> = chunks.iter().flat_map(column).collect();
    assert_eq!(alignments, [Some(Center); 6]);
}

fn with_band_styles(edit: impl Fn(&str) -> String) -> Vec<u8> {
    let data = change_styles(|xml| {
        xml.replace(r#"<cellXfs count="2">"#, r#"<cellXfs count="4">"#)
            .replace(
                r#"applyFont="1"/>"#,
                r#"applyAlignment="1"><alignment vertical="top"/></xf>
                   <xf xfId="0" fontId="0" applyAlignment="1"><alignment vertical="bottom"/></xf>
                   <xf xfId="0" fontId="0" applyAlignment="1"><alignment horizontal="left"/></xf>"#,
            )
    });
    rewrite_zip_parts(&data, |name| name == "xl/worksheets/sheet1.xml", edit)
}

#[test]
fn an_active_row_overrides_a_column_and_an_indexed_cell_overrides_both() {
    let data = with_band_styles(|xml| {
        xml.replace("<col ", r#"<col style="1" "#)
            .replace(r#"<row r="2""#, r#"<row r="2" s="0" customFormat="true""#)
            .replace(r#"<row r="3""#, r#"<row r="3" s="0" customFormat="0""#)
            .replace(r#"<row r="4""#, r#"<row r="4" s="0""#)
            .replace(r#"<row r="5""#, r#"<row r="5" s="2" customFormat="1""#)
            .replace(r#"<row r="6""#, r#"<row r="6" s="2" customFormat="1""#)
            .replace(r#"<c r="A6""#, r#"<c r="A6" s="0""#)
    });
    assert_eq!(
        parse(&data),
        [
            Some(Center),
            Some(Center),
            Some(Top),
            Some(Top),
            None,
            Some(Center)
        ]
    );
}

#[test]
fn horizontal_only_and_bottom_formats_stop_vertical_fallback() {
    let data = with_band_styles(|xml| {
        xml.replace(r#"<c r="A2""#, r#"<c r="A2" s="3""#)
            .replace(r#"<c r="A3""#, r#"<c r="A3" s="2""#)
            .replace(r#"<row r="4""#, r#"<row r="4" s="3" customFormat="1""#)
            .replace(r#"<row r="5""#, r#"<row r="5" s="1" customFormat="1""#)
    });
    assert_eq!(
        parse(&data),
        [Some(Center), None, None, None, Some(Top), Some(Center)]
    );
}
