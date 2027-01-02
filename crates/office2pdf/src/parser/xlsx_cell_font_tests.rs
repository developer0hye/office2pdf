use super::*;

// Only A1 specifies s="0". A4 repeats the same heading without an index.
const STOCK: &[u8] =
    include_bytes!("../../../../tests/fixtures/xlsx/issue-3196-default-cell-font.xlsx");

fn parse_stock(data: &[u8]) -> Document {
    XlsxParser
        .parse(data, &ConvertOptions::default())
        .unwrap()
        .0
}

fn styles(doc: &Document) -> impl Iterator<Item = &TextStyle> {
    get_sheet_page(doc, 0)
        .table
        .rows
        .iter()
        .map(|row| first_run_style(&row.cells[0]))
}

#[test]
fn unindexed_cells_use_the_same_font_as_explicit_zero() {
    let doc = parse_stock(STOCK);
    let first = styles(&doc).next().unwrap();
    assert_eq!(first.bold, Some(true));
    assert_eq!(styles(&doc).count(), 6);
    assert!(styles(&doc).all(|style| style == first));
}

#[test]
fn default_font_survives_streaming_chunk_boundaries() {
    let (chunks, _) = XlsxParser
        .parse_streaming(STOCK, &ConvertOptions::default(), 2)
        .unwrap();
    assert_eq!(chunks.len(), 3);
    let weights: Vec<_> = chunks.iter().flat_map(styles).map(|s| s.bold).collect();
    assert_eq!(weights, [Some(true); 6]);
}

#[test]
fn omitted_style_preserves_decorations_and_colour() {
    for (colour, expected) in [
        (r#"rgb="FF18549B""#, Color::new(24, 84, 155)),
        (r#"indexed="3""#, Color::new(0, 255, 0)),
    ] {
        let data = rewrite_first_styles_font_element(
            STOCK,
            &format!(
                r#"<font><b/><i val="true"/><strike/><u/><color {colour}/><sz val="11"/><name val="Arial"/></font>"#
            ),
        );
        let doc = parse_stock(&data);
        let style = styles(&doc).nth(3).unwrap();
        assert_eq!(style.color, Some(expected));
        assert_eq!((style.bold, style.italic), (Some(true), Some(true)));
        assert_eq!(
            (style.strikethrough, style.underline),
            (Some(true), Some(true))
        );
    }
}

#[test]
fn omitted_style_honours_disabled_font_properties() {
    let data = rewrite_first_styles_font_element(
        STOCK,
        r#"<font><b val="false"/><i val="0"/><strike val="0"/><u val="none"/><sz val="11"/><name val="Arial"/></font>"#,
    );
    let doc = parse_stock(&data);
    let style = styles(&doc).nth(3).unwrap();
    assert_eq!((style.bold, style.italic), (None, None));
    assert_eq!((style.strikethrough, style.underline), (None, None));
}

fn two_fonts(first_xf: usize) -> Vec<u8> {
    let second_xf = 1 - first_xf;
    rewrite_zip_parts(
        STOCK,
        |name| name == "xl/styles.xml",
        |xml| {
            let (before, after) = xml.split_once("<cellXfs").unwrap();
            let before = before
                .replace(r#"<fonts count="1">"#, r#"<fonts count="2">"#)
                .replace(
                    "</fonts>",
                    r#"<font><i/><sz val="12"/><name val="Liberation Serif"/></font></fonts>"#,
                );
            let after = after
                .replace(r#"fontId="0""#, &format!(r#"fontId="{second_xf}""#))
                .replacen(
                    &format!(r#"fontId="{second_xf}""#),
                    &format!(r#"fontId="{first_xf}""#),
                    1,
                );
            format!("{before}<cellXfs{after}")
        },
    )
}

#[test]
fn first_cell_format_selects_the_face_independently_of_the_grid_font() {
    let doc = parse_stock(&two_fonts(1));
    let reference = parse_stock(STOCK);
    assert_eq!(
        get_sheet_page(&doc, 0).table.column_widths,
        get_sheet_page(&reference, 0).table.column_widths
    );
    let style = styles(&doc).nth(3).unwrap();
    assert_eq!(style.font_family.as_deref(), Some("Liberation Serif"));
    assert_eq!(style.font_size, Some(12.0));
    assert_eq!((style.bold, style.italic), (None, Some(true)));
}

#[test]
fn explicit_cells_then_formatted_rows_then_columns_choose_the_font() {
    let data = rewrite_zip_parts(
        &two_fonts(0),
        |name| name == "xl/worksheets/sheet1.xml",
        |xml| {
            xml.replace("<col ", r#"<col style="1" "#)
                .replace(r#"<row r="2""#, r#"<row r="2" s="0" customFormat="1""#)
                .replace(r#"<row r="3""#, r#"<row r="3" s="0" customFormat="0""#)
                .replace(r#"<row r="4""#, r#"<row r="4" s="0""#)
                .replace(r#"<c r="A5""#, r#"<c r="A5" s="0""#)
                .replace(r#"<row r="6""#, r#"<row r="6" s="0" customFormat="true""#)
                .replace(r#"<c r="A6""#, r#"<c r="A6" s="1""#)
        },
    );
    let doc = parse_stock(&data);
    let faces: Vec<_> = styles(&doc).map(|s| (s.bold, s.italic)).collect();
    let bold = (Some(true), None);
    let italic = (None, Some(true));
    assert_eq!(faces, [bold, bold, italic, italic, bold, italic]);
}
