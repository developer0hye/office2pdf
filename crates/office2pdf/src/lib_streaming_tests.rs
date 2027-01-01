use std::io::Cursor;

use super::*;

fn build_xlsx_with_rows(num_rows: u32, num_cols: u32) -> Vec<u8> {
    let mut book = umya_spreadsheet::new_file();
    let sheet = book.get_sheet_mut(&0).unwrap();
    sheet.set_name("Data");
    for row in 1..=num_rows {
        for col in 1..=num_cols {
            sheet
                .get_cell_mut((col, row))
                .set_value(format!("R{row}C{col}"));
        }
    }
    let mut cursor = Cursor::new(Vec::new());
    umya_spreadsheet::writer::xlsx::write_writer(&book, &mut cursor).unwrap();
    cursor.into_inner()
}

#[test]
fn test_streaming_xlsx_produces_valid_pdf() {
    let data = build_xlsx_with_rows(50, 3);
    let options = config::ConvertOptions {
        streaming: true,
        streaming_chunk_size: Some(20),
        ..Default::default()
    };
    let result = convert_bytes(&data, config::Format::Xlsx, &options).unwrap();
    assert!(
        result.pdf.starts_with(b"%PDF"),
        "output should be valid PDF"
    );
    assert!(result.pdf.len() > 100, "PDF should have content");
}

#[test]
fn test_streaming_xlsx_same_data_as_normal() {
    let data = build_xlsx_with_rows(10, 2);

    let normal_opts = config::ConvertOptions::default();
    let normal_result = convert_bytes(&data, config::Format::Xlsx, &normal_opts).unwrap();

    let streaming_opts = config::ConvertOptions {
        streaming: true,
        streaming_chunk_size: Some(5),
        ..Default::default()
    };
    let streaming_result = convert_bytes(&data, config::Format::Xlsx, &streaming_opts).unwrap();

    let normal_pages = normal_result
        .metrics
        .as_ref()
        .expect("batch metrics")
        .page_count;
    let streaming_pages = streaming_result
        .metrics
        .as_ref()
        .expect("streaming metrics")
        .page_count;

    assert_eq!(
        streaming_pages, normal_pages,
        "streaming chunk boundaries must not add PDF pages"
    );
    assert_eq!(
        pdf_extract::extract_text_from_mem(&streaming_result.pdf).unwrap(),
        pdf_extract::extract_text_from_mem(&normal_result.pdf).unwrap(),
        "streaming chunks must neither omit nor duplicate worksheet text"
    );
}

#[test]
fn test_streaming_xlsx_page_count_is_independent_of_chunk_size() {
    let data = build_xlsx_with_rows(50, 2);
    let batch_result = convert_bytes(
        &data,
        config::Format::Xlsx,
        &config::ConvertOptions::default(),
    )
    .unwrap();
    let batch_pages = batch_result
        .metrics
        .as_ref()
        .expect("batch metrics")
        .page_count;
    let batch_text = pdf_extract::extract_text_from_mem(&batch_result.pdf).unwrap();

    for chunk_size in [5, 20, 37, 50] {
        let options = config::ConvertOptions {
            streaming: true,
            streaming_chunk_size: Some(chunk_size),
            ..Default::default()
        };
        let streaming_result = convert_bytes(&data, config::Format::Xlsx, &options).unwrap();
        let streaming_pages = streaming_result
            .metrics
            .as_ref()
            .expect("streaming metrics")
            .page_count;

        assert_eq!(
            streaming_pages, batch_pages,
            "chunk size {chunk_size} changed PDF pagination"
        );
        assert_eq!(
            pdf_extract::extract_text_from_mem(&streaming_result.pdf).unwrap(),
            batch_text,
            "chunk size {chunk_size} changed worksheet text"
        );
    }
}

#[test]
fn test_streaming_large_xlsx_completes() {
    let data = build_xlsx_with_rows(10_000, 3);
    let options = config::ConvertOptions {
        streaming: true,
        streaming_chunk_size: Some(1000),
        ..Default::default()
    };
    let result = convert_bytes(&data, config::Format::Xlsx, &options).unwrap();
    assert!(
        result.pdf.starts_with(b"%PDF"),
        "output should be valid PDF"
    );
    assert!(result.metrics.is_some(), "streaming should produce metrics");
}

#[test]
fn test_streaming_non_xlsx_falls_through() {
    let docx = {
        let doc = docx_rs::Docx::new().add_paragraph(
            docx_rs::Paragraph::new().add_run(docx_rs::Run::new().add_text("Hello streaming")),
        );
        let mut cursor = Cursor::new(Vec::new());
        doc.build().pack(&mut cursor).unwrap();
        cursor.into_inner()
    };
    let options = config::ConvertOptions {
        streaming: true,
        ..Default::default()
    };
    let result = convert_bytes(&docx, config::Format::Docx, &options).unwrap();
    assert!(result.pdf.starts_with(b"%PDF"));
}

#[test]
fn test_streaming_chunk_size_default() {
    let data = build_xlsx_with_rows(20, 1);
    let options = config::ConvertOptions {
        streaming: true,
        streaming_chunk_size: None,
        ..Default::default()
    };
    let result = convert_bytes(&data, config::Format::Xlsx, &options).unwrap();
    assert!(result.pdf.starts_with(b"%PDF"));
}

#[test]
fn test_streaming_memory_bounded() {
    let data = build_xlsx_with_rows(5_000, 5);
    let options = config::ConvertOptions {
        streaming: true,
        streaming_chunk_size: Some(500),
        ..Default::default()
    };
    let result = convert_bytes(&data, config::Format::Xlsx, &options).unwrap();
    assert!(result.pdf.starts_with(b"%PDF"));
    assert!(
        result.pdf.len() > 1000,
        "PDF should have substantial content"
    );
}

/// `A1` and `AZ1` hold text: six page-columns, four of them blank.
fn build_far_cell_xlsx() -> Vec<u8> {
    let mut book = umya_spreadsheet::new_file();
    let sheet = book.get_sheet_mut(&0).unwrap();
    sheet.get_cell_mut("A1").set_value("Left");
    sheet.get_cell_mut("AZ1").set_value("Far");
    let mut cursor = Cursor::new(Vec::new());
    umya_spreadsheet::writer::xlsx::write_writer(&book, &mut cursor).unwrap();
    cursor.into_inner()
}

fn page_count(data: &[u8], options: &config::ConvertOptions) -> u32 {
    convert_bytes(data, config::Format::Xlsx, options)
        .unwrap()
        .metrics
        .expect("metrics")
        .page_count
}

/// Streaming compiles each page-column on its own; a chunk of nothing but
/// blank pages is left out like any blank page (issue #2524).
#[test]
fn test_streaming_skips_empty_pages_like_batch() {
    let data = build_far_cell_xlsx();
    let batch = config::ConvertOptions {
        skip_empty_pages: true,
        ..Default::default()
    };
    let streaming = config::ConvertOptions {
        streaming: true,
        ..batch.clone()
    };
    assert_eq!(page_count(&data, &batch), 2);
    assert_eq!(page_count(&data, &streaming), 2);
    let unskipped = config::ConvertOptions {
        streaming: true,
        ..Default::default()
    };
    assert!(page_count(&data, &unskipped) > 2);
}

/// A sheet with nothing printed still converts to one page when streaming.
#[test]
fn test_streaming_keeps_one_page_when_every_page_is_blank() {
    let mut book = umya_spreadsheet::new_file();
    let sheet = book.get_sheet_mut(&0).unwrap();
    sheet.get_style_mut("A1").get_font_mut().set_bold(true);
    sheet.get_cell_mut("AZ1").set_value(" ");
    let mut cursor = Cursor::new(Vec::new());
    umya_spreadsheet::writer::xlsx::write_writer(&book, &mut cursor).unwrap();
    let options = config::ConvertOptions {
        streaming: true,
        skip_empty_pages: true,
        ..Default::default()
    };
    let result = convert_bytes(&cursor.into_inner(), config::Format::Xlsx, &options).unwrap();
    assert!(result.pdf.starts_with(b"%PDF"));
    assert_eq!(result.metrics.expect("metrics").page_count, 1);
}

/// One sheet of a workbook built by [`build_workbook`].
#[derive(Clone, Copy, Default)]
struct TestSheet {
    name: &'static str,
    hidden: bool,
    row_breaks: &'static [u32],
    /// Rows of three cells each; an A4 page holds about fifty.
    rows: u32,
    /// Whether `AZ1` holds text, which puts blank pages between it and `A1`.
    has_far_cell: bool,
    header: &'static str,
    footer: &'static str,
}

fn build_workbook(sheets: &[TestSheet]) -> Vec<u8> {
    let mut book = umya_spreadsheet::new_file_empty_worksheet();
    for test_sheet in sheets {
        let sheet = book.new_sheet(test_sheet.name).unwrap();
        if test_sheet.hidden {
            sheet.set_state(umya_spreadsheet::SheetStateValues::Hidden);
        }
        for &row in test_sheet.row_breaks {
            let mut brk = umya_spreadsheet::Break::default();
            brk.set_id(row);
            brk.set_manual_page_break(true);
            sheet.get_row_breaks_mut().add_break_list(brk);
        }
        for row in 1..=test_sheet.rows {
            for col in 1..=3 {
                sheet
                    .get_cell_mut((col, row))
                    .set_value(format!("{}{row}-{col}", test_sheet.name));
            }
        }
        if test_sheet.has_far_cell {
            sheet.get_cell_mut("AZ1").set_value("Far");
        }
        let header_footer = sheet.get_header_footer_mut();
        header_footer
            .get_odd_header_mut()
            .set_value(test_sheet.header);
        header_footer
            .get_odd_footer_mut()
            .set_value(test_sheet.footer);
    }
    let mut cursor = Cursor::new(Vec::new());
    umya_spreadsheet::writer::xlsx::write_writer(&book, &mut cursor).unwrap();
    cursor.into_inner()
}

/// The text of each page without its white space, which the extraction of a
/// PDF guesses from the positions of the glyphs.
fn page_texts(pdf: &[u8]) -> Vec<String> {
    pdf_extract::extract_text_from_mem_by_pages(pdf)
        .unwrap()
        .iter()
        .map(|page| page.split_whitespace().collect())
        .collect()
}

/// The page texts of `data` under `options`, which must be the same for every
/// chunk size as without streaming.
fn page_texts_streamed_like_batch(data: &[u8], options: &config::ConvertOptions) -> Vec<String> {
    let batch = convert_bytes(data, config::Format::Xlsx, options).unwrap();
    let batch_texts: Vec<String> = page_texts(&batch.pdf);
    for chunk_size in [Some(20), Some(70), None] {
        let streaming = config::ConvertOptions {
            streaming: true,
            streaming_chunk_size: chunk_size,
            ..options.clone()
        };
        let streamed = convert_bytes(data, config::Format::Xlsx, &streaming).unwrap();
        assert_eq!(
            page_texts(&streamed.pdf),
            batch_texts,
            "chunk size {chunk_size:?}"
        );
    }
    batch_texts
}

/// Add page setup attributes the workbook writer does not expose.
fn with_page_setups(data: &[u8], attributes: &[&str]) -> Vec<u8> {
    let mut archive = parser::open_zip(data).unwrap();
    let mut parts = std::collections::HashMap::new();
    for (index, attributes) in attributes.iter().enumerate() {
        if attributes.is_empty() {
            continue;
        }
        let path = format!("xl/worksheets/sheet{}.xml", index + 1);
        let mut xml = parser::xlsx::cond_fmt_raw::read_zip_text(&mut archive, &path).unwrap();
        assert!(!xml.contains("<pageSetup"));
        let position = xml
            .find("<headerFooter")
            .or_else(|| xml.find("</worksheet>"))
            .unwrap();
        xml.insert_str(position, &format!("<pageSetup {attributes}/>"));
        parts.insert(path, xml.into_bytes());
    }
    parser::replace_zip_parts(&mut archive, &parts).unwrap()
}

#[test]
fn first_page_number_changes_the_label_but_keeps_the_total() {
    let data = include_bytes!("../../../tests/fixtures/xlsx/issue-2993-first-page-number.xlsx");
    let texts = page_texts_streamed_like_batch(data, &ConvertOptions::default());
    assert_eq!(texts.len(), 2);
    assert!(texts[0].contains("Page10of2"), "{}", texts[0]);
    assert!(texts[1].contains("Page11of2"), "{}", texts[1]);
}

/// Excel for Mac printed the two three-page sheets of #2993 as 10 through
/// 15 of 6, including the sheet whose own start was 50.
#[test]
fn first_page_number_follows_the_first_printed_sheet_across_chunks() {
    let workbook = build_workbook(&[
        TestSheet {
            name: "Private",
            rows: 1,
            hidden: true,
            ..Default::default()
        },
        TestSheet {
            name: "Unused",
            ..Default::default()
        },
        TestSheet {
            name: "East",
            rows: 72,
            row_breaks: &[24, 48],
            footer: "&RPage [&P] of [&N]",
            ..Default::default()
        },
        TestSheet {
            name: "West",
            rows: 72,
            row_breaks: &[24, 48],
            header: "&LPage [&P] of [&N]",
            ..Default::default()
        },
    ]);
    let data = with_page_setups(
        &workbook,
        &[
            r#"firstPageNumber="30" useFirstPageNumber="1""#,
            r#"firstPageNumber="40" useFirstPageNumber="1""#,
            r#"firstPageNumber="10" useFirstPageNumber="1""#,
            r#"firstPageNumber="50" useFirstPageNumber="true""#,
        ],
    );
    for (sheet_names, first, total) in [(None, 10, 6), (Some(vec!["West".to_owned()]), 50, 3)] {
        let options = ConvertOptions {
            sheet_names,
            ..Default::default()
        };
        let texts = page_texts_streamed_like_batch(&data, &options);
        assert_eq!(texts.len(), total);
        for (index, text) in texts.iter().enumerate() {
            assert!(
                text.contains(&format!("Page[{}]of[{total}]", first + index)),
                "{text}"
            );
        }
    }
}

#[test]
fn first_page_number_comes_from_the_cover_even_without_a_field() {
    let workbook = build_workbook(&[
        TestSheet {
            name: "Cover",
            rows: 1,
            ..Default::default()
        },
        TestSheet {
            name: "Data",
            rows: 1,
            footer: "&CPage [&P] of [&N]",
            ..Default::default()
        },
    ]);
    for (cover, expected) in [
        (r#"firstPageNumber="26" useFirstPageNumber="true""#, 27),
        (r#"firstPageNumber="26" useFirstPageNumber="0""#, 2),
        (r#"firstPageNumber="26""#, 2),
        (r#"useFirstPageNumber="1""#, 2),
        ("", 2),
    ] {
        let data = with_page_setups(
            &workbook,
            &[cover, r#"firstPageNumber="50" useFirstPageNumber="1""#],
        );
        let texts = page_texts_streamed_like_batch(&data, &ConvertOptions::default());
        assert_eq!(texts.len(), 2);
        assert!(
            texts[1].contains(&format!("Page[{expected}]of[2]")),
            "{cover}: {}",
            texts[1]
        );
    }
}

#[test]
fn first_page_number_can_cross_zero_in_excel_signed_range() {
    let data = with_page_setups(
        &build_workbook(&[TestSheet {
            name: "Chapters",
            rows: 72,
            row_breaks: &[24, 48],
            header: "&CPage [&P] of [&N]",
            ..Default::default()
        }]),
        &[r#"firstPageNumber="4294967295" useFirstPageNumber="1""#],
    );
    let texts = page_texts_streamed_like_batch(&data, &ConvertOptions::default());
    assert_eq!(texts.len(), 3);
    for (text, number) in texts.iter().zip([-1, 0, 1]) {
        assert!(text.contains(&format!("Page[{number}]of[3]")), "{text}");
    }
}

/// A chunk is laid out alone, so its own page counter restarts at one and ends
/// with the chunk (issue #2841).
#[test]
fn test_streaming_numbers_the_pages_of_the_whole_workbook() {
    let data = build_workbook(&[
        TestSheet {
            name: "Both",
            rows: 130,
            footer: "&RPage [&P] of [&N]",
            ..Default::default()
        },
        TestSheet {
            name: "Number",
            rows: 130,
            header: "&CNumber [&P]",
            ..Default::default()
        },
        TestSheet {
            name: "Neither",
            rows: 60,
            header: "&CNeither",
            ..Default::default()
        },
        TestSheet {
            name: "Total",
            rows: 60,
            header: "&LTotal [&N]",
            footer: "&LFirst line\n[&P/&N]&R&8Last [&\"-,Bold\"&P]",
            ..Default::default()
        },
    ]);
    let texts = page_texts_streamed_like_batch(&data, &config::ConvertOptions::default());

    let total: usize = texts.len();
    let pages_of = |name: &str| -> Vec<(usize, &String)> {
        let cell: String = format!("{name}1-1");
        let first: usize = texts.iter().position(|text| text.contains(&cell)).unwrap();
        texts
            .iter()
            .enumerate()
            .skip(first)
            .take_while(|(_, text)| text.contains(name))
            .map(|(index, text)| (index + 1, text))
            .collect()
    };
    let both = pages_of("Both");
    assert!(both.len() >= 3, "the sheet takes several chunks of 20 rows");
    for (number, text) in both {
        assert!(
            text.contains(&format!("Page[{number}]of[{total}]")),
            "{text}"
        );
    }
    let numbered = pages_of("Number");
    assert!(numbered.len() >= 3);
    for (number, text) in numbered {
        assert!(text.contains(&format!("Number[{number}]")), "{text}");
    }
    let totals = pages_of("Total");
    assert!(totals.len() >= 2);
    for (number, text) in totals {
        assert!(text.contains(&format!("Total[{total}]")), "{text}");
        assert!(text.contains(&format!("[{number}/{total}]")), "{text}");
        assert!(text.contains(&format!("Last[{number}]")), "{text}");
    }
}

/// The pages that `skip_empty_pages` leaves out keep their numbers, also where
/// a whole chunk of them goes.
#[test]
fn test_streaming_page_numbers_count_the_skipped_blank_pages() {
    let data = build_workbook(&[
        TestSheet {
            name: "Wide",
            rows: 1,
            has_far_cell: true,
            footer: "&CPage [&P] of [&N]",
            ..Default::default()
        },
        TestSheet {
            name: "Next",
            rows: 1,
            footer: "&CPage [&P] of [&N]",
            ..Default::default()
        },
    ]);
    let laid_out: usize =
        page_texts_streamed_like_batch(&data, &config::ConvertOptions::default()).len();
    assert!(laid_out > 3, "blank pages stand between A1 and AZ1");

    let skipping = config::ConvertOptions {
        skip_empty_pages: true,
        ..Default::default()
    };
    let texts = page_texts_streamed_like_batch(&data, &skipping);
    assert_eq!(texts.len(), 3);
    for (text, number) in texts.iter().zip([1, laid_out - 1, laid_out]) {
        assert!(
            text.contains(&format!("Page[{number}]of[{laid_out}]")),
            "{text}"
        );
    }
}

/// The total is that of the sheets that print.
#[test]
fn test_streaming_page_numbers_follow_the_sheet_filter() {
    let sheet = |name: &'static str, rows: u32| TestSheet {
        name,
        rows,
        footer: "&CPage [&P] of [&N]",
        ..Default::default()
    };
    let data = build_workbook(&[sheet("One", 60), sheet("Two", 130), sheet("Three", 60)]);
    let options = config::ConvertOptions {
        sheet_names: Some(vec!["Two".to_string(), "Three".to_string()]),
        ..Default::default()
    };
    let texts = page_texts_streamed_like_batch(&data, &options);
    let total: usize = texts.len();
    assert!(
        texts[0].contains(&format!("Page[1]of[{total}]")),
        "{}",
        texts[0]
    );
    assert!(
        texts[total - 1].contains(&format!("Page[{total}]of[{total}]")),
        "{}",
        texts[total - 1]
    );
    assert!(texts[total - 1].contains("Three60-1"));
}

/// The layouts that Typst caches to count the pages of a chunk serve its PDF
/// too, as long as the markup is the same. Without that, a chunk of a sheet with
/// page numbers is laid out and kept in memory twice.
#[test]
fn test_streaming_chunk_markup_does_not_hold_its_page_numbers() {
    use crate::parser::Parser;
    use crate::render::typst_gen::{OutputPart, generate_typst_for_output_part};

    let data = build_workbook(&[TestSheet {
        name: "Chunk",
        rows: 3,
        header: "&LNumber &P",
        footer: "&CPage [&P] of [&N]",
        ..Default::default()
    }]);
    let options = config::ConvertOptions::default();
    let (document, _) = parser::xlsx::XlsxParser.parse(&data, &options).unwrap();
    let markup_of = |part: OutputPart| {
        generate_typst_for_output_part(&document, &options, None, Some(part))
            .unwrap()
            .source
    };
    assert_eq!(
        markup_of(OutputPart::default()),
        markup_of(OutputPart {
            pages_before: 4,
            page_total: 9,
        })
    );
}

/// The entry point the command line uses, on a workbook that Excel prints on two
/// pages.
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn test_streaming_a_file_numbers_its_pages() {
    let path = std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("../../tests/fixtures/xlsx/issue-2841-streamed-page-numbers.xlsx");
    let options = config::ConvertOptions {
        streaming: true,
        streaming_chunk_size: Some(20),
        ..Default::default()
    };
    let texts = page_texts(&convert_with_options(&path, &options).unwrap().pdf);
    assert_eq!(texts.len(), 2);
    for (index, text) in texts.iter().enumerate() {
        assert!(text.contains(&format!("Page{}of2", index + 1)), "{text}");
    }
}

#[test]
fn first_pages_streaming_limits_the_workbook_across_chunks() {
    let data = build_workbook(&[
        TestSheet {
            name: "Intro",
            rows: 1,
            footer: "&RPage [&P] of [&N]",
            ..Default::default()
        },
        TestSheet {
            name: "Data",
            rows: 110,
            footer: "&RPage [&P] of [&N]",
            ..Default::default()
        },
    ]);
    let whole = convert_bytes(&data, Format::Xlsx, &ConvertOptions::default()).unwrap();
    let pages = page_texts(&whole.pdf);
    assert!(pages.len() >= 3);
    for (chunk_size, limit) in [(20, 1), (500, 2), (20, 9)] {
        let options = ConvertOptions {
            streaming: true,
            streaming_chunk_size: Some(chunk_size),
            first_pages: Some(limit),
            ..Default::default()
        };
        let result = convert_bytes(&data, Format::Xlsx, &options).unwrap();
        assert_eq!(result.metrics.unwrap().page_count as usize, pages.len());
        assert_eq!(
            page_texts(&result.pdf),
            pages[..pages.len().min(limit as usize)]
        );
    }
}

#[test]
fn first_pages_streaming_counts_only_retained_sheet_pages() {
    let data = build_workbook(&[
        TestSheet {
            name: "Intro",
            rows: 1,
            ..Default::default()
        },
        TestSheet {
            name: "Spread",
            rows: 1,
            has_far_cell: true,
            ..Default::default()
        },
    ]);
    let batch = ConvertOptions {
        skip_empty_pages: true,
        ..Default::default()
    };
    let whole = convert_bytes(&data, Format::Xlsx, &batch).unwrap();
    let pages = page_texts(&whole.pdf);
    assert_eq!(pages.len(), 3);
    for limit in [1, 2, 3] {
        let options = ConvertOptions {
            streaming: true,
            first_pages: Some(limit),
            ..batch.clone()
        };
        let result = convert_bytes(&data, Format::Xlsx, &options).unwrap();
        assert_eq!(result.metrics.unwrap().page_count, 3);
        assert_eq!(page_texts(&result.pdf), pages[..limit as usize]);
    }
}

#[test]
fn first_pages_streaming_applies_tag_policy_even_at_a_chunk_boundary() {
    let data = build_workbook(&[
        TestSheet {
            name: "One",
            rows: 1,
            ..Default::default()
        },
        TestSheet {
            name: "Two",
            rows: 1,
            ..Default::default()
        },
    ]);
    let options = ConvertOptions {
        streaming: true,
        first_pages: Some(1),
        tagged: true,
        ..Default::default()
    };
    let result = convert_bytes(&data, Format::Xlsx, &options).unwrap();
    assert_eq!(result.metrics.unwrap().page_count, 2);
    assert_eq!(page_texts(&result.pdf).len(), 1);
    assert!(!String::from_utf8_lossy(&result.pdf).contains("/StructTreeRoot"));

    let required = ConvertOptions {
        pdf_ua: true,
        fallback_title: Some("Workbook".into()),
        ..options
    };
    let error = convert_bytes(&data, Format::Xlsx, &required).expect_err("a page was omitted");
    assert!(error.to_string().contains("first_pages"), "{error}");
}

/// Objects left behind in individual chunks do not count. A PDF reader
/// must be able to reach the structure and XMP from the final catalog.
fn check_workbook_catalog(pdf: &[u8], tagged: bool, xmp_fields: &[&str]) {
    let doc = lopdf::Document::load_mem(pdf).unwrap();
    let catalog = doc.catalog().unwrap();
    if tagged {
        let tree = doc.get_dict_in_dict(catalog, b"StructTreeRoot").unwrap();
        assert!(tree.has(b"K"));
        doc.get_dict_in_dict(tree, b"ParentTree").unwrap();
        let info = doc.get_dict_in_dict(catalog, b"MarkInfo").unwrap();
        assert!(info.get(b"Marked").unwrap().as_bool().unwrap());
        for page in doc.get_pages().into_values() {
            assert!(doc.get_dictionary(page).unwrap().has(b"StructParents"));
        }
    }
    if !xmp_fields.is_empty() {
        let metadata = catalog
            .get_deref(b"Metadata", &doc)
            .unwrap()
            .as_stream()
            .unwrap();
        let xmp = String::from_utf8(metadata.get_plain_content().unwrap()).unwrap();
        for field in xmp_fields {
            assert!(xmp.contains(field), "missing {field} from catalog metadata");
        }
    }
}

#[test]
fn streaming_keeps_tags_across_row_chunks() {
    let data = build_xlsx_with_rows(130, 2);
    let options = ConvertOptions {
        tagged: true,
        ..Default::default()
    };
    let batch = convert_bytes(&data, Format::Xlsx, &options).unwrap();
    check_workbook_catalog(&batch.pdf, true, &[]);
    let expected = page_texts(&batch.pdf);
    assert!(expected.len() >= 3);
    for chunk_size in [1000, 20] {
        let requested = ConvertOptions {
            streaming: true,
            streaming_chunk_size: Some(chunk_size),
            ..options.clone()
        };
        let result = convert_bytes(&data, Format::Xlsx, &requested).unwrap();
        assert_eq!(page_texts(&result.pdf), expected);
        check_workbook_catalog(&result.pdf, true, &[]);
    }
}

#[test]
fn streaming_keeps_pdf_standards_across_sheets() {
    use crate::config::PdfStandard;
    let data = build_workbook(&["North", "Central", "South"].map(|name| TestSheet {
        name,
        rows: 3,
        footer: "&CPage &P of &N",
        ..Default::default()
    }));
    let part_two = "<pdfaid:part>2</pdfaid:part>";
    let ua = "<pdfuaid:part>1</pdfuaid:part>";
    for (pdf_standard, pdf_ua, fields) in [
        (
            Some(PdfStandard::PdfA2b),
            false,
            &[part_two, "<pdfaid:conformance>B</pdfaid:conformance>"][..],
        ),
        (None, true, &[ua][..]),
        (
            Some(PdfStandard::PdfA2a),
            false,
            &[part_two, "<pdfaid:conformance>A</pdfaid:conformance>"][..],
        ),
        (Some(PdfStandard::PdfA2b), true, &[part_two, ua][..]),
    ] {
        let options = ConvertOptions {
            pdf_standard,
            pdf_ua,
            fallback_title: Some("Quarterly sales".into()),
            ..Default::default()
        };
        let batch = convert_bytes(&data, Format::Xlsx, &options).unwrap();
        let tagged = pdf_ua || pdf_standard == Some(PdfStandard::PdfA2a);
        check_workbook_catalog(&batch.pdf, tagged, fields);
        let requested = ConvertOptions {
            streaming: true,
            ..options
        };
        let result = convert_bytes(&data, Format::Xlsx, &requested).unwrap();
        assert_eq!(result.metrics.unwrap().page_count, 3);
        assert_eq!(page_texts(&result.pdf), page_texts(&batch.pdf));
        check_workbook_catalog(&result.pdf, tagged, fields);
    }
}

#[test]
fn streaming_reports_the_memory_tradeoff_only_for_document_wide_exports() {
    let data = build_xlsx_with_rows(3, 2);
    for (streaming, tagged, expected) in [(true, false, 0), (false, true, 0), (true, true, 1)] {
        let options = ConvertOptions {
            streaming,
            tagged,
            ..Default::default()
        };
        let result = convert_bytes(&data, Format::Xlsx, &options).unwrap();
        let warnings = result.warnings.iter().filter(|w| {
            let message = w.to_string();
            message.contains("streaming") && message.contains("memory")
        });
        assert_eq!(warnings.count(), expected);
    }
}
