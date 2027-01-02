use crate::config::ConvertOptions;
use crate::ir::*;
use crate::parser::Parser;
use crate::parser::xlsx::XlsxParser;
use crate::render::font_context::FontSearchContext;
use crate::render::pdf::{
    PaintedKind, PlacedTextRun, compiled_glyph_runs, compiled_paint_sequence, compiled_text_runs,
};
use crate::render::typst_gen::{generate_typst, generate_typst_with_options_and_font_context};

/// Half the cell padding a workbook's 10pt cell carries, each side.
const INSET_PT: f64 = 2.5;

fn arial(text: &str, print_scale: f64) -> Run {
    Run {
        text: text.to_string(),
        style: TextStyle {
            font_family: Some("Arial".to_string()),
            font_size: Some(10.0 * print_scale),
            ..TextStyle::default()
        },
        href: None,
        footnote: None,
        inline_box: None,
    }
}

/// A worksheet page that starts its one wrapped, centred cell at the left edge
/// of the paper.
fn cell_page(runs: Vec<Run>, column_pt: f64, print_scale: f64) -> SheetPage {
    let inset_pt: f64 = INSET_PT * print_scale;
    SheetPage {
        name: String::new(),
        size: PageSize::default(),
        margins: Margins {
            left: 0.0,
            ..Margins::default()
        },
        table: Table {
            rows: vec![TableRow {
                cant_split: false,
                cells: vec![TableCell {
                    content: vec![Block::Paragraph(Paragraph {
                        style: ParagraphStyle {
                            alignment: Some(Alignment::Center),
                            ..ParagraphStyle::default()
                        },
                        runs,
                    })],
                    padding: Some(Insets {
                        top: 1.0,
                        right: inset_pt,
                        bottom: 1.5,
                        left: inset_pt,
                    }),
                    wraps_text: true,
                    ..TableCell::default()
                }],
                height: None,
                minimum_height: None,
            }],
            column_widths: vec![column_pt * print_scale],
            border_paint_model: TableBorderPaintModel::ExcelBoundaryBands,
            seats_bottom_aligned_text_on_descender: true,
            print_scale: (print_scale != 1.0).then_some(print_scale),
            ..Table::default()
        },
        header: None,
        footer: None,
        charts: vec![],
        images: Vec::new(),
        text_boxes: Vec::new(),
        shapes: Vec::new(),
        paper_map: None,
    }
}

fn source(page: SheetPage) -> String {
    generate_typst(&document(page))
        .expect("the sheet should generate Typst")
        .source
}

fn document(page: SheetPage) -> Document {
    Document {
        metadata: Metadata::default(),
        pages: vec![Page::Sheet(page)],
        styles: StyleSheet::default(),
    }
}

/// The text runs of the page with their starts in sheet points.
fn starts(source: &str, print_scale: f64) -> Vec<(String, f64)> {
    compiled_text_runs(source, 0)
        .unwrap_or_else(|error| panic!("the cell must compile: {error}\n{source}"))
        .into_iter()
        .map(|run| (run.text.trim_end().to_string(), run.left_pt / print_scale))
        .collect()
}

fn assert_starts(actual: &[(String, f64)], expected: &[(&str, f64)], case: &str) {
    let texts: Vec<&str> = actual.iter().map(|(text, _)| text.as_str()).collect();
    let expected_texts: Vec<&str> = expected.iter().map(|(text, _)| *text).collect();
    assert_eq!(texts, expected_texts, "{case}");
    for ((text, start), (_, native)) in actual.iter().zip(expected) {
        assert!(
            (start - native).abs() < 0.01,
            "{case}: Excel starts {text:?} {native}pt from the gridline, the line starts {start}pt"
        );
    }
}

/// The starts of Excel for Mac 16.118 for Arial 10, in points from the left
/// gridline. A rule that rounds each line for itself misses `Amount` in the
/// 48pt column, and one that rounds the narrow lines down misses `Total` in
/// the 47pt column.
#[test]
fn lines_ended_by_line_feeds_start_where_excel_starts_them() {
    for (text, column_pt, native) in [
        (
            "Amount\nTotal",
            47.0,
            vec![("Amount", 6.0), ("Total", 13.0)],
        ),
        (
            "Amount\nTotal",
            50.0,
            vec![("Amount", 7.0), ("Total", 14.0)],
        ),
        (
            "Amount\nTotal",
            55.0,
            vec![("Amount", 10.0), ("Total", 17.0)],
        ),
        (
            "Amount\nTotal",
            67.0,
            vec![("Amount", 16.0), ("Total", 23.0)],
        ),
        (
            "Amount\nspent\nItem",
            47.0,
            vec![("Amount", 6.0), ("spent", 11.0), ("Item", 14.0)],
        ),
        (
            "Amount\nspent\nItem",
            60.0,
            vec![("Amount", 12.0), ("spent", 17.0), ("Item", 20.0)],
        ),
        ("A\nTotal sum", 60.0, vec![("A", 27.0), ("Total sum", 8.0)]),
        (
            "Amount\nbudgeted",
            54.0,
            vec![("Amount", 10.0), ("budgeted", 5.0)],
        ),
        (
            "Amount\nbudgeted",
            60.0,
            vec![("Amount", 13.0), ("budgeted", 8.0)],
        ),
    ] {
        for print_scale in [1.0, 0.78, 0.5] {
            let page = cell_page(vec![arial(text, print_scale)], column_pt, print_scale);
            assert_starts(
                &starts(&source(page), print_scale),
                &native,
                &format!("{text:?} in {column_pt}pt at {print_scale}"),
            );
        }
    }
}

/// Lines the text breaks into by itself follow the same rule. The spaces they
/// break at take no part in it.
#[test]
fn wrapped_lines_start_where_excel_starts_them() {
    for (text, column_pt, native) in [
        (
            "Gift budget left",
            47.0,
            vec![("Gift", 16.0), ("budget", 7.0), ("left", 17.0)],
        ),
        (
            "Gift budget left",
            50.0,
            vec![("Gift", 18.0), ("budget", 9.0), ("left", 19.0)],
        ),
        (
            "Gift budget left",
            60.0,
            vec![("Gift budget", 4.0), ("left", 23.0)],
        ),
        (
            "Amount budgeted",
            63.0,
            vec![("Amount", 14.0), ("budgeted", 9.0)],
        ),
        (
            "Amount budgeted",
            74.0,
            vec![("Amount", 20.0), ("budgeted", 15.0)],
        ),
        (
            "well-known brands",
            60.0,
            vec![("well-known", 5.0), ("brands", 14.0)],
        ),
    ] {
        let page = cell_page(vec![arial(text, 1.0)], column_pt, 1.0);
        assert_starts(
            &starts(&source(page), 1.0),
            &native,
            &format!("{text:?} in {column_pt}pt"),
        );
    }
}

/// The runs of a line share its seat and follow each other on whole points,
/// whatever their fonts.
#[test]
fn runs_of_a_line_follow_each_other_on_whole_points() {
    let mut bold: Run = arial("unt\nTo", 1.0);
    bold.style.bold = Some(true);
    let runs = vec![arial("Amo", 1.0), bold, arial("tal", 1.0)];
    for (column_pt, native) in [
        (
            47.0,
            [("Amo", 6.0), ("unt", 27.0), ("To", 13.0), ("tal", 25.0)],
        ),
        (
            60.0,
            [("Amo", 12.0), ("unt", 33.0), ("To", 19.0), ("tal", 31.0)],
        ),
    ] {
        assert_starts(
            &starts(&source(cell_page(runs.clone(), column_pt, 1.0)), 1.0),
            &native,
            &format!("rich text in {column_pt}pt"),
        );
    }
}

fn assert_number_precedes_word(runs: &[PlacedTextRun], digits: &str, word: &str) {
    let number = runs
        .iter()
        .position(|run| run.text.trim() == digits)
        .unwrap_or_else(|| panic!("missing {digits} in {runs:?}"));
    let letters = runs
        .iter()
        .position(|run| run.text.chars().any(|ch| word.contains(ch)))
        .unwrap_or_else(|| panic!("missing {word} in {runs:?}"));
    assert!(
        letters < number,
        "the frame must keep logical reading order"
    );
    let (word, number) = (&runs[letters], &runs[number]);
    assert!(
        number.ink_end_pt <= word.left_pt + 0.001,
        "the number ends at {}pt but the word starts at {}pt: {runs:?}",
        number.ink_end_pt,
        word.left_pt,
    );
}

#[test]
fn centred_bidi_cells_keep_numbers_beside_their_words() {
    let data = include_bytes!("../../../../tests/fixtures/xlsx/issue-3206-centered-bidi.xlsx");
    let (doc, _) = XlsxParser.parse(data, &ConvertOptions::default()).unwrap();
    let markup = generate_typst(&doc).unwrap();
    let runs = compiled_text_runs(&markup.source, 0).unwrap();
    for (word, digits) in [("مثال", "03"), ("מספר", "42")] {
        assert_number_precedes_word(&runs, digits, word);
    }
}

#[test]
fn centred_bidi_runs_with_different_styles_share_one_line() {
    for scale in [1.0, 0.74] {
        let mut number = arial("725", scale);
        number.style.bold = Some(true);
        number.style.underline = Some(true);
        let runs = vec![arial("מחיר ", scale), number, arial("\nTotal", scale)];
        let markup = source(cell_page(runs, 96.0, scale));
        let placed = compiled_text_runs(&markup, 0).unwrap();
        assert_number_precedes_word(&placed, "725", "מחיר");
    }
}

#[test]
fn centred_bidi_numbers_keep_their_place_when_raised() {
    let mut digits = arial("89", 1.0);
    digits.style.raise_pt = Some(2.0);
    let runs = vec![arial("سعر ", 1.0), digits, arial("\nRetail", 1.0)];
    let markup = source(cell_page(runs, 96.0, 1.0));
    let before = crate::render::pdf::compiled_text_runs_before_line_seating(&markup, 0).unwrap();
    assert_number_precedes_word(&before, "89", "سعر");
    let after = compiled_text_runs(&markup, 0).unwrap();
    assert_number_precedes_word(&after, "89", "سعر");
}

#[test]
fn centred_bidi_layout_keeps_the_shaped_positions_across_run_boundaries() {
    // The base paragraph is left-to-right. These texts can still reorder
    // within a line, including when the two runs use different fonts.
    for (start, end) in [
        ("Item ", "מספר 14"),
        ("١٢ ", "٣٤"),
        ("\u{2067}A ", "12\u{2069}"),
        ("\u{1e900}\u{1e922} ", "03"),
    ] {
        let mut last = arial(end, 1.0);
        last.style.bold = Some(true);
        let runs = vec![arial(start, 1.0), last, arial("\nTotal", 1.0)];
        let markup = source(cell_page(runs, 144.0, 1.0));
        let positions = |passes| {
            compiled_glyph_runs(&markup, 0, passes)
                .unwrap()
                .into_iter()
                .map(|run| (run.text, run.left_pt))
                .collect::<Vec<_>>()
        };
        let shaped = positions(false);
        assert!(shaped.len() >= 3, "{shaped:?}");
        assert_eq!(positions(true), shaped, "{start:?} and {end:?}");
    }
}

/// Codegen reserves the rounding of a run's advances as one uniform tracking
/// over all its lines, so no line of it adds up to its own rounded advances.
/// Every glyph still belongs on a whole point.
#[test]
fn every_glyph_of_a_wrapped_line_stands_on_a_whole_point() {
    let page = cell_page(vec![arial("Monthly gift budget left over", 1.0)], 62.0, 1.0);
    let runs = compiled_glyph_runs(&source(page), 0, true).unwrap();
    assert!(runs.len() > 1, "the text must wrap: {runs:?}");
    for run in runs {
        for origin in std::iter::once(0.0)
            .chain(run.glyph_origins_pt())
            .map(|origin| origin + run.left_pt)
        {
            assert!(
                (origin - origin.round()).abs() < 1e-6,
                "{:?} has a glyph at {origin}pt",
                run.text
            );
        }
    }
}

/// Typst trims a full-width bracket at the start of a line and moves the second
/// letter of a kerned pair, both by an offset of the glyph. Excel does neither.
#[test]
fn no_glyph_of_a_seated_line_keeps_an_offset() {
    let mut kerned: Run = arial("Value\nAVA To", 1.0);
    kerned.style.bold = Some(true);
    // Spacing the source states keeps the kerning on.
    kerned.style.letter_spacing = Some(0.0);
    let mut bracketed: Run = arial("\u{ff08}원\u{ff09}\n\u{300c}합계\u{300d}", 1.0);
    bracketed.style.font_family = Some("Malgun Gothic".to_string());
    for run in [bracketed, kerned] {
        let page = cell_page(vec![run], 48.0, 1.0);
        for run in compiled_text_runs(&source(page), 0).unwrap() {
            assert!(
                run.glyph_x_offsets_pt.iter().all(|offset| *offset == 0.0),
                "{:?} is drawn off its seat by {:?}",
                run.text,
                run.glyph_x_offsets_pt
            );
        }
    }
}

#[test]
fn an_underline_moves_with_its_line() {
    let mut underlined: Run = arial("Amount\nTotal", 1.0);
    underlined.style.underline = Some(true);
    let page = cell_page(vec![underlined], 48.0, 1.0);
    let painted = compiled_paint_sequence(&source(page), &[], 0).unwrap();
    let lefts = |kind: PaintedKind| -> Vec<f64> {
        painted
            .iter()
            .filter(|item| item.kind == kind)
            .map(|item| item.bounds.0)
            .collect()
    };
    let texts: Vec<f64> = lefts(PaintedKind::Text);
    let rules: Vec<f64> = lefts(PaintedKind::Shape);
    assert_eq!((texts.len(), rules.len()), (2, 2), "{painted:?}");
    for (text, rule) in texts.iter().zip(&rules) {
        assert!(
            (text - rule).abs() < 0.01,
            "text at {text}pt, its underline at {rule}pt"
        );
    }
}

/// Where the rule was not measured, or Excel breaks the text elsewhere, the
/// lines stay where Typst centres them.
#[test]
fn other_cells_keep_their_lines() {
    let is_marked =
        |page: SheetPage| -> bool { source(page).contains(super::CENTRED_LINES_LABEL_PREFIX) };
    let page = |text: &str| -> SheetPage { cell_page(vec![arial(text, 1.0)], 48.0, 1.0) };
    assert!(is_marked(page("Amount\nTotal")));
    assert!(
        !is_marked(page("Total")),
        "codegen seats a single line itself"
    );
    assert!(!is_marked(page("Amount\tA\nTotal")));

    let changed = |change: fn(&mut TableCell)| -> SheetPage {
        let mut page = page("Amount\nTotal");
        change(&mut page.table.rows[0].cells[0]);
        page
    };
    assert!(!is_marked(changed(|cell| cell.wraps_text = false)));
    assert!(!is_marked(changed(|cell| {
        cell.padding = Some(Insets {
            left: 14.0,
            right: 2.0,
            ..Insets::default()
        });
    })));
    for alignment in [None, Some(Alignment::Left), Some(Alignment::Right)] {
        let mut page = page("Amount\nTotal");
        if let Block::Paragraph(paragraph) = &mut page.table.rows[0].cells[0].content[0] {
            paragraph.style.alignment = alignment;
        }
        assert!(!is_marked(page), "{alignment:?}");
    }
}

/// Excel breaks a word its column cannot hold, Typst lets it stand out on both
/// sides. The lines around it have no counterpart to be seated by.
#[test]
fn lines_around_an_overlong_word_keep_their_places() {
    let source: String = source(cell_page(
        vec![arial("Anniversaries\nTotal", 1.0)],
        40.0,
        1.0,
    ));
    assert!(source.contains(super::CENTRED_LINES_LABEL_PREFIX));
    let lefts = |apply_frame_passes: bool| -> Vec<f64> {
        compiled_glyph_runs(&source, 0, apply_frame_passes)
            .unwrap()
            .iter()
            .map(|run| run.left_pt)
            .collect()
    };
    assert_eq!(lefts(true), lefts(false));
}

/// Excel takes the spaces of Hangul whose face is not there from Times New
/// Roman, Typst from the face of the Hangul, so the width of such a line is not
/// Excel's (issue #1625). `04_payroll_ko.xlsx` holds these headers.
#[test]
fn hangul_spaced_in_a_substitute_face_keeps_its_place() {
    let context = FontSearchContext::for_test(Vec::new(), &["Malgun Gothic"], &[], &[]);
    let is_marked = |text: &str, family: &str| -> bool {
        let mut run: Run = arial(text, 1.0);
        run.style.font_family = Some(family.to_string());
        generate_typst_with_options_and_font_context(
            &document(cell_page(vec![run], 48.0, 1.0)),
            &ConvertOptions::default(),
            Some(&context),
        )
        .unwrap()
        .source
        .contains(super::CENTRED_LINES_LABEL_PREFIX)
    };
    assert!(!is_marked("지급 합계\n원", "Noto Sans CJK SC"));
    assert!(is_marked("지급\n합계", "Noto Sans CJK SC"));
    assert!(is_marked("지급 합계\n원", "Malgun Gothic"));
}
