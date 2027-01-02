use super::*;
use crate::ir::ChartAreaOutline;

#[test]
fn test_generate_flow_page_with_text_header() {
    use crate::ir::{HFInline, HeaderFooter, HeaderFooterParagraph};

    let doc = make_doc(vec![Page::Flow(FlowPage {
        first_header: None,
        even_pages: None,
        first_footer: None,
        size: PageSize::default(),
        margins: Margins::default(),
        content: vec![make_paragraph("Body text")],
        header: Some(HeaderFooter {
            shapes: Vec::new(),
            distance_from_edge: None,
            sheet_print_scale: None,
            paragraphs: vec![HeaderFooterParagraph {
                style: ParagraphStyle::default(),
                elements: vec![HFInline::Run(Run {
                    text: "Document Title".to_string(),
                    style: TextStyle::default(),
                    href: None,
                    footnote: None,
                    inline_box: None,
                })],
                border: None,
                border_space: None,
                sheet_section_is_rich: false,
                frame: None,
            }],
            ..HeaderFooter::default()
        }),
        footer: None,
        columns: None,
        line_grid_pitch: None,
        line_grid_snaps_lines: false,
        line_grid_snaps_cell_lines: false,
        page_numbering: None,
        page_borders: None,
        line_numbering: None,
        vertical_alignment: None,
    })]);
    let output = generate_typst(&doc).unwrap();
    assert!(output.source.contains("header:"));
    assert!(output.source.contains("Document Title"));
}

#[test]
fn test_generate_flow_page_with_page_number_footer() {
    use crate::ir::{HFInline, HeaderFooter, HeaderFooterParagraph};

    let doc = make_doc(vec![Page::Flow(FlowPage {
        first_header: None,
        even_pages: None,
        first_footer: None,
        size: PageSize::default(),
        margins: Margins::default(),
        content: vec![make_paragraph("Body text")],
        header: None,
        footer: Some(HeaderFooter {
            shapes: Vec::new(),
            distance_from_edge: Some(35.4),
            sheet_print_scale: None,
            paragraphs: vec![HeaderFooterParagraph {
                style: ParagraphStyle::default(),
                elements: vec![
                    HFInline::Run(Run {
                        text: "Page ".to_string(),
                        style: TextStyle::default(),
                        href: None,
                        footnote: None,
                        inline_box: None,
                    }),
                    HFInline::PageNumber(TextStyle::default()),
                ],
                border: None,
                border_space: None,
                sheet_section_is_rich: false,
                frame: None,
            }],
            ..HeaderFooter::default()
        }),
        columns: None,
        line_grid_pitch: None,
        line_grid_snaps_lines: false,
        line_grid_snaps_cell_lines: false,
        page_numbering: None,
        page_borders: None,
        line_numbering: None,
        vertical_alignment: None,
    })]);
    let output = generate_typst(&doc).unwrap();
    assert!(output.source.contains("footer:"));
    assert!(output.source.contains(r#"counter(page).display("1")"#));
    assert!(output.source.contains("Page "));
    // Word pins the footer's bottom `w:footer` points above the page edge.
    assert!(output.source.contains("footer-descent: 0pt"));
    assert!(output.source.contains("block(width: 100%, height: 36.6pt)"));
    assert!(output.source.contains("place(bottom"));
}

#[test]
fn test_generate_footer_with_compound_border_and_right_positioned_tab() {
    use crate::ir::{
        BorderSide, CellBorder, HFInline, HeaderFooter, HeaderFooterParagraph, PositionedTab,
        PositionedTabAlignment, PositionedTabRelativeTo,
    };

    let doc = make_doc(vec![Page::Flow(FlowPage {
        first_header: None,
        even_pages: None,
        first_footer: None,
        size: PageSize::default(),
        margins: Margins::default(),
        content: vec![make_paragraph("Body")],
        header: None,
        footer: Some(HeaderFooter {
            shapes: Vec::new(),
            distance_from_edge: None,
            sheet_print_scale: None,
            paragraphs: vec![HeaderFooterParagraph {
                style: ParagraphStyle::default(),
                elements: vec![
                    HFInline::Run(Run {
                        text: "Left".to_string(),
                        style: TextStyle::default(),
                        href: None,
                        footnote: None,
                        inline_box: None,
                    }),
                    HFInline::PositionedTab(PositionedTab {
                        alignment: PositionedTabAlignment::Right,
                        relative_to: PositionedTabRelativeTo::Margin,
                        leader: TabLeader::None,
                    }),
                    HFInline::Run(Run {
                        text: "Page ".to_string(),
                        style: TextStyle::default(),
                        href: None,
                        footnote: None,
                        inline_box: None,
                    }),
                    HFInline::PageNumber(TextStyle::default()),
                ],
                border: Some(CellBorder {
                    top: Some(BorderSide {
                        width: 3.0,
                        color: Color::new(0x62, 0x24, 0x23),
                        style: BorderLineStyle::Double,
                        join: LineJoin::Round,
                        cap: LineCap::Flat,
                    }),
                    bottom: None,
                    left: None,
                    right: None,
                }),
                border_space: None,
                sheet_section_is_rich: false,
                frame: None,
            }],
            ..HeaderFooter::default()
        }),
        columns: None,
        line_grid_pitch: None,
        line_grid_snaps_lines: false,
        line_grid_snaps_cell_lines: false,
        page_numbering: None,
        page_borders: None,
        line_numbering: None,
        vertical_alignment: None,
    })]);

    let output = generate_typst(&doc).unwrap();
    assert!(output.source.contains("#grid(columns: (1fr, auto)"));
    assert!(output.source.contains("rgb(98, 36, 35)"));
    assert_eq!(output.source.matches("line(length: 100%").count(), 2);
}

#[test]
fn a_page_anchored_footer_frame_paints_below_body_content() {
    use crate::ir::{
        FrameAnchor, HFInline, HeaderFooter, HeaderFooterFrame, HeaderFooterParagraph,
    };

    let doc = make_doc(vec![Page::Flow(FlowPage {
        first_header: None,
        even_pages: None,
        first_footer: None,
        size: PageSize::default(),
        margins: Margins::default(),
        content: vec![make_paragraph("Body")],
        header: None,
        footer: Some(HeaderFooter {
            shapes: Vec::new(),
            distance_from_edge: None,
            sheet_print_scale: None,
            paragraphs: vec![HeaderFooterParagraph {
                style: ParagraphStyle::default(),
                elements: vec![HFInline::Run(Run {
                    text: "Framed footer".to_string(),
                    style: TextStyle::default(),
                    href: None,
                    footnote: None,
                    inline_box: None,
                })],
                border: None,
                border_space: None,
                sheet_section_is_rich: false,
                frame: Some(HeaderFooterFrame {
                    wraps_text: true,
                    anchor_paragraph_index: None,
                    x: Some(71.8),
                    y: Some(198.5),
                    width: None,
                    height: None,
                    horizontal_anchor: FrameAnchor::Page,
                    vertical_anchor: FrameAnchor::Page,
                    horizontal_align: None,
                    vertical_align: None,
                    inset_left: 0.0,
                    inset_right: 0.0,
                    inset_top: 0.0,
                    text_clip_height: None,
                    bottom_offset: None,
                }),
            }],
            ..HeaderFooter::default()
        }),
        columns: None,
        line_grid_pitch: None,
        line_grid_snaps_lines: false,
        line_grid_snaps_cell_lines: false,
        page_numbering: None,
        page_borders: None,
        line_numbering: None,
        vertical_alignment: None,
    })]);

    let output = generate_typst(&doc).unwrap();
    assert!(output.source.contains("background: ["));
    assert!(
        output
            .source
            .contains("#place(top + left, dx: 71.8pt, dy: 198.5pt)")
    );
    assert!(!output.source.contains("foreground: ["));
    assert!(!output.source.contains("footer:"));
}

/// A page number inside a page-anchored frame has to compile.
///
/// The frame is emitted as a `#place` at document level, where the page
/// counter has no context of its own, so a bare `#counter(page).display()`
/// makes Typst abort the whole conversion (issue #788).
#[test]
fn test_page_anchored_frame_page_number_compiles() {
    use crate::ir::{
        FrameAnchor, HFInline, HeaderFooter, HeaderFooterFrame, HeaderFooterParagraph,
    };

    let doc = make_doc(vec![Page::Flow(FlowPage {
        first_header: None,
        even_pages: None,
        first_footer: None,
        size: PageSize::default(),
        margins: Margins::default(),
        content: vec![make_paragraph("Body")],
        header: Some(HeaderFooter {
            shapes: Vec::new(),
            distance_from_edge: None,
            sheet_print_scale: None,
            paragraphs: vec![HeaderFooterParagraph {
                style: ParagraphStyle::default(),
                elements: vec![HFInline::PageNumber(TextStyle::default())],
                border: None,
                border_space: None,
                sheet_section_is_rich: false,
                frame: Some(HeaderFooterFrame {
                    wraps_text: true,
                    anchor_paragraph_index: None,
                    x: Some(50.0),
                    y: Some(25.0),
                    width: None,
                    height: None,
                    horizontal_anchor: FrameAnchor::Page,
                    vertical_anchor: FrameAnchor::Page,
                    horizontal_align: None,
                    vertical_align: None,
                    inset_left: 0.0,
                    inset_right: 0.0,
                    inset_top: 0.0,
                    text_clip_height: None,
                    bottom_offset: None,
                }),
            }],
            ..HeaderFooter::default()
        }),
        footer: None,
        columns: None,
        line_grid_pitch: None,
        line_grid_snaps_lines: false,
        line_grid_snaps_cell_lines: false,
        page_numbering: None,
        page_borders: None,
        line_numbering: None,
        vertical_alignment: None,
    })]);

    let output = generate_typst(&doc).unwrap();
    assert!(
        output
            .source
            .contains("#place(top + left, dx: 50pt, dy: 25pt)"),
        "the frame is still placed at document level: {}",
        output.source
    );
    assert!(
        output.source.contains("#context counter(page)"),
        "the counter needs its own context there: {}",
        output.source
    );
    crate::render::pdf::compile_to_pdf(&output.source, &output.images, None, &[], false, false)
        .expect("a framed page number must compile");
}

#[test]
fn test_generate_flow_page_with_header_and_footer() {
    use crate::ir::{HFInline, HeaderFooter, HeaderFooterParagraph};

    let doc = make_doc(vec![Page::Flow(FlowPage {
        first_header: None,
        even_pages: None,
        first_footer: None,
        size: PageSize::default(),
        margins: Margins::default(),
        content: vec![make_paragraph("Body")],
        header: Some(HeaderFooter {
            shapes: Vec::new(),
            distance_from_edge: None,
            sheet_print_scale: None,
            paragraphs: vec![HeaderFooterParagraph {
                style: ParagraphStyle::default(),
                elements: vec![HFInline::Run(Run {
                    text: "Header".to_string(),
                    style: TextStyle::default(),
                    href: None,
                    footnote: None,
                    inline_box: None,
                })],
                border: None,
                border_space: None,
                sheet_section_is_rich: false,
                frame: None,
            }],
            ..HeaderFooter::default()
        }),
        footer: Some(HeaderFooter {
            shapes: Vec::new(),
            distance_from_edge: None,
            sheet_print_scale: None,
            paragraphs: vec![HeaderFooterParagraph {
                style: ParagraphStyle::default(),
                elements: vec![HFInline::PageNumber(TextStyle::default())],
                border: None,
                border_space: None,
                sheet_section_is_rich: false,
                frame: None,
            }],
            ..HeaderFooter::default()
        }),
        columns: None,
        line_grid_pitch: None,
        line_grid_snaps_lines: false,
        line_grid_snaps_cell_lines: false,
        page_numbering: None,
        page_borders: None,
        line_numbering: None,
        vertical_alignment: None,
    })]);
    let output = generate_typst(&doc).unwrap();
    assert!(output.source.contains("header:") && output.source.contains("footer:"));
}

#[test]
fn test_generate_flow_page_without_header_footer() {
    let doc = make_doc(vec![make_flow_page(vec![make_paragraph("Body")])]);
    let output = generate_typst(&doc).unwrap();
    assert!(!output.source.contains("header:"));
    assert!(!output.source.contains("footer:"));
}

#[test]
fn test_generate_typst_inserts_pagebreak_between_flow_pages() {
    let first = Page::Flow(FlowPage {
        first_header: None,
        even_pages: None,
        first_footer: None,
        size: PageSize::default(),
        margins: Margins::default(),
        content: vec![make_paragraph("First section")],
        header: None,
        footer: None,
        columns: None,
        line_grid_pitch: None,
        line_grid_snaps_lines: false,
        line_grid_snaps_cell_lines: false,
        page_numbering: None,
        page_borders: None,
        line_numbering: None,
        vertical_alignment: None,
    });
    let second = Page::Flow(FlowPage {
        first_header: None,
        even_pages: None,
        first_footer: None,
        size: PageSize::default(),
        margins: Margins::default(),
        content: vec![make_paragraph("Second section")],
        header: None,
        footer: None,
        columns: None,
        line_grid_pitch: None,
        line_grid_snaps_lines: false,
        line_grid_snaps_cell_lines: false,
        page_numbering: None,
        page_borders: None,
        line_numbering: None,
        vertical_alignment: None,
    });

    let output = generate_typst(&make_doc(vec![first, second])).unwrap();
    let pagebreak_count = output.source.matches("#pagebreak()").count();

    assert_eq!(pagebreak_count, 1);
}

#[test]
fn test_fixed_page_with_background_color() {
    let page = Page::Fixed(FixedPage {
        size: PageSize {
            width: 720.0,
            height: 540.0,
        },
        elements: vec![],
        background_color: Some(Color::new(255, 0, 0)),
        background_gradient: None,
        links: Vec::new(),
    });
    let doc = make_doc(vec![page]);
    let output = generate_typst(&doc).unwrap();
    assert!(output.source.contains("fill: rgb(255, 0, 0)"));
}

#[test]
fn test_fixed_page_without_background_color() {
    let page = Page::Fixed(FixedPage {
        size: PageSize {
            width: 720.0,
            height: 540.0,
        },
        elements: vec![],
        background_color: None,
        background_gradient: None,
        links: Vec::new(),
    });
    let doc = make_doc(vec![page]);
    let output = generate_typst(&doc).unwrap();
    assert!(
        output.source.contains("fill: white"),
        "Expected fill: white for no-background slide, got:\n{}",
        output.source
    );
}

#[test]
fn test_fixed_page_table_element() {
    let table = Table {
        rows: vec![TableRow {
            cant_split: false,
            minimum_height: None,
            cells: vec![
                TableCell {
                    content: vec![Block::Paragraph(Paragraph {
                        style: ParagraphStyle::default(),
                        runs: vec![Run {
                            text: "A1".to_string(),
                            style: TextStyle::default(),
                            href: None,
                            footnote: None,
                            inline_box: None,
                        }],
                    })],
                    ..TableCell::default()
                },
                TableCell {
                    content: vec![Block::Paragraph(Paragraph {
                        style: ParagraphStyle::default(),
                        runs: vec![Run {
                            text: "B1".to_string(),
                            style: TextStyle::default(),
                            href: None,
                            footnote: None,
                            inline_box: None,
                        }],
                    })],
                    ..TableCell::default()
                },
            ],
            height: None,
        }],
        column_widths: vec![100.0, 100.0],
        ..Table::default()
    };

    let page = Page::Fixed(FixedPage {
        size: PageSize {
            width: 720.0,
            height: 540.0,
        },
        elements: vec![FixedElement {
            x: 50.0,
            y: 100.0,
            width: 200.0,
            height: 50.0,
            kind: FixedElementKind::Table(table),
        }],
        background_color: None,
        background_gradient: None,
        links: Vec::new(),
    });

    let doc = make_doc(vec![page]);
    let output = generate_typst(&doc).unwrap();

    assert!(
        output
            .source
            .contains("#place(top + left, dx: 50pt, dy: 100pt)")
    );
    assert!(output.source.contains("#table("));
    assert!(output.source.contains("columns: (100pt, 100pt)"));
    assert!(output.source.contains("A1"));
    assert!(output.source.contains("B1"));
}

#[test]
fn test_hyperlink_generates_typst_link() {
    let doc = make_doc(vec![make_flow_page(vec![Block::Paragraph(Paragraph {
        style: ParagraphStyle::default(),
        runs: vec![Run {
            text: "Click me".to_string(),
            style: TextStyle::default(),
            href: Some(crate::ir::LinkTarget::Url(
                "https://example.com".to_string(),
            )),
            footnote: None,
            inline_box: None,
        }],
    })])]);

    let output = generate_typst(&doc).unwrap();
    assert!(
        output
            .source
            .contains(r#"#link("https://example.com")[Click me]"#)
    );
}

#[test]
fn test_hyperlink_with_styled_text() {
    let doc = make_doc(vec![make_flow_page(vec![Block::Paragraph(Paragraph {
        style: ParagraphStyle::default(),
        runs: vec![Run {
            text: "Bold link".to_string(),
            style: TextStyle {
                bold: Some(true),
                ..TextStyle::default()
            },
            href: Some(crate::ir::LinkTarget::Url(
                "https://example.com".to_string(),
            )),
            footnote: None,
            inline_box: None,
        }],
    })])]);

    let output = generate_typst(&doc).unwrap();
    assert!(output.source.contains(r#"#link("https://example.com")["#));
    assert!(output.source.contains("#text(weight: \"bold\")"));
}

#[test]
fn test_hyperlink_mixed_with_plain_text() {
    let doc = make_doc(vec![make_flow_page(vec![Block::Paragraph(Paragraph {
        style: ParagraphStyle::default(),
        runs: vec![
            Run {
                text: "Visit ".to_string(),
                style: TextStyle::default(),
                href: None,
                footnote: None,
                inline_box: None,
            },
            Run {
                text: "Rust".to_string(),
                style: TextStyle::default(),
                href: Some(crate::ir::LinkTarget::Url(
                    "https://rust-lang.org".to_string(),
                )),
                footnote: None,
                inline_box: None,
            },
            Run {
                text: " for more.".to_string(),
                style: TextStyle::default(),
                href: None,
                footnote: None,
                inline_box: None,
            },
        ],
    })])]);

    let output = generate_typst(&doc).unwrap();
    assert!(output.source.contains("Visit "));
    assert!(
        output
            .source
            .contains(r#"#link("https://rust-lang.org")[Rust]"#)
    );
    assert!(output.source.contains(" for more."));
}

#[test]
fn test_hyperlink_url_with_special_chars_escaped() {
    let doc = make_doc(vec![make_flow_page(vec![Block::Paragraph(Paragraph {
        style: ParagraphStyle::default(),
        runs: vec![Run {
            text: "Link".to_string(),
            style: TextStyle::default(),
            href: Some(crate::ir::LinkTarget::Url(
                "https://example.com/path?q=1&r=2".to_string(),
            )),
            footnote: None,
            inline_box: None,
        }],
    })])]);

    let output = generate_typst(&doc).unwrap();
    assert!(
        output
            .source
            .contains(r#"#link("https://example.com/path?q=1&r=2")[Link]"#)
    );
}

/// A note's content run: a note carries styled runs, not one string.
fn note_run(text: &str) -> Run {
    Run {
        text: text.to_string(),
        style: TextStyle::default(),
        href: None,
        footnote: None,
        inline_box: None,
    }
}

fn note_of(text: &str) -> Footnote {
    Footnote {
        content: vec![note_run(text)],
        ..Footnote::default()
    }
}

#[test]
fn test_footnote_generates_typst_footnote() {
    let doc = make_doc(vec![make_flow_page(vec![Block::Paragraph(Paragraph {
        style: ParagraphStyle::default(),
        runs: vec![
            Run {
                text: "Some text".to_string(),
                style: TextStyle::default(),
                href: None,
                footnote: None,
                inline_box: None,
            },
            Run {
                text: String::new(),
                style: TextStyle::default(),
                href: None,
                footnote: Some(Box::new(note_of("This is a footnote."))),
                inline_box: None,
            },
        ],
    })])]);

    let output = generate_typst(&doc).unwrap();
    assert!(output.source.contains("#footnote[#[This is a footnote.]"));
}

#[test]
fn test_footnote_with_special_chars() {
    let doc = make_doc(vec![make_flow_page(vec![Block::Paragraph(Paragraph {
        style: ParagraphStyle::default(),
        runs: vec![Run {
            text: String::new(),
            style: TextStyle::default(),
            href: None,
            footnote: Some(Box::new(note_of("Note with #special *chars*"))),
            inline_box: None,
        }],
    })])]);

    let output = generate_typst(&doc).unwrap();
    assert!(
        output
            .source
            .contains(r"#footnote[#[Note with \#special \*chars\*]")
    );
}

#[test]
fn a_document_without_notes_has_no_rules_for_their_marks() {
    let doc = make_doc(vec![make_flow_page(vec![make_paragraph(
        "Not a #footnote[1]",
    )])]);

    let output = generate_typst(&doc).unwrap();
    assert!(!output.source.contains("footnote.entry"));
}

#[test]
fn test_table_page_with_header() {
    let page = Page::Sheet(SheetPage {
        name: "Sheet1".to_string(),
        size: PageSize::default(),
        margins: Margins::default(),
        table: make_simple_table(vec![vec!["A"]]),
        header: Some(HeaderFooter {
            shapes: Vec::new(),
            distance_from_edge: None,
            sheet_print_scale: None,
            paragraphs: vec![HeaderFooterParagraph {
                style: ParagraphStyle {
                    alignment: Some(Alignment::Center),
                    ..ParagraphStyle::default()
                },
                elements: vec![HFInline::Run(Run {
                    text: "My Header".to_string(),
                    style: TextStyle::default(),
                    href: None,
                    footnote: None,
                    inline_box: None,
                })],
                border: None,
                border_space: None,
                sheet_section_is_rich: false,
                frame: None,
            }],
            ..HeaderFooter::default()
        }),
        footer: None,
        charts: vec![],
        images: Vec::new(),
        text_boxes: Vec::new(),
        shapes: Vec::new(),
        paper_map: None,
    });
    let doc = make_doc(vec![page]);
    let output = generate_typst(&doc).unwrap();
    assert!(output.source.contains("header: ["));
    assert!(output.source.contains("My Header"));
}

#[test]
fn test_table_page_with_page_number_footer() {
    let page = Page::Sheet(SheetPage {
        name: "Sheet1".to_string(),
        size: PageSize::default(),
        margins: Margins::default(),
        table: make_simple_table(vec![vec!["A"]]),
        header: None,
        footer: Some(HeaderFooter {
            shapes: Vec::new(),
            distance_from_edge: None,
            sheet_print_scale: None,
            paragraphs: vec![HeaderFooterParagraph {
                style: ParagraphStyle {
                    alignment: Some(Alignment::Center),
                    ..ParagraphStyle::default()
                },
                elements: vec![
                    HFInline::Run(Run {
                        text: "Page ".to_string(),
                        style: TextStyle::default(),
                        href: None,
                        footnote: None,
                        inline_box: None,
                    }),
                    HFInline::PageNumber(TextStyle::default()),
                    HFInline::Run(Run {
                        text: " of ".to_string(),
                        style: TextStyle::default(),
                        href: None,
                        footnote: None,
                        inline_box: None,
                    }),
                    HFInline::TotalPages(TextStyle::default()),
                ],
                border: None,
                border_space: None,
                sheet_section_is_rich: false,
                frame: None,
            }],
            ..HeaderFooter::default()
        }),
        charts: vec![],
        images: Vec::new(),
        text_boxes: Vec::new(),
        shapes: Vec::new(),
        paper_map: None,
    });
    let doc = make_doc(vec![page]);
    let output = generate_typst(&doc).unwrap();
    assert!(output.source.contains("footer: context ["));
    assert!(
        output
            .source
            .contains(r#"#context counter(page).display("1")"#)
    );
    assert!(
        output
            .source
            .contains("#context counter(page).final().first()")
    );
}

/// A sheet page carrying a footer seat, for the seating tests below.
///
/// `footer_margin_pt` is `<pageMargins>/@footer` in paper points, as the
/// parser carries it; the footer is one plain 8pt run.
#[cfg(not(target_arch = "wasm32"))]
fn sheet_page_with_seated_footer(footer_margin_pt: Option<f64>, family: Option<&str>) -> Page {
    sheet_page_with_footer_sections(
        PageSize::default(),
        54.0,
        footer_margin_pt,
        None,
        vec![(
            Alignment::Left,
            false,
            vec![hf_run("Sensitivity: Internal", family, 8.0)],
        )],
    )
}

/// One footer run of `family` at `size_pt`.
#[cfg(not(target_arch = "wasm32"))]
fn hf_run(text: &str, family: Option<&str>, size_pt: f64) -> Run {
    Run {
        text: text.to_string(),
        style: TextStyle {
            font_family: family.map(str::to_string),
            font_size: Some(size_pt),
            ..TextStyle::default()
        },
        href: None,
        footnote: None,
        inline_box: None,
    }
}

/// A sheet page whose footer has one paragraph per `(alignment, is_rich,
/// runs)` section, seated on `footer_margin_pt` with the given fit scale.
#[cfg(not(target_arch = "wasm32"))]
fn sheet_page_with_footer_sections(
    size: PageSize,
    bottom_margin_pt: f64,
    footer_margin_pt: Option<f64>,
    sheet_print_scale: Option<f64>,
    sections: Vec<(Alignment, bool, Vec<Run>)>,
) -> Page {
    Page::Sheet(SheetPage {
        name: "Sheet1".to_string(),
        size,
        margins: Margins {
            top: 54.0,
            bottom: bottom_margin_pt,
            left: 50.0,
            right: 50.0,
        },
        table: make_simple_table(vec![vec!["A"]]),
        header: None,
        footer: Some(HeaderFooter {
            shapes: Vec::new(),
            distance_from_edge: footer_margin_pt,
            sheet_print_scale,
            paragraphs: sections
                .into_iter()
                .map(
                    |(alignment, sheet_section_is_rich, runs)| HeaderFooterParagraph {
                        style: ParagraphStyle {
                            alignment: Some(alignment),
                            ..ParagraphStyle::default()
                        },
                        elements: runs.into_iter().map(HFInline::Run).collect(),
                        border: None,
                        border_space: None,
                        frame: None,
                        sheet_section_is_rich,
                    },
                )
                .collect(),
            ..HeaderFooter::default()
        }),
        charts: vec![],
        images: Vec::new(),
        text_boxes: Vec::new(),
        shapes: Vec::new(),
        paper_map: None,
    })
}

/// Each worksheet section can use the page width, even with all three present.
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn sheet_header_footer_sections_preserve_page_width_and_explicit_breaks() {
    for is_header in [false, true] {
        for has_break in [false, true] {
            let text = if has_break {
                "Generated by Example Reporting System\nSecond line"
            } else {
                "Generated by Example Reporting System"
            };
            for alignment in [Alignment::Left, Alignment::Center, Alignment::Right] {
                let sections = [Alignment::Left, Alignment::Center, Alignment::Right]
                    .into_iter()
                    .map(|slot| {
                        let text = if slot == alignment { text } else { "Label" };
                        (slot, false, vec![hf_run(text, Some("Arial"), 11.0)])
                    })
                    .collect();
                let mut page = sheet_page_with_footer_sections(
                    PageSize {
                        width: 612.0,
                        height: 792.0,
                    },
                    54.0,
                    Some(21.6),
                    None,
                    sections,
                );
                if is_header {
                    let Page::Sheet(sheet) = &mut page else {
                        unreachable!()
                    };
                    sheet.header = sheet.footer.take();
                }
                let source = generate_typst(&make_doc(vec![page])).unwrap().source;
                let mut single_page = sheet_page_with_footer_sections(
                    PageSize {
                        width: 612.0,
                        height: 792.0,
                    },
                    54.0,
                    Some(21.6),
                    None,
                    vec![(alignment, false, vec![hf_run(text, Some("Arial"), 11.0)])],
                );
                if is_header {
                    let Page::Sheet(sheet) = &mut single_page else {
                        unreachable!()
                    };
                    sheet.header = sheet.footer.take();
                }
                let single_source = generate_typst(&make_doc(vec![single_page])).unwrap().source;
                let single_runs =
                    crate::render::pdf::compiled_text_runs(&single_source, 0).unwrap();
                let all_runs = crate::render::pdf::compiled_text_runs(&source, 0).unwrap();
                let single = single_runs
                    .iter()
                    .find(|run| run.text.contains("Generated"))
                    .unwrap();
                let shared = all_runs
                    .iter()
                    .find(|run| run.text.contains("Generated"))
                    .unwrap();
                assert!(
                    (single.left_pt - shared.left_pt).abs() < 0.01,
                    "{alignment:?} section horizontal anchor changed: {single:?} vs {shared:?}"
                );
                assert!(
                    (single.baseline_pt - shared.baseline_pt).abs() < 0.01,
                    "{alignment:?} section baseline changed: {single:?} vs {shared:?}"
                );
                if has_break {
                    let second = compiled_baseline_of(&source, "Second");
                    let single_second = compiled_baseline_of(&single_source, "Second");
                    assert!((second - single_second).abs() < 0.01);
                    assert!(
                        second > shared.baseline_pt + 5.0,
                        "explicit break must remain"
                    );
                }
                let first = compiled_baseline_of(&source, "Generated");
                let last = compiled_baseline_of(&source, "System");
                assert!(
                    (first - last).abs() < 0.01,
                    "{alignment:?} section must stay on one line: {first} vs {last}"
                );
            }
        }
    }
}

#[cfg(not(target_arch = "wasm32"))]
#[test]
fn multiline_sheet_header_uses_native_line_advance() {
    for (family, size, advance) in [
        ("Arial", 8.0, 11.0),
        ("Arial", 11.0, 14.0),
        ("Arial", 12.0, 15.0),
        ("Arial", 14.0, 17.0),
        ("Arial", 24.0, 29.0),
        ("Calibri", 11.0, 14.0),
        ("Aptos", 11.0, 14.0),
        ("Times New Roman", 11.0, 14.0),
        ("Malgun Gothic", 11.0, 17.0),
    ] {
        for line_count in [2, 3] {
            let mut page = sheet_page_with_footer_sections(
                PageSize {
                    width: 612.0,
                    height: 792.0,
                },
                72.0,
                Some(21.6),
                None,
                ["First header", "Second header", "Third header"]
                    .into_iter()
                    .take(line_count)
                    .map(|label| {
                        (
                            Alignment::Center,
                            true,
                            vec![hf_run(label, Some(family), size)],
                        )
                    })
                    .collect(),
            );
            let Page::Sheet(sheet) = &mut page else {
                unreachable!()
            };
            sheet.header = sheet.footer.take();
            let source = generate_typst(&make_doc(vec![page])).unwrap().source;
            let baselines: Vec<f64> = ["First", "Second", "Third"]
                .into_iter()
                .take(line_count)
                .map(|label| compiled_baseline_of(&source, label))
                .collect();
            for pair in baselines.windows(2) {
                assert!(
                    (pair[1] - pair[0] - advance).abs() < 0.01,
                    "{line_count}-line {family} {size}pt header: native advance {advance}pt, got {}",
                    pair[1] - pair[0],
                );
            }
        }
    }
}

#[cfg(not(target_arch = "wasm32"))]
#[test]
fn multiline_sheet_header_sections_keep_independent_first_lines() {
    for unequal_counts in [false, true] {
        let specifications = if unequal_counts {
            [
                (Alignment::Left, "Left", 11.0, 1),
                (Alignment::Center, "Center", 11.0, 3),
                (Alignment::Right, "Right", 11.0, 2),
            ]
        } else {
            [
                (Alignment::Left, "Left", 8.0, 2),
                (Alignment::Center, "Center", 24.0, 2),
                (Alignment::Right, "Right", 11.0, 2),
            ]
        };
        let mut page = sheet_page_with_footer_sections(
            PageSize {
                width: 612.0,
                height: 792.0,
            },
            72.0,
            Some(21.6),
            None,
            specifications
                .into_iter()
                .flat_map(|(alignment, label, size, count)| {
                    (0..count).map(move |index| {
                        (
                            alignment,
                            true,
                            vec![hf_run(
                                &format!("{label} line {index}"),
                                Some("Arial"),
                                size,
                            )],
                        )
                    })
                })
                .collect(),
        );
        let Page::Sheet(sheet) = &mut page else {
            unreachable!()
        };
        sheet.header = sheet.footer.take();
        let source = generate_typst(&make_doc(vec![page])).unwrap().source;
        let left = compiled_baseline_of(&source, "Left line 0");
        let center = compiled_baseline_of(&source, "Center line 0");
        let right = compiled_baseline_of(&source, "Right line 0");
        let (center_delta, right_delta) = if unequal_counts {
            (-1.0, -1.0)
        } else {
            (15.0, 3.0)
        };
        assert!(
            (center - left - center_delta).abs() < 0.01,
            "first center/left baselines {center}/{left}, expected delta {center_delta}"
        );
        assert!(
            (right - left - right_delta).abs() < 0.01,
            "first right/left baselines {right}/{left}, expected delta {right_delta}"
        );
    }
}

/// Native Excel footer probes match its wrapped-cell line advances (#1729).
/// Specs and measurements: tests/visual_audits/issue-1729/probes/.
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn multiline_sheet_footer_uses_native_line_advance_and_keeps_last_seat() {
    for (family, size, advance) in [
        ("Arial", 8.0, 11.0),
        ("Arial", 11.0, 14.0),
        ("Arial", 12.0, 15.0),
        ("Arial", 14.0, 17.0),
        ("Arial", 24.0, 29.0),
        ("Aptos", 11.0, 14.0),
        ("Calibri", 11.0, 14.0),
        ("Malgun Gothic", 11.0, 17.0),
        ("Times New Roman", 11.0, 14.0),
    ] {
        let page = |labels: &[&str]| {
            sheet_page_with_footer_sections(
                PageSize {
                    width: 612.0,
                    height: 792.0,
                },
                72.0,
                Some(21.6),
                None,
                labels
                    .iter()
                    .map(|label| {
                        (
                            Alignment::Left,
                            true,
                            vec![hf_run(label, Some(family), size)],
                        )
                    })
                    .collect(),
            )
        };
        let single = generate_typst(&make_doc(vec![page(&["Last line"])]))
            .unwrap()
            .source;
        let multiple = generate_typst(&make_doc(vec![page(&["First line", "Last line"])]))
            .unwrap()
            .source;
        let first = compiled_baseline_of(&multiple, "First");
        let last = compiled_baseline_of(&multiple, "Last");
        assert!(
            (last - first - advance).abs() < 0.01,
            "{family} {size}pt: native advance {advance}, got {}",
            last - first
        );
        assert!(
            (last - compiled_baseline_of(&single, "Last")).abs() < 0.01,
            "{family} {size}pt: adding a line changed the last baseline"
        );
    }
}

#[cfg(not(target_arch = "wasm32"))]
#[test]
fn multiline_sheet_header_preserves_mixed_sizes_sections_and_fit_scale() {
    for (first_size, last_size, native_advance) in [
        (8.0, 11.0, 14.0),
        (24.0, 11.0, 17.0),
        (11.0, 8.0, 11.0),
        (11.0, 24.0, 26.0),
    ] {
        for scale in [1.0, 0.6, 0.8, 1.2] {
            let sections = [
                (Alignment::Left, "Left first", "Left last"),
                (Alignment::Center, "Center first", "Center last"),
                (Alignment::Right, "Right first", "Right last"),
            ];
            let paragraphs = sections
                .iter()
                .flat_map(|&(alignment, first, last)| {
                    [(first, first_size), (last, last_size)].map(|(label, size)| {
                        (
                            alignment,
                            true,
                            vec![hf_run(label, Some("Arial"), size * scale)],
                        )
                    })
                })
                .collect();
            let mut page = sheet_page_with_footer_sections(
                PageSize {
                    width: 612.0,
                    height: 792.0,
                },
                72.0,
                Some(21.6),
                Some(scale),
                paragraphs,
            );
            let Page::Sheet(sheet) = &mut page else {
                unreachable!()
            };
            sheet.header = sheet.footer.take();
            let source = generate_typst(&make_doc(vec![page])).unwrap().source;
            let runs = crate::render::pdf::compiled_text_runs(&source, 0).unwrap();
            for (_, first, last) in sections {
                let first_run = runs.iter().find(|run| run.text.contains(first)).unwrap();
                let last_run = runs.iter().find(|run| run.text.contains(last)).unwrap();
                let actual = last_run.baseline_pt - first_run.baseline_pt;
                assert!(
                    (actual - native_advance * scale).abs() < 0.02,
                    "{first_size}/{last_size} at {scale}: expected {}, got {actual}",
                    native_advance * scale
                );
            }
            let left = runs
                .iter()
                .find(|run| run.text.contains("Left last"))
                .unwrap();
            let center = runs
                .iter()
                .find(|run| run.text.contains("Center last"))
                .unwrap();
            let right = runs
                .iter()
                .find(|run| run.text.contains("Right last"))
                .unwrap();
            assert!(left.left_pt < center.left_pt && center.left_pt < right.left_pt);
        }
    }
}

#[cfg(not(target_arch = "wasm32"))]
#[test]
fn multiline_sheet_footer_preserves_mixed_sizes_sections_and_fit_scale() {
    for (first_size, last_size, native_advance) in [
        (8.0, 11.0, 14.0),
        (24.0, 11.0, 17.0),
        (11.0, 8.0, 11.0),
        (11.0, 24.0, 26.0),
    ] {
        for scale in [1.0, 0.78] {
            let sections = [
                (Alignment::Left, "Left first", "Left last"),
                (Alignment::Center, "Center first", "Center last"),
                (Alignment::Right, "Right first", "Right last"),
            ];
            let paragraphs = sections
                .iter()
                .flat_map(|&(alignment, first, last)| {
                    [(first, first_size), (last, last_size)].map(|(label, size)| {
                        (
                            alignment,
                            true,
                            vec![hf_run(label, Some("Arial"), size * scale)],
                        )
                    })
                })
                .collect();
            let page = sheet_page_with_footer_sections(
                PageSize {
                    width: 612.0,
                    height: 792.0,
                },
                72.0,
                Some(21.6),
                Some(scale),
                paragraphs,
            );
            let source = generate_typst(&make_doc(vec![page])).unwrap().source;
            let runs = crate::render::pdf::compiled_text_runs(&source, 0).unwrap();
            for (_, first, last) in sections {
                let first_run = runs.iter().find(|run| run.text.contains(first)).unwrap();
                let last_run = runs.iter().find(|run| run.text.contains(last)).unwrap();
                let actual = last_run.baseline_pt - first_run.baseline_pt;
                assert!(
                    (actual - native_advance * scale).abs() < 0.02,
                    "{first_size}/{last_size} at {scale}: expected {}, got {actual}",
                    native_advance * scale
                );
            }
            let left = runs
                .iter()
                .find(|run| run.text.contains("Left last"))
                .unwrap();
            let center = runs
                .iter()
                .find(|run| run.text.contains("Center last"))
                .unwrap();
            let right = runs
                .iter()
                .find(|run| run.text.contains("Right last"))
                .unwrap();
            assert!(left.left_pt < center.left_pt && center.left_pt < right.left_pt);
        }
    }
}

#[cfg(not(target_arch = "wasm32"))]
#[test]
fn multiline_sheet_footer_keeps_text_clear_of_inline_picture() {
    use crate::ir::{ImageData, ImageFormat};
    use crate::render::pdf::{PaintedKind, compiled_paint_sequence};
    let mut bitmap = std::io::Cursor::new(Vec::new());
    image::DynamicImage::new_rgb8(2, 2)
        .write_to(&mut bitmap, image::ImageFormat::Png)
        .unwrap();
    let mut page = sheet_page_with_footer_sections(
        PageSize {
            width: 612.0,
            height: 792.0,
        },
        100.0,
        Some(21.6),
        None,
        vec![
            (
                Alignment::Left,
                true,
                vec![hf_run("Prepared by Finance", Some("Arial"), 11.0)],
            ),
            (
                Alignment::Left,
                true,
                vec![hf_run("Approved", Some("Arial"), 11.0)],
            ),
        ],
    );
    let Page::Sheet(sheet) = &mut page else {
        unreachable!()
    };
    sheet.footer.as_mut().unwrap().paragraphs[1]
        .elements
        .push(HFInline::Image(ImageData {
            data: bitmap.into_inner(),
            format: ImageFormat::Png,
            width: Some(90.0),
            height: Some(40.0),
            rotation_deg: None,
            flip_h: false,
            flip_v: false,
            crop: None,
            stroke: None,
            alignment: None,
            stroke_outline: None,
            clip_shape: None,
            fill_rect: None,
            shadow: None,
            paragraph_spacing: None,
            paragraph_indent: None,
            description: Default::default(),
        }));
    let output = generate_typst(&make_doc(vec![page])).unwrap();
    let painted = compiled_paint_sequence(&output.source, &output.images, 0).unwrap();
    let picture = painted
        .iter()
        .find(|item| item.kind == PaintedKind::Image)
        .unwrap();
    for text in painted.iter().filter(|item| item.kind == PaintedKind::Text) {
        let overlaps = text.bounds.0 < picture.bounds.2
            && text.bounds.2 > picture.bounds.0
            && text.bounds.1 < picture.bounds.3
            && text.bounds.3 > picture.bounds.1;
        assert!(
            !overlaps,
            "footer text overlaps its picture: {text:?} / {picture:?}"
        );
    }
}

#[cfg(not(target_arch = "wasm32"))]
#[test]
fn multiline_sheet_header_counts_wrapped_lines_without_moving_first_line() {
    let long_line =
        "Prepared for the quarterly finance review and approved for internal distribution. "
            .repeat(2);
    for wraps_first in [true, false] {
        let labels = if wraps_first {
            [long_line.as_str(), "Footer second"]
        } else {
            ["Footer first", long_line.as_str()]
        };
        let mut page = sheet_page_with_footer_sections(
            PageSize {
                width: 612.0,
                height: 792.0,
            },
            72.0,
            Some(21.6),
            None,
            labels
                .iter()
                .map(|label| {
                    (
                        Alignment::Left,
                        true,
                        vec![hf_run(label, Some("Arial"), 11.0)],
                    )
                })
                .collect(),
        );
        let Page::Sheet(sheet) = &mut page else {
            unreachable!()
        };
        sheet.header = sheet.footer.take();
        let mut unwrapped = page.clone();
        let Page::Sheet(sheet) = &mut unwrapped else {
            unreachable!()
        };
        for paragraph in &mut sheet.header.as_mut().unwrap().paragraphs {
            paragraph.elements = vec![HFInline::Run(hf_run("Short header", Some("Arial"), 11.0))];
        }
        let unwrapped_source = generate_typst(&make_doc(vec![unwrapped])).unwrap().source;
        let expected_first = compiled_baseline_of(&unwrapped_source, "Short");
        let source = generate_typst(&make_doc(vec![page])).unwrap().source;
        let mut baselines: Vec<f64> = crate::render::pdf::compiled_text_runs(&source, 0)
            .unwrap()
            .iter()
            .filter(|run| run.text != "A")
            .map(|run| run.baseline_pt)
            .collect();
        baselines.sort_by(f64::total_cmp);
        baselines.dedup_by(|a, b| (*a - *b).abs() < 0.01);
        assert_eq!(baselines.len(), 3, "wrapped header lines: {baselines:?}");
        for (actual, expected) in
            baselines
                .iter()
                .zip([expected_first, expected_first + 14.0, expected_first + 28.0])
        {
            assert!(
                (actual - expected).abs() < 0.01,
                "native wrapped header baseline {expected}, got {baselines:?}; wraps_first={wraps_first}"
            );
        }
    }
}

#[cfg(not(target_arch = "wasm32"))]
#[test]
fn multiline_sheet_footer_counts_wrapped_lines_in_native_advance() {
    let long_line =
        "Prepared for the quarterly finance review and approved for internal distribution. "
            .repeat(2);
    for wraps_first in [true, false] {
        let labels = if wraps_first {
            [long_line.as_str(), "Footer second"]
        } else {
            ["Footer first", long_line.as_str()]
        };
        let page = sheet_page_with_footer_sections(
            PageSize {
                width: 612.0,
                height: 792.0,
            },
            72.0,
            Some(21.6),
            None,
            labels
                .iter()
                .map(|label| {
                    (
                        Alignment::Left,
                        true,
                        vec![hf_run(label, Some("Arial"), 11.0)],
                    )
                })
                .collect(),
        );
        let source = generate_typst(&make_doc(vec![page])).unwrap().source;
        let mut baselines: Vec<f64> = crate::render::pdf::compiled_text_runs(&source, 0)
            .unwrap()
            .iter()
            .filter(|run| run.baseline_pt > 700.0)
            .map(|run| run.baseline_pt)
            .collect();
        baselines.sort_by(f64::total_cmp);
        baselines.dedup_by(|a, b| (*a - *b).abs() < 0.01);
        assert_eq!(baselines.len(), 3, "wrapped footer lines: {baselines:?}");
        for (actual, expected) in baselines.iter().zip([740.0, 754.0, 768.0]) {
            assert!(
                (actual - expected).abs() < 0.01,
                "native wrapped footer baseline {expected}, got {baselines:?}; wraps_first={wraps_first}"
            );
        }
    }
}

/// The bare `hhea` descent of `family` at `size_pt`, in points.
#[cfg(not(target_arch = "wasm32"))]
fn hhea_descent_pt(family: &str, size_pt: f64) -> f64 {
    let (_, descent_em, _) = crate::render::pdf::font_line_metrics_em(family)
        .unwrap_or_else(|| panic!("{family} metrics should resolve on every runner"));
    descent_em * size_pt
}

/// Baseline of the compiled page's run whose text contains `needle`, in
/// points down from the page top.
#[cfg(not(target_arch = "wasm32"))]
fn compiled_baseline_of(source: &str, needle: &str) -> f64 {
    let runs = crate::render::pdf::compiled_text_runs(source, 0)
        .unwrap_or_else(|error| panic!("compile failed: {error}\n{source}"));
    runs.iter()
        .find(|run| run.text.contains(needle))
        .unwrap_or_else(|| panic!("no run containing {needle:?}: {runs:?}\n{source}"))
        .baseline_pt
}

/// Excel lays a fitted sheet's header/footer out in sheet coordinates and
/// scales that box onto the paper. At 0.82, the A3 probe's 50pt page margins
/// therefore become the outward-rounded box 49.2..1141.44pt (#1510).
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn a_fitted_sheet_footer_uses_its_scaled_horizontal_coordinate_box() {
    let mut page = sheet_page_with_seated_footer(Some(21.6), Some("Arial"));
    let Page::Sheet(sheet) = &mut page else {
        panic!("the fixture is a sheet page");
    };
    sheet.size = PageSize {
        width: 1191.0,
        height: 842.0,
    };
    sheet
        .footer
        .as_mut()
        .expect("the fixture has a footer")
        .sheet_print_scale = Some(0.82);

    let source = generate_typst(&make_doc(vec![page]))
        .expect("document should generate")
        .source;

    assert!(
        source.contains("#move(dx: -0.8pt)[#block(width: 1092.24pt)["),
        "the footer must use the scaled sheet-coordinate box: {source}"
    );
}

/// A seated sheet footer grows up from the page's bottom edge, not down from
/// the bottom margin (issue #1142).
///
/// Typst's default `footer-descent` is 30% of the bottom margin, so the band
/// moved with the body's own geometry: two pages of one workbook sharing
/// `<pageMargins bottom="0.75" footer="0.3"/>` put the same footer 5.21pt and
/// 7.13pt off the native export, and the gap differed between them. Pinning
/// the origin on the bottom margin line and spanning the remainder with a band
/// makes the seat depend on `@footer` alone.
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn a_seated_sheet_footer_spans_the_gap_to_its_own_margin() {
    let source = generate_typst(&make_doc(vec![sheet_page_with_seated_footer(
        Some(21.6),
        Some("Arial"),
    )]))
    .expect("document should generate")
    .source;

    assert!(
        source.contains("footer-descent: 0pt"),
        "the footer origin must sit on the bottom margin line: {source}"
    );
    assert!(
        source.contains("block(width: 100%, height: 31pt)"),
        "the band must span the 54pt bottom margin down to the 23pt band Excel \
         leaves above a 0.3in (21.6pt, floored to 21pt) footer margin: {source}"
    );
    assert!(
        source.contains("#place(bottom"),
        "the content must rest on the band's bottom: {source}"
    );
}

/// Triangulation: the band is measured, not a constant (issue #1142).
///
/// The 2pt is measured: on Excel-for-Mac exports of one-factor variants of
/// `tests/fixtures/xlsx/headerFooterTest.xlsx`, a 12pt Calibri footer over a
/// 0.5in footer margin puts its baseline 41pt above the page's bottom edge —
/// 36pt of margin, Calibri's 3.22pt `hhea` descent, and 2pt between them. The
/// same series holds at 6, 8, 14, 20, 40 and 80pt, and across Arial, Verdana,
/// Times New Roman and Aptos.
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn a_seated_sheet_footer_band_tracks_the_stated_seat() {
    let source = generate_typst(&make_doc(vec![sheet_page_with_seated_footer(
        Some(36.0),
        Some("Arial"),
    )]))
    .expect("document should generate")
    .source;

    assert!(
        source.contains("block(width: 100%, height: 16pt)"),
        "a 0.5in footer margin (36pt) plus the 2pt inset under a 54pt bottom \
         margin leaves a 16pt band: {source}"
    );
}

/// The band states where the footer's baseline lands, in points above the
/// band's bottom: the face's own `hhea` descent, rounded with the band to the
/// whole point Excel prints (issues #1142, #1552).
///
/// Arial, because every runner resolves it — through Liberation Sans where the
/// face itself is absent.
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn a_seated_sheet_footer_states_its_own_bottom_edge() {
    let descent_pt: f64 = hhea_descent_pt("Arial", 8.0);
    let expected_lift_pt: f64 = (23.0 + descent_pt).round() - 23.0;
    assert!(
        (1.0..2.5).contains(&descent_pt),
        "the test needs a descent that rounds visibly: Arial 8pt gives {descent_pt}pt"
    );

    let source = generate_typst(&make_doc(vec![sheet_page_with_seated_footer(
        Some(21.6),
        Some("Arial"),
    )]))
    .expect("document should generate")
    .source;

    assert!(
        !source.contains("bottom-edge: \"descender\"") && !source.contains("em)"),
        "the band must state the seat in points, not a normalised or em descent: {source}"
    );
    assert!(
        source.contains(&format!("bottom-edge: -{}pt", format_f64(expected_lift_pt))),
        "the baseline must sit round(23 + {descent_pt}) - 23 = {expected_lift_pt}pt above \
         the band: {source}"
    );
}

/// A footer with no seat keeps the old placement, so a `Page::Sheet` built
/// without one is untouched.
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn an_unseated_sheet_footer_keeps_the_default_descent() {
    let source = generate_typst(&make_doc(vec![sheet_page_with_seated_footer(None, None)]))
        .expect("document should generate")
        .source;

    assert!(
        !source.contains("footer-descent"),
        "an unseated footer must not pin the origin: {source}"
    );
}

/// Excel seats a printed footer line on a whole point: the band, plus the
/// deepest run's `hhea` descent, rounded (issue #1552).
///
/// Native Excel-for-Mac exports of `tests/fixtures/xlsx/issue_1181_fit_to_height.xlsx`
/// with its 8pt Aptos label reset to 10, 16, 20, 24 and 40pt seat the baseline
/// 25, 27, 28, 29 and 33pt above the paper, each `round(23 + descent) - 1`;
/// the one-point drop is the rich-text path below. The reported label — a
/// 1pt `#` in the Normal font ahead of the 8pt run — had taken the 1pt run's
/// face for the 8pt run's descent and landed at 24.78pt against Excel's 24.
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn a_mixed_size_sheet_footer_seats_its_deepest_run_on_a_whole_point() {
    const PAGE_HEIGHT_PT: f64 = 792.0;
    let page = sheet_page_with_footer_sections(
        PageSize {
            width: 612.0,
            height: PAGE_HEIGHT_PT,
        },
        54.0,
        Some(21.6),
        None,
        vec![(
            Alignment::Left,
            true,
            vec![
                hf_run("#", Some("Libertinus Serif"), 1.0),
                hf_run(" Sensitivity: Internal", Some("Arial"), 8.0),
            ],
        )],
    );
    let deepest_pt: f64 =
        hhea_descent_pt("Libertinus Serif", 1.0).max(hhea_descent_pt("Arial", 8.0));
    let expected_seat_pt: f64 = (23.0 + deepest_pt).round() - 1.0;

    let source = generate_typst(&make_doc(vec![page]))
        .expect("document should generate")
        .source;
    let baseline_pt: f64 = compiled_baseline_of(&source, "Sensitivity");

    assert!(
        (PAGE_HEIGHT_PT - baseline_pt - expected_seat_pt).abs() < 0.05,
        "the 8pt run must sit {expected_seat_pt}pt above the paper, got {:.3}pt\n{source}",
        PAGE_HEIGHT_PT - baseline_pt
    );
    assert!(
        (compiled_baseline_of(&source, "#") - baseline_pt).abs() < 0.01,
        "both runs share the line's baseline\n{source}"
    );
}

/// The deepest run decides the line, not the first one and not the largest
/// one: in native exports a 20pt `#` ahead of 8pt text seats on the 20pt
/// run's descent, and 13pt Aptos beside 15pt Arial on the 13pt Aptos's 3.66pt
/// rather than the larger run's 3.18pt, in either order (issue #1552).
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn the_deepest_sheet_footer_run_wins_in_either_order() {
    const PAGE_HEIGHT_PT: f64 = 792.0;
    let big = || hf_run("#", Some("Arial"), 20.0);
    let small = || hf_run(" Sensitivity: Internal", Some("Arial"), 8.0);
    let expected_seat_pt: f64 = (23.0 + hhea_descent_pt("Arial", 20.0)).round() - 1.0;

    for runs in [vec![big(), small()], vec![small(), big()]] {
        let page = sheet_page_with_footer_sections(
            PageSize {
                width: 612.0,
                height: PAGE_HEIGHT_PT,
            },
            54.0,
            Some(21.6),
            None,
            vec![(Alignment::Left, true, runs)],
        );
        let source = generate_typst(&make_doc(vec![page]))
            .expect("document should generate")
            .source;
        let seat_pt: f64 = PAGE_HEIGHT_PT - compiled_baseline_of(&source, "Sensitivity");
        assert!(
            (seat_pt - expected_seat_pt).abs() < 0.05,
            "the 20pt run's descent seats the line at {expected_seat_pt}pt whichever \
             side it is on, got {seat_pt:.3}pt\n{source}"
        );
    }
}

/// A section drawn as one uniform run sits one point higher than the same
/// text on the rich-text path, and the two paths are decided per section:
/// native Excel seats `&L_x000D_&1#&"Aptos"&8&K000000 Sensitivity: Internal&R&"Aptos"&8Page`
/// with the left label 24pt and the right one 25pt above the paper
/// (issue #1552).
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn a_plain_sheet_footer_section_sits_one_point_above_a_rich_one() {
    const PAGE_HEIGHT_PT: f64 = 792.0;
    let page = sheet_page_with_footer_sections(
        PageSize {
            width: 612.0,
            height: PAGE_HEIGHT_PT,
        },
        54.0,
        Some(21.6),
        None,
        vec![
            (
                Alignment::Left,
                true,
                vec![
                    hf_run("#", Some("Arial"), 1.0),
                    hf_run(" Sensitivity: Internal", Some("Arial"), 8.0),
                ],
            ),
            (
                Alignment::Right,
                false,
                vec![hf_run("Page", Some("Arial"), 8.0)],
            ),
        ],
    );
    let plain_seat_pt: f64 = (23.0 + hhea_descent_pt("Arial", 8.0)).round();

    let source = generate_typst(&make_doc(vec![page]))
        .expect("document should generate")
        .source;
    let rich_baseline_pt: f64 = compiled_baseline_of(&source, "Sensitivity");
    let plain_baseline_pt: f64 = compiled_baseline_of(&source, "Page");

    assert!(
        (PAGE_HEIGHT_PT - plain_baseline_pt - plain_seat_pt).abs() < 0.05,
        "the plain section sits on round(23 + descent) = {plain_seat_pt}pt, got {:.3}pt\n{source}",
        PAGE_HEIGHT_PT - plain_baseline_pt
    );
    assert!(
        (rich_baseline_pt - plain_baseline_pt - 1.0).abs() < 0.05,
        "the rich section sits exactly one point lower than the plain one, got {:.3}pt\n{source}",
        rich_baseline_pt - plain_baseline_pt
    );
}

/// A fitted sheet seats its footer in whole *sheet* points and scales the
/// result onto the paper: at 0.78 the A3 budget sheet's 0.3in margin floors
/// to 27 sheet points, and native exports of its 8, 16, 24 and 40pt labels
/// land at (30, 33, 35, 39) x 0.78pt above the paper — `round(29 + descent) - 1`
/// each, with a plain 8pt run at 31 x 0.78 (issue #1552).
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn a_fitted_sheet_footer_seat_is_a_whole_sheet_point_scaled_to_paper() {
    const PAGE_HEIGHT_PT: f64 = 1191.0;
    const SCALE: f64 = 0.78;
    for (is_rich, drop_pt) in [(true, 1.0), (false, 0.0)] {
        let page = sheet_page_with_footer_sections(
            PageSize {
                width: 842.0,
                height: PAGE_HEIGHT_PT,
            },
            54.0,
            Some(21.6),
            Some(SCALE),
            vec![(
                Alignment::Left,
                is_rich,
                // The parser has already multiplied the run's size by the scale.
                vec![hf_run(" Sensitivity: Internal", Some("Arial"), 8.0 * SCALE)],
            )],
        );
        let band_sheet_pt: f64 = (21.6 / SCALE).floor() + 2.0;
        let seat_sheet_pt: f64 = (band_sheet_pt + hhea_descent_pt("Arial", 8.0)).round() - drop_pt;
        let expected_seat_pt: f64 = seat_sheet_pt * SCALE;

        let source = generate_typst(&make_doc(vec![page]))
            .expect("document should generate")
            .source;
        let seat_pt: f64 = PAGE_HEIGHT_PT - compiled_baseline_of(&source, "Sensitivity");
        assert!(
            (seat_pt - expected_seat_pt).abs() < 0.05,
            "rich={is_rich}: the seat is {seat_sheet_pt} sheet points x {SCALE} = \
             {expected_seat_pt:.2}pt, got {seat_pt:.3}pt\n{source}"
        );
    }
}

/// Where the first run containing `needle` starts, in compiled page points.
#[cfg(not(target_arch = "wasm32"))]
fn compiled_left_of(source: &str, needle: &str) -> f64 {
    let runs = crate::render::pdf::compiled_text_runs(source, 0)
        .unwrap_or_else(|error| panic!("compile failed: {error}\n{source}"));
    runs.iter()
        .find(|run| run.text.contains(needle))
        .unwrap_or_else(|| panic!("no run containing {needle:?}: {runs:?}\n{source}"))
        .left_pt
}

/// One sheet header/footer section paragraph: `(alignment, is_rich, runs)`.
#[cfg(not(target_arch = "wasm32"))]
type HfSection = (Alignment, bool, Vec<Run>);

/// A Letter sheet page with a 50pt left margin whose header or footer carries
/// `sections`, at the given fit scale.
#[cfg(not(target_arch = "wasm32"))]
fn sheet_page_with_hf_sections(
    is_header: bool,
    sheet_print_scale: Option<f64>,
    sections: Vec<HfSection>,
) -> Page {
    let mut page = sheet_page_with_footer_sections(
        PageSize {
            width: 612.0,
            height: 792.0,
        },
        54.0,
        Some(21.6),
        sheet_print_scale,
        sections,
    );
    if is_header {
        let Page::Sheet(sheet) = &mut page else {
            unreachable!()
        };
        sheet.header = sheet.footer.take();
    }
    page
}

/// Excel starts a left section drawn as one uniform run one point right of
/// the floored left margin, and a rich-text section on the margin itself:
/// native exports put `&L&"Calibri,Regular"&K000000top left` and
/// `bottom left` at x 55 over a 54pt margin, and the budget workbook's
/// Sensitivity label at 51 as one run but 50 behind a `#` marker run or a
/// `_x000D_`, over a 50.4pt margin (issue #1728). The rule holds in a
/// header and a footer, alone, beside other single-line sections, and
/// beside a multi-line section.
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn a_plain_left_sheet_section_starts_one_point_right_of_the_margin() {
    const MARGIN_LEFT_PT: f64 = 50.0;
    let neighbours: [(&str, Vec<HfSection>); 3] = [
        ("alone", vec![]),
        (
            "beside single-line sections",
            vec![
                (
                    Alignment::Center,
                    false,
                    vec![hf_run("Middle", Some("Arial"), 11.0)],
                ),
                (
                    Alignment::Right,
                    false,
                    vec![hf_run("Corner", Some("Arial"), 11.0)],
                ),
            ],
        ),
        (
            "beside a multi-line section",
            vec![
                (
                    Alignment::Center,
                    true,
                    vec![hf_run("First line", Some("Arial"), 11.0)],
                ),
                (
                    Alignment::Center,
                    true,
                    vec![hf_run("Second line", Some("Arial"), 11.0)],
                ),
            ],
        ),
    ];
    for is_header in [false, true] {
        for (layout, others) in &neighbours {
            for (is_rich, expected_left_pt) in
                [(false, MARGIN_LEFT_PT + 1.0), (true, MARGIN_LEFT_PT)]
            {
                let mut sections = vec![(
                    Alignment::Left,
                    is_rich,
                    vec![hf_run("Sensitivity: Internal", Some("Arial"), 8.0)],
                )];
                sections.extend(others.iter().cloned());
                let source = generate_typst(&make_doc(vec![sheet_page_with_hf_sections(
                    is_header, None, sections,
                )]))
                .expect("document should generate")
                .source;
                let left_pt: f64 = compiled_left_of(&source, "Sensitivity");
                assert!(
                    (left_pt - expected_left_pt).abs() < 0.01,
                    "header={is_header}, {layout}, rich={is_rich}: the left section starts \
                     at {expected_left_pt}pt, got {left_pt:.3}pt\n{source}"
                );
            }
        }
    }
}

/// The one point is the left section's alone: centred and right-aligned
/// sections keep their anchors whichever path draws them (issue #1728).
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn centred_and_right_sheet_sections_do_not_take_the_plain_left_point() {
    for is_header in [false, true] {
        let starts = |is_rich: bool| -> (f64, f64) {
            let sections = vec![
                (
                    Alignment::Left,
                    is_rich,
                    vec![hf_run("West", Some("Arial"), 11.0)],
                ),
                (
                    Alignment::Center,
                    is_rich,
                    vec![hf_run("Middle", Some("Arial"), 11.0)],
                ),
                (
                    Alignment::Right,
                    is_rich,
                    vec![hf_run("Corner", Some("Arial"), 11.0)],
                ),
            ];
            let source = generate_typst(&make_doc(vec![sheet_page_with_hf_sections(
                is_header, None, sections,
            )]))
            .expect("document should generate")
            .source;
            (
                compiled_left_of(&source, "Middle"),
                compiled_left_of(&source, "Corner"),
            )
        };
        let (plain_centre_pt, plain_right_pt) = starts(false);
        let (rich_centre_pt, rich_right_pt) = starts(true);
        assert!(
            (plain_centre_pt - rich_centre_pt).abs() < 0.01,
            "header={is_header}: the centre section moved, {plain_centre_pt:.3} vs {rich_centre_pt:.3}"
        );
        assert!(
            (plain_right_pt - rich_right_pt).abs() < 0.01,
            "header={is_header}: the right section moved, {plain_right_pt:.3} vs {rich_right_pt:.3}"
        );
    }
}

/// A fitted sheet lays its header/footer out in sheet points, so the plain
/// left section's point is one sheet point scaled onto the paper: 0.78pt at
/// 0.78 (issue #1728). Archived native footer probes confirm this scaled
/// inset; header and footer share the same section coordinate model.
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn a_fitted_plain_left_sheet_section_starts_one_sheet_point_right() {
    const SCALE: f64 = 0.78;
    for is_header in [false, true] {
        let start = |is_rich: bool| -> f64 {
            let sections = vec![(
                Alignment::Left,
                is_rich,
                vec![hf_run("Sensitivity: Internal", Some("Arial"), 8.0 * SCALE)],
            )];
            let source = generate_typst(&make_doc(vec![sheet_page_with_hf_sections(
                is_header,
                Some(SCALE),
                sections,
            )]))
            .expect("document should generate")
            .source;
            compiled_left_of(&source, "Sensitivity")
        };
        let rich_left_pt: f64 = start(true);
        let plain_left_pt: f64 = start(false);
        assert!(
            (rich_left_pt - (50.0 / SCALE).floor() * SCALE).abs() < 0.01,
            "header={is_header}: the rich section starts on the scaled box edge, got {rich_left_pt:.3}"
        );
        assert!(
            (plain_left_pt - rich_left_pt - SCALE).abs() < 0.01,
            "header={is_header}: the plain section starts one sheet point ({SCALE}pt) right, \
             got {:.3}pt",
            plain_left_pt - rich_left_pt
        );
    }
}

#[test]
fn test_table_page_no_header_footer() {
    let page = Page::Sheet(SheetPage {
        name: "Sheet1".to_string(),
        size: PageSize::default(),
        margins: Margins::default(),
        table: make_simple_table(vec![vec!["A"]]),
        header: None,
        footer: None,
        charts: vec![],
        images: Vec::new(),
        text_boxes: Vec::new(),
        shapes: Vec::new(),
        paper_map: None,
    });
    let doc = make_doc(vec![page]);
    let output = generate_typst(&doc).unwrap();
    assert!(!output.source.contains("header:"));
    assert!(!output.source.contains("footer:"));
}

/// The single-series `Sales` bar chart the anchored-chart render tests float
/// over a small grid.
fn sales_bar_chart() -> crate::ir::Chart {
    use crate::ir::{Chart, ChartGrouping, ChartSeries, ChartType, DataLabels, LegendPosition};

    Chart {
        chart_type: ChartType::Bar,
        hole_size_percent: None,
        first_slice_angle_deg: None,
        title: Some("Sales".to_string()),
        categories: vec!["Q1".to_string(), "Q2".to_string()],
        series: vec![ChartSeries {
            name: Some("Revenue".to_string()),
            values: vec![100.0, 200.0],
            fill: None,
            fill_mode: crate::ir::ChartFillMode::Automatic,
            point_fill_modes: Vec::new(),
            point_fills: Vec::new(),
            data_labels: DataLabels::default(),
            number_format: None,
            plot_type: None,
            value_axis: crate::ir::ChartValueAxisRole::Primary,
            marker_symbol: None,
            marker_style: Default::default(),
            line_width_pt: None,
            line_geometry: Default::default(),
        }],
        grouping: ChartGrouping::Clustered,
        legend_position: LegendPosition::Right,
        has_legend: true,
        category_axis_title: None,
        value_axis_title: None,
        category_axis_major_tick_mark: AxisTickMark::Outside,
        value_axis_major_tick_mark: AxisTickMark::Outside,
        category_axis_deleted: false,
        category_axis_line: crate::ir::ChartLine::Automatic,
        value_axis_line: crate::ir::ChartLine::Automatic,
        value_axis_major_unit: None,
        value_axis_min: None,
        value_axis_max: None,
        major_gridline_line: crate::ir::ChartLine::Automatic,
        value_axis_deleted: false,
        bar_band_layout: BarBandLayout::default(),
        theme_accent_colors: Vec::new(),
        chart_area_fill: crate::ir::ChartAreaFill::Unspecified,
        chart_area_outline: ChartAreaOutline::Default,
        host: crate::ir::ChartHost::default(),
        text_font_family: None,
        text_style: crate::ir::ChartTextStyle::default(),
        title_text_style: crate::ir::ChartTextStyle::default(),
        legend_text_style: crate::ir::ChartTextStyle::default(),
        category_axis_text_font_family: None,
        value_axis_text_font_family: None,
        category_axis_text_style: crate::ir::ChartTextStyle::default(),
        value_axis_text_style: crate::ir::ChartTextStyle::default(),
        category_axis_number_format: None,
        value_axis_number_format: None,
        secondary_value_axis: None,
        auto_title_deleted: false,
        has_automatic_title: false,
        title_layout: None,
        plot_area_layout: None,
        user_shapes: Vec::new(),
        description: Default::default(),
    }
}

#[test]
fn test_table_page_with_anchored_chart_overlays_the_grid() {
    let chart = sales_bar_chart();

    let page = Page::Sheet(SheetPage {
        name: "Sheet1".to_string(),
        size: PageSize::default(),
        margins: Margins::default(),
        table: make_simple_table(vec![
            vec!["Row 1"],
            vec!["Row 2"],
            vec!["Row 3"],
            vec!["Row 4"],
            vec!["Row 5"],
        ]),
        header: None,
        footer: None,
        charts: vec![crate::ir::SheetChart {
            anchor_row: 3,
            placement: Some(crate::ir::SheetChartPlacement {
                x_offset_pt: 40.0,
                y_offset_pt: 60.0,
                width: 200.0,
                height: 120.0,
                print_scale: 1.0,
                clip_window: None,
            }),
            chart,
        }],
        images: Vec::new(),
        text_boxes: Vec::new(),
        shapes: Vec::new(),
        paper_map: None,
    });

    let doc = make_doc(vec![page]);
    let output = generate_typst(&doc).unwrap();
    let src = &output.source;

    // Excel floats an anchored chart over the cells, so the grid keeps every
    // row in one table instead of being cut into segments around it (#982).
    assert_eq!(src.matches("#table(").count(), 1);
    // The anchor's offsets are the sheet content origin's, and the drawing
    // layer measures from the page corner, so each carries its margin.
    let margin: f64 = crate::defaults::DEFAULT_MARGIN_PT;
    let placement: String = format!(
        "#place(top + left, dy: {}pt)[#place(top + left, dx: {}pt)[",
        margin + 60.0,
        margin + 40.0
    );
    let overlay: usize = src
        .find(&placement)
        .unwrap_or_else(|| panic!("the chart is placed at its anchor's offsets: {src}"));
    // The drawings float in the page foreground, which paints above the whole
    // body however early in the source it is declared (issue #1168).
    let foreground: usize = src
        .find(", foreground: ")
        .expect("the drawing layer is the sheet's page foreground");
    let chart_pos: usize = src.find("Sales").expect("the chart's title");
    let table_pos: usize = src.find("#table(").expect("the sheet grid");
    assert!(
        foreground < overlay && overlay < chart_pos && chart_pos < table_pos,
        "the chart is drawn in the page foreground the grid follows"
    );
    // The anchor sizes the chart, the way a slide's graphicFrame extent does:
    // its title band and plot box together fill the anchored 200x120pt.
    assert!(
        src.contains("#block(width: 200pt, height: 19pt")
            && src.contains("#box(width: 200pt, height: 101pt"),
        "the chart is laid out at the anchor's size"
    );
}

#[test]
fn test_a_chart_continued_onto_a_page_column_is_clipped_to_its_window() {
    // Width pagination handed this page the second tile of a chart that
    // crosses the boundary: shifted 100pt left of the tile's content edge
    // and clipped to the tile's 300pt window (issue #1598).
    let page = Page::Sheet(SheetPage {
        name: "Sheet1".to_string(),
        size: PageSize {
            width: 500.0,
            height: 800.0,
        },
        margins: Margins::default(),
        table: make_simple_table(vec![vec!["Row 1"], vec!["Row 2"]]),
        header: None,
        footer: None,
        charts: vec![crate::ir::SheetChart {
            anchor_row: 1,
            placement: Some(crate::ir::SheetChartPlacement {
                x_offset_pt: -100.0,
                y_offset_pt: 60.0,
                width: 200.0,
                height: 120.0,
                print_scale: 1.0,
                clip_window: Some(crate::ir::SheetClipWindow {
                    left_pt: 0.0,
                    width_pt: 300.0,
                }),
            }),
            chart: sales_bar_chart(),
        }],
        images: Vec::new(),
        text_boxes: Vec::new(),
        shapes: Vec::new(),
        paper_map: None,
    });

    let output = generate_typst(&make_doc(vec![page])).unwrap();
    let src = &output.source;
    let margin: f64 = crate::defaults::DEFAULT_MARGIN_PT;
    // The clip box stands at the window's page position and reaches the page
    // bottom, so only the horizontal edges bound the chart; the chart itself
    // is placed inside it at its negative offset.
    let clipped: String = format!(
        "#place(top + left, dy: {}pt)[#place(top + left, dx: {}pt)[#box(width: 300pt, height: 800pt, clip: true)[#place(top + left, dx: -100pt)[",
        margin + 60.0,
        margin
    );
    assert!(
        src.contains(&clipped),
        "the continued chart is clipped to its page-column window: {src}"
    );
    assert!(
        src.contains("#block(width: 200pt, height: 19pt")
            && src.contains("#box(width: 200pt, height: 101pt"),
        "the clipped chart is still laid out at its anchor's full size"
    );
}

#[test]
fn test_a_chart_continued_after_repeated_title_columns_starts_its_window_there() {
    let page = Page::Sheet(SheetPage {
        name: "Sheet1".to_string(),
        size: PageSize {
            width: 500.0,
            height: 800.0,
        },
        margins: Margins::default(),
        table: make_simple_table(vec![vec!["Row 1"], vec!["Row 2"]]),
        header: None,
        footer: None,
        charts: vec![crate::ir::SheetChart {
            anchor_row: 1,
            placement: Some(crate::ir::SheetChartPlacement {
                x_offset_pt: 40.0,
                y_offset_pt: 60.0,
                width: 200.0,
                height: 120.0,
                print_scale: 1.0,
                clip_window: Some(crate::ir::SheetClipWindow {
                    left_pt: 80.0,
                    width_pt: 300.0,
                }),
            }),
            chart: sales_bar_chart(),
        }],
        images: Vec::new(),
        text_boxes: Vec::new(),
        shapes: Vec::new(),
        paper_map: None,
    });

    let output = generate_typst(&make_doc(vec![page])).unwrap();
    let src = &output.source;
    let margin: f64 = crate::defaults::DEFAULT_MARGIN_PT;
    // The window begins after the 80pt of repeated titles, and the chart's
    // offset is measured from that edge, so the inner place is 40pt in.
    let clipped: String = format!(
        "#place(top + left, dx: {}pt)[#box(width: 300pt, height: 800pt, clip: true)[#place(top + left, dx: -40pt)[",
        margin + 80.0
    );
    assert!(
        src.contains(&clipped),
        "the window starts after the repeated title columns: {src}"
    );
}

/// A 500x800pt sheet page carrying `sales_bar_chart` 400pt wide at
/// `x_offset_pt`, printed at `print_scale`, optionally clipped to `window`.
#[cfg(not(target_arch = "wasm32"))]
fn sheet_page_with_wide_chart(
    x_offset_pt: f64,
    print_scale: f64,
    window: Option<crate::ir::SheetClipWindow>,
) -> Page {
    Page::Sheet(SheetPage {
        name: "Sheet1".to_string(),
        size: PageSize {
            width: 500.0,
            height: 800.0,
        },
        margins: Margins::default(),
        table: make_simple_table(vec![vec!["Row 1"], vec!["Row 2"]]),
        header: None,
        footer: None,
        charts: vec![crate::ir::SheetChart {
            anchor_row: 1,
            placement: Some(crate::ir::SheetChartPlacement {
                x_offset_pt,
                y_offset_pt: 60.0,
                width: 400.0,
                height: 240.0,
                print_scale,
                clip_window: window,
            }),
            chart: sales_bar_chart(),
        }],
        images: Vec::new(),
        text_boxes: Vec::new(),
        shapes: Vec::new(),
        paper_map: None,
    })
}

/// The chart's text runs, as `(text, page-space ink extent)`, in layout order.
/// The grid's own `Row` cells are left out.
#[cfg(not(target_arch = "wasm32"))]
fn chart_text_runs(page: Page) -> Vec<(String, (f64, f64))> {
    let output = generate_typst(&make_doc(vec![page])).unwrap();
    crate::render::pdf::compiled_text_runs(&output.source, 0)
        .unwrap()
        .into_iter()
        .filter(|run| !run.text.starts_with("Row"))
        .filter_map(|run| Some((run.text, run.ink_x_extent_pt?)))
        .collect()
}

/// Native Excel writes a tile only the chart glyphs that tile shows; the
/// clip hid the rest but left them selectable and searchable on the tile
/// they do not belong to (issue #1736). Whatever the chart's position, the
/// clipped tile keeps exactly the runs whose ink reaches into its window.
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn test_a_chart_clipped_to_a_page_column_keeps_only_text_inked_inside_the_window() {
    let margin: f64 = crate::defaults::DEFAULT_MARGIN_PT;
    let window = crate::ir::SheetClipWindow {
        left_pt: 0.0,
        width_pt: 300.0,
    };
    let (window_left, window_right): (f64, f64) = (margin, margin + 300.0);
    // The second tile of a continued chart, its left part cut away; and the
    // first tile of a crossing chart, its right part cut away; each at full
    // size and fitted.
    for (x_offset_pt, print_scale) in [(-150.0, 1.0), (150.0, 1.0), (-150.0, 0.82), (150.0, 0.82)] {
        // The unclipped chart at the same offset is the full set of runs the
        // window chooses from: the window's edges are the page's, so the
        // clip moves nothing it keeps.
        let unclipped = chart_text_runs(sheet_page_with_wide_chart(x_offset_pt, print_scale, None));
        let expected: Vec<&(String, (f64, f64))> = unclipped
            .iter()
            .filter(|(_, (left, right))| *right > window_left && *left < window_right)
            .collect();
        assert!(
            expected.len() < unclipped.len() && !expected.is_empty(),
            "the window at offset {x_offset_pt}, scale {print_scale} cuts the chart's text: {unclipped:?}"
        );
        let clipped = chart_text_runs(sheet_page_with_wide_chart(
            x_offset_pt,
            print_scale,
            Some(window),
        ));
        let clipped_texts: Vec<&str> = clipped.iter().map(|(text, _)| text.as_str()).collect();
        let expected_texts: Vec<&str> = expected.iter().map(|(text, _)| text.as_str()).collect();
        assert_eq!(
            clipped_texts, expected_texts,
            "offset {x_offset_pt}, scale {print_scale}: only the runs inked inside the window are kept"
        );
    }
}

/// Each inner label has its own clip, and the outer box can hide it again.
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn fixed_text_box_honors_both_edges_in_nested_boxes() {
    let source = format!(
        r#"#box(width: 200pt, height: 80pt, clip: true)[
            #place(top + left, dy: 10pt)[
                #box(width: 100pt, height: 25pt, clip: true)[
                    #place(top + left)[Visible]
                    #place(top + left, dy: 35pt)[Inner]
                ]<{label}>
            ]
            #place(top + left, dy: 100pt)[
                #box(width: 100pt, height: 25pt, clip: true)[Outer]<{label}>
            ]
        ]<{label}>"#,
        label = crate::render::clipped_text::WORD_TEXT_BOX_LABEL
    );
    let runs = crate::render::pdf::compiled_text_runs(&source, 0).unwrap();
    assert_eq!(
        runs.iter().map(|r| r.text.as_str()).collect::<Vec<_>>(),
        ["Visible"]
    );
}

/// Unmarked clips keep the text they hide.
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn test_an_unrelated_clipped_box_keeps_its_hidden_text() {
    let runs = crate::render::pdf::compiled_text_runs(
        "#box(width: 50pt, height: 20pt, clip: true)[#place(top + left, dx: 120pt)[Hidden]]",
        0,
    )
    .unwrap();
    assert!(
        runs.iter().any(|run| run.text == "Hidden"),
        "an unmarked clip leaves its text in the layer: {runs:?}"
    );
}

/// Excel scales a printed sheet whole, drawings included, so a fit-to-page
/// scale shrinks a chart's text, tick marks and legend along with its frame.
/// Shrinking the frame alone left the reported workbook's tick labels and
/// legend entries at the size the chart XML declares, about 22% larger than
/// Excel prints them (issue #1069).
#[test]
fn test_fitted_sheet_draws_the_whole_chart_shrunk() {
    let unscaled: String = sheet_source_with_chart_print_scale(1.0);
    let fitted: String = sheet_source_with_chart_print_scale(0.82);

    assert!(
        !unscaled.contains("#scale("),
        "a sheet printed at full size wraps the chart in no transform"
    );
    let wrapper: &str = "#scale(x: 82%, y: 82%, origin: top + left)[";
    let dx_pt: f64 = crate::defaults::DEFAULT_MARGIN_PT + 40.0;
    assert!(
        fitted.contains(&format!("#place(top + left, dx: {dx_pt}pt)[{wrapper}")),
        "the fitted sheet shrinks the drawing from the anchor's top-left corner"
    );
    // The chart still lays itself out at the anchor's full frame and its own
    // type sizes; the transform is what shrinks it, so the text, tick marks,
    // legend and plot all come down by the same factor.
    assert!(
        fitted.contains("#block(width: 200pt, height: 19pt")
            && fitted.contains("#box(width: 200pt, height: 101pt"),
        "the fitted chart is laid out at the anchor's full size"
    );
    assert_eq!(
        fitted.len(),
        unscaled.len() + wrapper.len() + "]".len(),
        "the transform and its closing bracket are the only difference"
    );
    // The transform is markup the layout engine has to accept: a source-only
    // assertion would pass on a `#scale` argument Typst rejects, and every
    // fitted sheet carrying a chart would fail to convert at all.
    crate::render::pdf::compile_to_pdf(&fitted, &[], None, &[], false, false)
        .expect("the fitted sheet compiles");
}

/// The sheet of [`test_table_page_with_anchored_chart_overlays_the_grid`],
/// printed at `print_scale`.
fn sheet_source_with_chart_print_scale(print_scale: f64) -> String {
    generate_typst(&make_doc(vec![Page::Sheet(
        sheet_page_with_chart_print_scale(print_scale),
    )]))
    .unwrap()
    .source
}

fn sheet_page_with_chart_print_scale(print_scale: f64) -> SheetPage {
    use crate::ir::{Chart, ChartGrouping, ChartSeries, ChartType, DataLabels, LegendPosition};

    let chart = Chart {
        chart_type: ChartType::Bar,
        hole_size_percent: None,
        first_slice_angle_deg: None,
        title: Some("Sales".to_string()),
        categories: vec!["Q1".to_string(), "Q2".to_string()],
        series: vec![ChartSeries {
            name: Some("Revenue".to_string()),
            values: vec![100.0, 200.0],
            fill: None,
            fill_mode: crate::ir::ChartFillMode::Automatic,
            point_fill_modes: Vec::new(),
            point_fills: Vec::new(),
            data_labels: DataLabels::default(),
            number_format: None,
            plot_type: None,
            value_axis: crate::ir::ChartValueAxisRole::Primary,
            marker_symbol: None,
            marker_style: Default::default(),
            line_width_pt: None,
            line_geometry: Default::default(),
        }],
        grouping: ChartGrouping::Clustered,
        legend_position: LegendPosition::Right,
        has_legend: true,
        category_axis_title: None,
        value_axis_title: None,
        category_axis_major_tick_mark: AxisTickMark::Outside,
        value_axis_major_tick_mark: AxisTickMark::Outside,
        category_axis_deleted: false,
        category_axis_line: crate::ir::ChartLine::Automatic,
        value_axis_line: crate::ir::ChartLine::Automatic,
        value_axis_major_unit: None,
        value_axis_min: None,
        value_axis_max: None,
        major_gridline_line: crate::ir::ChartLine::Automatic,
        value_axis_deleted: false,
        bar_band_layout: BarBandLayout::default(),
        theme_accent_colors: Vec::new(),
        chart_area_fill: crate::ir::ChartAreaFill::Unspecified,
        chart_area_outline: ChartAreaOutline::Default,
        host: crate::ir::ChartHost::default(),
        text_font_family: None,
        text_style: crate::ir::ChartTextStyle::default(),
        title_text_style: crate::ir::ChartTextStyle::default(),
        legend_text_style: crate::ir::ChartTextStyle::default(),
        category_axis_text_font_family: None,
        value_axis_text_font_family: None,
        category_axis_text_style: crate::ir::ChartTextStyle::default(),
        value_axis_text_style: crate::ir::ChartTextStyle::default(),
        category_axis_number_format: None,
        value_axis_number_format: None,
        secondary_value_axis: None,
        auto_title_deleted: false,
        has_automatic_title: false,
        title_layout: None,
        plot_area_layout: None,
        user_shapes: Vec::new(),
        description: Default::default(),
    };

    SheetPage {
        name: "Sheet1".to_string(),
        size: PageSize::default(),
        margins: Margins::default(),
        table: make_simple_table(vec![vec!["Row 1"], vec!["Row 2"]]),
        header: None,
        footer: None,
        charts: vec![crate::ir::SheetChart {
            anchor_row: 3,
            placement: Some(crate::ir::SheetChartPlacement {
                x_offset_pt: 40.0,
                y_offset_pt: 60.0,
                width: 200.0,
                height: 120.0,
                print_scale,
                clip_window: None,
            }),
            chart,
        }],
        images: Vec::new(),
        text_boxes: Vec::new(),
        shapes: Vec::new(),
        paper_map: None,
    }
}

#[test]
fn test_table_page_with_chart_at_end() {
    use crate::ir::{Chart, ChartGrouping, ChartSeries, ChartType, DataLabels, LegendPosition};

    let chart = Chart {
        chart_type: ChartType::Pie,
        hole_size_percent: None,
        first_slice_angle_deg: None,
        title: Some("Pie".to_string()),
        categories: vec!["A".to_string()],
        series: vec![ChartSeries {
            name: None,
            values: vec![100.0],
            fill: None,
            fill_mode: crate::ir::ChartFillMode::Automatic,
            point_fill_modes: Vec::new(),
            point_fills: Vec::new(),
            data_labels: DataLabels::default(),
            number_format: None,
            plot_type: None,
            value_axis: crate::ir::ChartValueAxisRole::Primary,
            marker_symbol: None,
            marker_style: Default::default(),
            line_width_pt: None,
            line_geometry: Default::default(),
        }],
        grouping: ChartGrouping::Clustered,
        legend_position: LegendPosition::Right,
        has_legend: true,
        category_axis_title: None,
        value_axis_title: None,
        category_axis_major_tick_mark: AxisTickMark::Outside,
        value_axis_major_tick_mark: AxisTickMark::Outside,
        category_axis_deleted: false,
        category_axis_line: crate::ir::ChartLine::Automatic,
        value_axis_line: crate::ir::ChartLine::Automatic,
        value_axis_major_unit: None,
        value_axis_min: None,
        value_axis_max: None,
        major_gridline_line: crate::ir::ChartLine::Automatic,
        value_axis_deleted: false,
        bar_band_layout: BarBandLayout::default(),
        theme_accent_colors: Vec::new(),
        chart_area_fill: crate::ir::ChartAreaFill::Unspecified,
        chart_area_outline: ChartAreaOutline::Default,
        host: crate::ir::ChartHost::default(),
        text_font_family: None,
        text_style: crate::ir::ChartTextStyle::default(),
        title_text_style: crate::ir::ChartTextStyle::default(),
        legend_text_style: crate::ir::ChartTextStyle::default(),
        category_axis_text_font_family: None,
        value_axis_text_font_family: None,
        category_axis_text_style: crate::ir::ChartTextStyle::default(),
        value_axis_text_style: crate::ir::ChartTextStyle::default(),
        category_axis_number_format: None,
        value_axis_number_format: None,
        secondary_value_axis: None,
        auto_title_deleted: false,
        has_automatic_title: false,
        title_layout: None,
        plot_area_layout: None,
        user_shapes: Vec::new(),
        description: Default::default(),
    };

    let page = Page::Sheet(SheetPage {
        name: "Sheet1".to_string(),
        size: PageSize::default(),
        margins: Margins::default(),
        table: make_simple_table(vec![vec!["Data"]]),
        header: None,
        footer: None,
        charts: vec![crate::ir::SheetChart {
            anchor_row: u32::MAX,
            placement: None,
            chart,
        }],
        images: Vec::new(),
        text_boxes: Vec::new(),
        shapes: Vec::new(),
        paper_map: None,
    });

    let doc = make_doc(vec![page]);
    let output = generate_typst(&doc).unwrap();
    let src = &output.source;

    let table_pos = src.find("#table(").unwrap();
    let chart_pos = src.find("Pie").unwrap();
    assert!(table_pos < chart_pos);
}

#[test]
fn test_paper_size_override_letter() {
    use crate::config::PaperSize;

    let doc = make_doc(vec![make_flow_page(vec![make_paragraph("Test")])]);
    let options = ConvertOptions {
        paper_size: Some(PaperSize::Letter),
        ..Default::default()
    };
    let output = generate_typst_with_options(&doc, &options).unwrap();
    assert!(output.source.contains("width: 612pt"));
    assert!(output.source.contains("height: 792pt"));
}

#[test]
fn test_landscape_override_swaps_dimensions() {
    let doc = make_doc(vec![make_flow_page(vec![make_paragraph("Test")])]);
    let options = ConvertOptions {
        landscape: Some(true),
        ..Default::default()
    };
    let output = generate_typst_with_options(&doc, &options).unwrap();
    assert!(output.source.contains("width: 841.89pt"));
    assert!(output.source.contains("height: 595.28pt"));
}

#[test]
fn test_portrait_override_keeps_portrait() {
    let doc = make_doc(vec![make_flow_page(vec![make_paragraph("Test")])]);
    let options = ConvertOptions {
        landscape: Some(false),
        ..Default::default()
    };
    let output = generate_typst_with_options(&doc, &options).unwrap();
    assert!(output.source.contains("width: 595.28pt"));
    assert!(output.source.contains("height: 841.89pt"));
}

#[test]
fn test_paper_size_with_landscape() {
    use crate::config::PaperSize;

    let doc = make_doc(vec![make_flow_page(vec![make_paragraph("Test")])]);
    let options = ConvertOptions {
        paper_size: Some(PaperSize::Letter),
        landscape: Some(true),
        ..Default::default()
    };
    let output = generate_typst_with_options(&doc, &options).unwrap();
    assert!(output.source.contains("width: 792pt"));
    assert!(output.source.contains("height: 612pt"));
}

#[test]
fn test_no_override_uses_original_size() {
    let doc = make_doc(vec![make_flow_page(vec![make_paragraph("Test")])]);
    let options = ConvertOptions::default();
    let output = generate_typst_with_options(&doc, &options).unwrap();
    assert!(output.source.contains("width: 595.28pt"));
}

/// Word letterhead headers commonly carry a `w:pBdr/w:bottom` rule under the
/// header text. The rule must render below the content, not be dropped.
#[test]
fn test_generate_header_with_bottom_border_draws_rule_below_text() {
    use crate::ir::{BorderSide, CellBorder, HFInline, HeaderFooter, HeaderFooterParagraph};

    let doc = make_doc(vec![Page::Flow(FlowPage {
        first_header: None,
        even_pages: None,
        first_footer: None,
        size: PageSize::default(),
        margins: Margins::default(),
        content: vec![make_paragraph("Body")],
        header: Some(HeaderFooter {
            shapes: Vec::new(),
            distance_from_edge: None,
            sheet_print_scale: None,
            paragraphs: vec![HeaderFooterParagraph {
                style: ParagraphStyle::default(),
                elements: vec![HFInline::Run(Run {
                    text: "Manual v0.6".to_string(),
                    style: TextStyle::default(),
                    href: None,
                    footnote: None,
                    inline_box: None,
                })],
                border: Some(CellBorder {
                    top: None,
                    bottom: Some(BorderSide {
                        width: 0.5,
                        color: Color::new(0xCC, 0xCC, 0xCC),
                        style: BorderLineStyle::Solid,
                        join: LineJoin::Round,
                        cap: LineCap::Flat,
                    }),
                    left: None,
                    right: None,
                }),
                border_space: None,
                sheet_section_is_rich: false,
                frame: None,
            }],
            ..HeaderFooter::default()
        }),
        footer: None,
        columns: None,
        line_grid_pitch: None,
        line_grid_snaps_lines: false,
        line_grid_snaps_cell_lines: false,
        page_numbering: None,
        page_borders: None,
        line_numbering: None,
        vertical_alignment: None,
    })]);

    let output = generate_typst(&doc).unwrap();
    assert_eq!(
        output.source.matches("line(length: 100%").count(),
        1,
        "the bottom rule must be emitted"
    );
    assert!(
        output.source.contains("rgb(204, 204, 204)"),
        "the rule keeps the pBdr color"
    );
    let text_pos = output
        .source
        .find("Manual v0.6")
        .expect("header text present");
    let rule_pos = output
        .source
        .find("line(length: 100%")
        .expect("rule present");
    assert!(
        rule_pos > text_pos,
        "a bottom rule must be drawn after the header text"
    );
    // The rule overhangs the text column, so it must not inherit the header
    // paragraph's alignment — a right-aligned header would otherwise pin the
    // line's right edge to the column and throw the whole overhang left
    // (issue #840).
    assert!(
        output
            .source
            .contains("#align(left)[#move(dx: -1.44pt)[#line(length: 100% + 2.88pt"),
        "the rule states its own alignment: {}",
        output.source
    );
}

/// Word draws all four paragraph-border sides on the header and footer in the
/// public regression fixture (issue #1976). Keep the parser and generated
/// frame covered together so neither side edges nor their independent spaces
/// can be silently dropped.
#[test]
fn docx_header_and_footer_paragraph_borders_keep_their_vertical_edges() {
    use crate::internal::{DocxParser, Parser};

    let source_docx: &[u8] = include_bytes!(
        "../../../../tests/fixtures/docx/libreoffice/tdf153964_firstIndentAfterBreak14.docx"
    );
    let (document, _warnings) = DocxParser
        .parse(source_docx, &crate::config::ConvertOptions::default())
        .expect("the #1976 DOCX fixture should parse");
    let page = match &document.pages[0] {
        Page::Flow(page) => page,
        other => panic!("expected a flow page, got {other:?}"),
    };

    for (story_name, story) in [
        ("header", page.header.as_ref().expect("fixture header")),
        ("footer", page.footer.as_ref().expect("fixture footer")),
    ] {
        let paragraph = story
            .paragraphs
            .first()
            .unwrap_or_else(|| panic!("fixture {story_name} paragraph"));
        let border = paragraph
            .border
            .as_ref()
            .unwrap_or_else(|| panic!("fixture {story_name} border"));
        assert!(border.left.is_some(), "fixture {story_name} left edge");
        assert!(border.right.is_some(), "fixture {story_name} right edge");
        let border_space = paragraph
            .border_space
            .unwrap_or_else(|| panic!("fixture {story_name} border spacing"));
        assert_eq!(border_space.top, 1.0);
        assert_eq!(border_space.left, 4.0);
        assert_eq!(border_space.bottom, 1.0);
        assert_eq!(border_space.right, 4.0);
    }

    let generated_source: String = generate_typst(&document)
        .expect("the fixture should generate Typst")
        .source;
    assert_eq!(
        generated_source
            .matches("left: 0.5pt + rgb(0, 0, 0)")
            .count(),
        2,
        "header and footer must each emit a left border"
    );
    assert_eq!(
        generated_source
            .matches("right: 0.5pt + rgb(0, 0, 0)")
            .count(),
        2,
        "header and footer must each emit a right border"
    );
    assert_eq!(
        generated_source
            .matches("outset: (left: 5.44pt, right: 5.44pt, top: 1.25pt, bottom: 1.25pt)")
            .count(),
        2,
        "each frame must bridge its side and horizontal borders"
    );
    assert_eq!(
        generated_source
            .matches("line(length: 100% + 10.88pt")
            .count(),
        4,
        "both header and footer rules must meet their vertical edges"
    );
}

/// A right-aligned header still draws its rule symmetrically about the column.
///
/// Regression for #840: the rule is 2.88pt wider than the text column, so
/// inheriting `w:jc = right` put its right edge on the column edge and the
/// whole overhang on the left, which the `#move` then doubled.
#[test]
fn a_right_aligned_header_does_not_drag_its_rule_left() {
    use crate::ir::{BorderSide, CellBorder, HFInline, HeaderFooter, HeaderFooterParagraph};

    let right_aligned = ParagraphStyle {
        alignment: Some(crate::ir::Alignment::Right),
        ..ParagraphStyle::default()
    };
    let doc = make_doc(vec![Page::Flow(FlowPage {
        first_header: None,
        even_pages: None,
        first_footer: None,
        size: PageSize::default(),
        margins: Margins::default(),
        content: vec![make_paragraph("Body")],
        header: Some(HeaderFooter {
            shapes: Vec::new(),
            distance_from_edge: None,
            sheet_print_scale: None,
            paragraphs: vec![HeaderFooterParagraph {
                style: right_aligned,
                elements: vec![HFInline::Run(Run {
                    text: "Minutes | Internal".to_string(),
                    style: TextStyle::default(),
                    href: None,
                    footnote: None,
                    inline_box: None,
                })],
                border: Some(CellBorder {
                    top: None,
                    bottom: Some(BorderSide {
                        width: 0.5,
                        color: Color::new(0xCC, 0xCC, 0xCC),
                        style: BorderLineStyle::Solid,
                        join: LineJoin::Round,
                        cap: LineCap::Flat,
                    }),
                    left: None,
                    right: None,
                }),
                border_space: None,
                sheet_section_is_rich: false,
                frame: None,
            }],
            ..HeaderFooter::default()
        }),
        footer: None,
        columns: None,
        line_grid_pitch: None,
        line_grid_snaps_lines: false,
        line_grid_snaps_cell_lines: false,
        page_numbering: None,
        page_borders: None,
        line_numbering: None,
        vertical_alignment: None,
    })]);

    let source = generate_typst(&doc).unwrap().source;
    assert!(
        source.contains("#align(left)[#move(dx: -1.44pt)[#line(length: 100% + 2.88pt"),
        "the rule must override the paragraph's right alignment: {source}"
    );
}

/// A paragraph carrying both a top and a bottom rule must draw both.
#[test]
fn test_generate_header_with_top_and_bottom_borders_draws_both_rules() {
    use crate::ir::{BorderSide, CellBorder, HFInline, HeaderFooter, HeaderFooterParagraph};

    let rule = |width: f64| {
        Some(BorderSide {
            width,
            color: Color::new(0x33, 0x66, 0x99),
            style: BorderLineStyle::Solid,
            join: LineJoin::Round,
            cap: LineCap::Flat,
        })
    };

    let doc = make_doc(vec![Page::Flow(FlowPage {
        first_header: None,
        even_pages: None,
        first_footer: None,
        size: PageSize::default(),
        margins: Margins::default(),
        content: vec![make_paragraph("Body")],
        header: Some(HeaderFooter {
            shapes: Vec::new(),
            distance_from_edge: None,
            sheet_print_scale: None,
            paragraphs: vec![HeaderFooterParagraph {
                style: ParagraphStyle::default(),
                elements: vec![HFInline::Run(Run {
                    text: "Framed".to_string(),
                    style: TextStyle::default(),
                    href: None,
                    footnote: None,
                    inline_box: None,
                })],
                border: Some(CellBorder {
                    top: rule(1.0),
                    bottom: rule(1.0),
                    left: None,
                    right: None,
                }),
                border_space: None,
                sheet_section_is_rich: false,
                frame: None,
            }],
            ..HeaderFooter::default()
        }),
        footer: None,
        columns: None,
        line_grid_pitch: None,
        line_grid_snaps_lines: false,
        line_grid_snaps_cell_lines: false,
        page_numbering: None,
        page_borders: None,
        line_numbering: None,
        vertical_alignment: None,
    })]);

    let output = generate_typst(&doc).unwrap();
    assert_eq!(
        output.source.matches("line(length: 100%").count(),
        2,
        "both rules must be emitted"
    );
}

/// Word measures `w:pgMar/@w:footer` from the bottom page edge to the bottom of
/// the footer, so the footer must be pinned to that line and grow upward — not
/// pushed further away from the edge.
#[test]
fn test_flow_page_footer_is_pinned_to_the_word_edge_distance() {
    use crate::ir::{HFInline, HeaderFooter, HeaderFooterParagraph};

    let doc = make_doc(vec![Page::Flow(FlowPage {
        first_header: None,
        even_pages: None,
        first_footer: None,
        size: PageSize::default(),
        margins: Margins {
            top: 62.35,
            bottom: 62.35,
            left: 70.85,
            right: 70.85,
        },
        content: vec![make_paragraph("Body")],
        header: None,
        footer: Some(HeaderFooter {
            shapes: Vec::new(),
            distance_from_edge: Some(35.4),
            sheet_print_scale: None,
            paragraphs: vec![HeaderFooterParagraph {
                style: ParagraphStyle::default(),
                elements: vec![HFInline::Run(Run {
                    text: "- 1 -".to_string(),
                    style: TextStyle::default(),
                    href: None,
                    footnote: None,
                    inline_box: None,
                })],
                border: None,
                border_space: None,
                sheet_section_is_rich: false,
                frame: None,
            }],
            ..HeaderFooter::default()
        }),
        columns: None,
        line_grid_pitch: None,
        line_grid_snaps_lines: false,
        line_grid_snaps_cell_lines: false,
        page_numbering: None,
        page_borders: None,
        line_numbering: None,
        vertical_alignment: None,
    })]);

    let output = generate_typst(&doc).unwrap();
    assert!(
        output.source.contains("footer-descent: 0pt"),
        "the footer origin must sit on the bottom margin line"
    );
    assert!(
        output
            .source
            .contains("block(width: 100%, height: 26.95pt)"),
        "the band must span bottom margin minus footer distance, got: {}",
        output.source
    );
    assert!(
        output.source.contains("bottom-edge: \"descender\""),
        "Word measures to the descender line"
    );
    assert!(
        output.source.contains("place(bottom"),
        "the footer grows upward from the pinned bottom"
    );
    assert!(
        !output.source.contains("move(dy: -26.95pt)"),
        "the footer must not be shifted away from the page edge"
    );
}

/// Without a declared footer distance the previous placement is kept, so
/// formats that do not carry the attribute are unaffected.
#[test]
fn test_flow_page_footer_without_edge_distance_keeps_default_placement() {
    use crate::ir::{HFInline, HeaderFooter, HeaderFooterParagraph};

    let doc = make_doc(vec![Page::Flow(FlowPage {
        first_header: None,
        even_pages: None,
        first_footer: None,
        size: PageSize::default(),
        margins: Margins::default(),
        content: vec![make_paragraph("Body")],
        header: None,
        footer: Some(HeaderFooter {
            shapes: Vec::new(),
            distance_from_edge: None,
            sheet_print_scale: None,
            paragraphs: vec![HeaderFooterParagraph {
                style: ParagraphStyle::default(),
                elements: vec![HFInline::Run(Run {
                    text: "Plain footer".to_string(),
                    style: TextStyle::default(),
                    href: None,
                    footnote: None,
                    inline_box: None,
                })],
                border: None,
                border_space: None,
                sheet_section_is_rich: false,
                frame: None,
            }],
            ..HeaderFooter::default()
        }),
        columns: None,
        line_grid_pitch: None,
        line_grid_snaps_lines: false,
        line_grid_snaps_cell_lines: false,
        page_numbering: None,
        page_borders: None,
        line_numbering: None,
        vertical_alignment: None,
    })]);

    let output = generate_typst(&doc).unwrap();
    assert!(output.source.contains("footer: ["));
    assert!(!output.source.contains("footer-descent"));
}

/// A footer distance at or beyond the bottom margin leaves no band to draw, so
/// the default placement is used instead of a zero or negative height block.
#[test]
fn test_flow_page_footer_distance_beyond_margin_falls_back() {
    use crate::ir::{HFInline, HeaderFooter, HeaderFooterParagraph};

    let doc = make_doc(vec![Page::Flow(FlowPage {
        first_header: None,
        even_pages: None,
        first_footer: None,
        size: PageSize::default(),
        margins: Margins {
            top: 72.0,
            bottom: 30.0,
            left: 72.0,
            right: 72.0,
        },
        content: vec![make_paragraph("Body")],
        header: None,
        footer: Some(HeaderFooter {
            shapes: Vec::new(),
            distance_from_edge: Some(48.0),
            sheet_print_scale: None,
            paragraphs: vec![HeaderFooterParagraph {
                style: ParagraphStyle::default(),
                elements: vec![HFInline::Run(Run {
                    text: "Deep footer".to_string(),
                    style: TextStyle::default(),
                    href: None,
                    footnote: None,
                    inline_box: None,
                })],
                border: None,
                border_space: None,
                sheet_section_is_rich: false,
                frame: None,
            }],
            ..HeaderFooter::default()
        }),
        columns: None,
        line_grid_pitch: None,
        line_grid_snaps_lines: false,
        line_grid_snaps_cell_lines: false,
        page_numbering: None,
        page_borders: None,
        line_numbering: None,
        vertical_alignment: None,
    })]);

    let output = generate_typst(&doc).unwrap();
    assert!(!output.source.contains("footer-descent"));
    assert!(output.source.contains("Deep footer"));
}

/// Word keeps `w:spacing w:before` on the very first body paragraph, while
/// Typst drops leading block spacing at a page boundary. The gap has to be
/// emitted as explicit vertical space so the first heading is not pulled up to
/// the top margin.
#[test]
fn test_first_document_paragraph_keeps_its_space_before() {
    let mut heading = make_paragraph("Research Report");
    if let Block::Paragraph(ref mut paragraph) = heading {
        paragraph.style.space_before = Some(14.0);
        paragraph.style.space_after = Some(7.0);
    }

    let doc = make_doc(vec![Page::Flow(FlowPage {
        first_header: None,
        even_pages: None,
        first_footer: None,
        size: PageSize::default(),
        margins: Margins::default(),
        content: vec![heading, make_paragraph("Body")],
        header: None,
        footer: None,
        columns: None,
        line_grid_pitch: None,
        line_grid_snaps_lines: false,
        line_grid_snaps_cell_lines: false,
        page_numbering: None,
        page_borders: None,
        line_numbering: None,
        vertical_alignment: None,
    })]);

    let output = generate_typst(&doc).unwrap();
    let spacer = output
        .source
        .find("#v(14pt")
        .expect("explicit leading space emitted");
    let heading_pos = output
        .source
        .find("Research Report")
        .expect("heading present");
    assert!(
        spacer < heading_pos,
        "the space must precede the heading, got: {}",
        output.source
    );
    assert!(
        !output.source[spacer..heading_pos].contains("above: 14pt"),
        "the collapsed block spacing must not be emitted twice"
    );
}

/// Ordinary later paragraphs keep collapsing block spacing. A paragraph at a
/// page-break boundary is tested separately because Word preserves its
/// declared space-before there.
#[test]
fn test_later_paragraph_space_before_stays_block_spacing() {
    let mut second = make_paragraph("Second");
    if let Block::Paragraph(ref mut paragraph) = second {
        paragraph.style.space_before = Some(21.0);
    }

    let doc = make_doc(vec![Page::Flow(FlowPage {
        first_header: None,
        even_pages: None,
        first_footer: None,
        size: PageSize::default(),
        margins: Margins::default(),
        content: vec![make_paragraph("First"), second],
        header: None,
        footer: None,
        columns: None,
        line_grid_pitch: None,
        line_grid_snaps_lines: false,
        line_grid_snaps_cell_lines: false,
        page_numbering: None,
        page_borders: None,
        line_numbering: None,
        vertical_alignment: None,
    })]);

    let output = generate_typst(&doc).unwrap();
    assert!(
        !output.source.contains("#v(21pt"),
        "later paragraphs keep block spacing"
    );
    assert!(output.source.contains("above: 21pt"));
}

#[test]
fn test_paragraph_space_before_survives_page_break() {
    let mut continuation = make_paragraph("After page break");
    let Block::Paragraph(paragraph) = &mut continuation else {
        unreachable!();
    };
    paragraph.style.space_before = Some(21.0);
    paragraph.style.space_after = Some(8.0);
    let doc = make_doc(vec![make_flow_page(vec![Block::PageBreak, continuation])]);

    let source = generate_typst(&doc).unwrap().source;
    let page_break = source.find("#pagebreak()").expect("page break emitted");
    let vertical_gap = source[page_break..]
        .find("#v(21pt, weak: false)")
        .expect("Word's before-spacing must survive the page break");
    let vertical_gap_start: usize = page_break + vertical_gap;
    let paragraph = source
        .find("After page break")
        .expect("continuation paragraph emitted");

    assert!(page_break < vertical_gap_start);
    assert!(vertical_gap_start < paragraph);
    assert!(
        !source[vertical_gap_start..paragraph].contains("above: 21pt"),
        "block spacing must not count the same gap twice: {source}"
    );
}

#[test]
fn test_paragraph_space_before_after_later_page_break_absorbs_after_spacing() {
    let mut continuation = make_paragraph("After later page break");
    let Block::Paragraph(paragraph) = &mut continuation else {
        unreachable!();
    };
    paragraph.style.space_before = Some(21.0);
    paragraph.style.space_after = Some(8.0);
    paragraph.style.starts_after_layout_break = true;
    let doc = make_doc(vec![make_flow_page(vec![
        make_paragraph("Before later page break"),
        Block::PageBreak,
        continuation,
    ])]);

    let source = generate_typst(&doc).unwrap().source;
    let page_break = source.find("#pagebreak()").expect("page break emitted");
    let paragraph = source
        .find("After later page break")
        .expect("continuation paragraph emitted");
    assert!(
        source[page_break..paragraph].contains("#v(13pt, weak: false)"),
        "the later break must retain only before-spacing beyond paragraph spacing: {source}"
    );
}

/// `w:pBdr` sides declare a `w:space` gap in points between the text and the
/// rule; a header rule must sit that far below its text.
#[test]
fn test_generate_header_border_uses_declared_pbdr_space() {
    use crate::ir::{
        BorderSide, CellBorder, HFInline, HeaderFooter, HeaderFooterParagraph, Insets,
    };

    let doc = make_doc(vec![Page::Flow(FlowPage {
        first_header: None,
        even_pages: None,
        first_footer: None,
        size: PageSize::default(),
        margins: Margins::default(),
        content: vec![make_paragraph("Body")],
        header: Some(HeaderFooter {
            shapes: Vec::new(),
            distance_from_edge: None,
            sheet_print_scale: None,
            paragraphs: vec![HeaderFooterParagraph {
                style: ParagraphStyle::default(),
                elements: vec![HFInline::Run(Run {
                    text: "Manual v0.6".to_string(),
                    style: TextStyle::default(),
                    href: None,
                    footnote: None,
                    inline_box: None,
                })],
                border: Some(CellBorder {
                    top: None,
                    bottom: Some(BorderSide {
                        width: 0.5,
                        color: Color::new(0xCC, 0xCC, 0xCC),
                        style: BorderLineStyle::Solid,
                        join: LineJoin::Round,
                        cap: LineCap::Flat,
                    }),
                    left: None,
                    right: None,
                }),
                border_space: Some(Insets {
                    top: 0.0,
                    right: 0.0,
                    bottom: 4.0,
                    left: 0.0,
                }),
                sheet_section_is_rich: false,
                frame: None,
            }],
            ..HeaderFooter::default()
        }),
        footer: None,
        columns: None,
        line_grid_pitch: None,
        line_grid_snaps_lines: false,
        line_grid_snaps_cell_lines: false,
        page_numbering: None,
        page_borders: None,
        line_numbering: None,
        vertical_alignment: None,
    })]);

    let output = generate_typst(&doc).unwrap();
    assert!(
        output.source.contains("block(height: 4pt)[]"),
        "the declared 4pt gap must separate text and rule, got: {}",
        output.source
    );
    assert!(
        output.source.contains("bottom-edge: \"descender\""),
        "Word measures the gap from the descender line"
    );
}

/// Without `w:space` the rule sits directly under the line's bottom edge.
#[test]
fn a_header_border_without_space_leaves_no_gap() {
    use crate::ir::{BorderSide, CellBorder, HFInline, HeaderFooter, HeaderFooterParagraph};

    let doc = make_doc(vec![Page::Flow(FlowPage {
        first_header: None,
        even_pages: None,
        first_footer: None,
        size: PageSize::default(),
        margins: Margins::default(),
        content: vec![make_paragraph("Body")],
        header: Some(HeaderFooter {
            shapes: Vec::new(),
            distance_from_edge: None,
            sheet_print_scale: None,
            paragraphs: vec![HeaderFooterParagraph {
                style: ParagraphStyle::default(),
                elements: vec![HFInline::Run(Run {
                    text: "Plain".to_string(),
                    style: TextStyle::default(),
                    href: None,
                    footnote: None,
                    inline_box: None,
                })],
                border: Some(CellBorder {
                    top: None,
                    bottom: Some(BorderSide {
                        width: 0.5,
                        color: Color::black(),
                        style: BorderLineStyle::Solid,
                        join: LineJoin::Round,
                        cap: LineCap::Flat,
                    }),
                    left: None,
                    right: None,
                }),
                border_space: None,
                sheet_section_is_rich: false,
                frame: None,
            }],
            ..HeaderFooter::default()
        }),
        footer: None,
        columns: None,
        line_grid_pitch: None,
        line_grid_snaps_lines: false,
        line_grid_snaps_cell_lines: false,
        page_numbering: None,
        page_borders: None,
        line_numbering: None,
        vertical_alignment: None,
    })]);

    let output = generate_typst(&doc).unwrap();
    // An absent `w:space` is the schema's zero. Native Word 16.113.1 seats the
    // line after a ruled header paragraph identically for `w:space="0"` and
    // for a `w:bottom` stating none — 65.28pt in both exports — where the
    // 0.5pt clearance this used to keep put it 0.44pt low (issue #1824). The
    // fallback predates `w:space` being parsed at all (issue #446).
    assert!(
        output.source.contains("block(height: 0pt)[]"),
        "no declared gap means no gap: {}",
        output.source
    );
}

/// Word measures `w:pgMar/@w:header` from the top page edge to the top of the
/// header, which then grows downward. Typst anchors headers by their bottom, so
/// the band has to hold the content against the header top.
#[test]
fn test_flow_page_header_is_pinned_to_the_word_edge_distance() {
    use crate::ir::{HFInline, HeaderFooter, HeaderFooterParagraph};

    let doc = make_doc(vec![Page::Flow(FlowPage {
        first_header: None,
        even_pages: None,
        first_footer: None,
        size: PageSize::default(),
        margins: Margins {
            top: 62.35,
            bottom: 62.35,
            left: 70.85,
            right: 70.85,
        },
        content: vec![make_paragraph("Body")],
        header: Some(HeaderFooter {
            shapes: Vec::new(),
            distance_from_edge: Some(35.4),
            sheet_print_scale: None,
            paragraphs: vec![HeaderFooterParagraph {
                style: ParagraphStyle::default(),
                elements: vec![HFInline::Run(Run {
                    text: "Manual v0.6".to_string(),
                    style: TextStyle::default(),
                    href: None,
                    footnote: None,
                    inline_box: None,
                })],
                border: None,
                border_space: None,
                sheet_section_is_rich: false,
                frame: None,
            }],
            ..HeaderFooter::default()
        }),
        footer: None,
        columns: None,
        line_grid_pitch: None,
        line_grid_snaps_lines: false,
        line_grid_snaps_cell_lines: false,
        page_numbering: None,
        page_borders: None,
        line_numbering: None,
        vertical_alignment: None,
    })]);

    let output = generate_typst(&doc).unwrap();
    assert!(
        output.source.contains("header-ascent: 0pt"),
        "the header origin must sit on the top margin line"
    );
    assert!(
        output
            .source
            .contains("block(width: 100%, height: 26.95pt)"),
        "the band must span top margin minus header distance, got: {}",
        output.source
    );
    assert!(
        output.source.contains("place(top"),
        "the header grows downward from the pinned top"
    );
}

/// Without a declared header distance the previous placement is kept.
#[test]
fn test_flow_page_header_without_edge_distance_keeps_default_placement() {
    use crate::ir::{HFInline, HeaderFooter, HeaderFooterParagraph};

    let doc = make_doc(vec![Page::Flow(FlowPage {
        first_header: None,
        even_pages: None,
        first_footer: None,
        size: PageSize::default(),
        margins: Margins::default(),
        content: vec![make_paragraph("Body")],
        header: Some(HeaderFooter {
            shapes: Vec::new(),
            distance_from_edge: None,
            sheet_print_scale: None,
            paragraphs: vec![HeaderFooterParagraph {
                style: ParagraphStyle::default(),
                elements: vec![HFInline::Run(Run {
                    text: "Plain header".to_string(),
                    style: TextStyle::default(),
                    href: None,
                    footnote: None,
                    inline_box: None,
                })],
                border: None,
                border_space: None,
                sheet_section_is_rich: false,
                frame: None,
            }],
            ..HeaderFooter::default()
        }),
        footer: None,
        columns: None,
        line_grid_pitch: None,
        line_grid_snaps_lines: false,
        line_grid_snaps_cell_lines: false,
        page_numbering: None,
        page_borders: None,
        line_numbering: None,
        vertical_alignment: None,
    })]);

    let output = generate_typst(&doc).unwrap();
    assert!(output.source.contains("header: ["));
    assert!(!output.source.contains("header-ascent"));
    assert!(
        !output.source.contains("place(top, dy:"),
        "an unpinned header has no origin to seat a baseline against: {}",
        output.source
    );
}

/// The faces that carry Arial's metrics: the corpus baselines below are Arial's,
/// and Liberation Sans and Arimo are metric-compatible clones of it. When the
/// machine has none of them the substitute chain lands somewhere else and the
/// absolute numbers no longer apply.
const ARIAL_METRIC_FACES: [&str; 3] = ["Arial", "Liberation Sans", "Arimo"];

/// Malgun Gothic has no metric-compatible substitute, so only the face itself
/// can be held to the Korean corpus baselines.
const MALGUN_METRIC_FACES: [&str; 1] = ["Malgun Gothic"];

/// The faces that carry Times New Roman's metrics: Liberation Serif and Tinos
/// are metric-compatible clones, and their `hhea` ascender and line gap agree
/// with it to within a thousandth of an em.
const TIMES_METRIC_FACES: [&str; 3] = ["Times New Roman", "Liberation Serif", "Tinos"];

/// Georgia is the zero-line-gap control of
/// [`test_header_first_baseline_includes_the_face_line_gap`], and no clone of
/// it ships anywhere, so only the face itself can carry its baseline.
const GEORGIA_METRIC_FACES: [&str; 1] = ["Georgia"];

/// The ascent Word gives a Latin header line set in Arial, in em: the face's
/// `hhea` ascender plus its `hhea` line gap (issue #1640). The cases below
/// share it so a change to the seat cannot be half-applied.
#[cfg(not(target_arch = "wasm32"))]
fn arial_header_line_ascent_em() -> f64 {
    let ascender_em: f64 =
        crate::render::pdf::font_hhea_ascender_em("Arial").expect("Arial metrics should resolve");
    let line_gap_em: f64 =
        crate::render::pdf::font_line_gap_em("Arial").expect("Arial metrics should resolve");
    ascender_em + line_gap_em
}

/// Build a one-section document whose header holds the given paragraphs.
fn doc_with_header(
    header_distance_pt: Option<f64>,
    top_margin_pt: f64,
    paragraphs: Vec<crate::ir::HeaderFooterParagraph>,
) -> Document {
    use crate::ir::HeaderFooter;

    make_doc(vec![Page::Flow(FlowPage {
        first_header: None,
        even_pages: None,
        first_footer: None,
        size: PageSize::default(),
        margins: Margins {
            top: top_margin_pt,
            bottom: 62.35,
            left: 70.85,
            right: 70.85,
        },
        content: vec![make_paragraph("Body")],
        header: Some(HeaderFooter {
            shapes: Vec::new(),
            distance_from_edge: header_distance_pt,
            sheet_print_scale: None,
            paragraphs,
            ..HeaderFooter::default()
        }),
        footer: None,
        columns: None,
        line_grid_pitch: None,
        line_grid_snaps_lines: false,
        line_grid_snaps_cell_lines: false,
        page_numbering: None,
        page_borders: None,
        line_numbering: None,
        vertical_alignment: None,
    })])
}

/// A header paragraph holding one styled run.
fn header_text_paragraph(text: &str, style: TextStyle) -> crate::ir::HeaderFooterParagraph {
    use crate::ir::{HFInline, HeaderFooterParagraph};

    HeaderFooterParagraph {
        style: ParagraphStyle::default(),
        elements: vec![HFInline::Run(Run {
            text: text.to_string(),
            style,
            href: None,
            footnote: None,
            inline_box: None,
        })],
        border: None,
        border_space: None,
        sheet_section_is_rich: false,
        frame: None,
    }
}

fn arial(size_pt: f64) -> TextStyle {
    TextStyle {
        font_family: Some("Arial".to_string()),
        font_size: Some(size_pt),
        ..TextStyle::default()
    }
}

/// Build a one-section document whose header holds a single run.
fn doc_with_header_run(
    header_distance_pt: Option<f64>,
    top_margin_pt: f64,
    text: &str,
    style: TextStyle,
) -> Document {
    doc_with_header(
        header_distance_pt,
        top_margin_pt,
        vec![header_text_paragraph(text, style)],
    )
}

#[cfg(not(target_arch = "wasm32"))]
/// Compile the document and report every text run the layout engine placed on
/// page 1, ordered down the page.
///
/// Placement assertions read these rather than the emitted source: `place`,
/// `measure` and `top-edge` are all resolved by the layout engine, and the
/// first attempt at this placement passed every source assertion while moving
/// each wrapped line of the paragraph it touched (issue #629).
fn placed_runs(doc: &Document) -> Vec<crate::render::pdf::PlacedTextRun> {
    let output = generate_typst(doc).expect("document should generate");
    let mut runs = crate::render::pdf::compiled_text_runs(&output.source, 0)
        .unwrap_or_else(|error| panic!("compile failed: {error}\n{}", output.source));
    runs.sort_by(|left, right| {
        left.baseline_pt
            .total_cmp(&right.baseline_pt)
            .then(left.left_pt.total_cmp(&right.left_pt))
    });
    runs
}

#[cfg(not(target_arch = "wasm32"))]
/// Whether the first run carrying `needle` was shaped by one of `families`.
///
/// The corpus baselines are properties of a specific face, and the font chain
/// silently substitutes: asserting them against whatever the machine happens to
/// have installed would test the substitute, not the placement.
fn shaped_by(doc: &Document, needle: &str, families: &[&str]) -> bool {
    placed_runs(doc)
        .iter()
        .find(|run| run.text.contains(needle))
        .is_some_and(|run| {
            families
                .iter()
                .any(|family| run.family.eq_ignore_ascii_case(family))
        })
}

#[cfg(not(target_arch = "wasm32"))]
/// The distinct baselines, top to bottom, of the runs whose text contains
/// `needle`. Wrapped lines of one paragraph each contribute one entry.
fn baselines_of(doc: &Document, needle: &str) -> Vec<f64> {
    let mut baselines: Vec<f64> = Vec::new();
    for run in placed_runs(doc) {
        if !run.text.contains(needle) {
            continue;
        }
        if baselines
            .last()
            .is_none_or(|last: &f64| (run.baseline_pt - last).abs() > 0.01)
        {
            baselines.push(run.baseline_pt);
        }
    }
    baselines
}

#[cfg(not(target_arch = "wasm32"))]
/// Word seats the header's first baseline one line ascent below
/// `w:pgMar/@w:header`, not at a proportion of the top margin.
///
/// `05_technical_manual_en` declares `w:top="1247" w:header="708"` — 62.35pt and
/// 35.40pt — over an 8pt Arial run, and its native export puts that baseline at
/// 42.72pt on the 0.24pt grid Word quantises to (issue #629).
///
/// This case cannot decide *which* ascent that is, which is why
/// [`test_header_first_baseline_includes_the_face_line_gap`] exists. Arial's
/// line gap is 0.26pt at 8pt, so the bare-ascender seat predicts 42.64pt and
/// the gap-inclusive one 42.90pt — barely more than one 0.24pt device pixel
/// apart — and this origin sits on a half pixel itself (35.40 / 0.24 = 147.5),
/// so which pixel the export rounds into is not evidence either way. Only the
/// 0.59-0.93pt separations measured at 12 and 24pt settle it (issue #1640).
/// What this case still pins is the part it always could: the origin is
/// `w:header`, and the term scales with the font.
#[test]
fn test_header_first_baseline_sits_one_line_ascent_below_the_header_distance() {
    /// One device pixel of the native export's coordinate grid.
    const EXPORT_GRID_PT: f64 = 0.24;
    let ascender_em: f64 =
        crate::render::pdf::font_hhea_ascender_em("Arial").expect("Arial metrics should resolve");
    let line_gap_em: f64 =
        crate::render::pdf::font_line_gap_em("Arial").expect("Arial metrics should resolve");
    let doc = doc_with_header_run(Some(35.4), 62.35, "office2pdf CLI Manual v0.6", arial(8.0));

    let baselines: Vec<f64> = baselines_of(&doc, "office2pdf CLI Manual");
    assert_eq!(baselines.len(), 1, "the header is one line");
    let expected_pt: f64 = 35.4 + (ascender_em + line_gap_em) * 8.0;
    assert!(
        (baselines[0] - expected_pt).abs() < 0.01,
        "header baseline {}pt should be {expected_pt}pt",
        baselines[0]
    );
    assert!(
        !shaped_by(&doc, "office2pdf CLI Manual", &ARIAL_METRIC_FACES)
            || (baselines[0] - 42.72).abs() < EXPORT_GRID_PT,
        "Word's own export measures 42.72pt, not {}pt",
        baselines[0]
    );
}

#[cfg(not(target_arch = "wasm32"))]
/// Word seats a header's first baseline at the face's `hhea` ascender **plus**
/// its `hhea` line gap — the same top edge [`font_line_metrics_em`] gives every
/// body line — not at the bare ascender.
///
/// Four one-factor native Word 16.112 exports of
/// `tests/fixtures/docx/unit_test_headers.docx`, `w:header="720"` = 36pt, with
/// the header run given an explicit `w:rFonts` and `w:sz` and nothing else
/// changed. The baselines are read from `mutool draw -F trace`:
///
/// | header | native | 36 + asc | 36 + asc + gap |
/// | --- | ---: | ---: | ---: |
/// | Arial 24pt (1854 / 67 on 2048) | 58.56 | 57.73 | **58.51** |
/// | Times New Roman 24pt (1825 / 87) | 58.32 | 57.39 | **58.41** |
/// | Times New Roman 12pt (the fixture) | 47.28 | 46.69 | **47.20** |
/// | Georgia 24pt (1878 / 0) | 58.08 | 58.01 | 58.01 |
///
/// Every gap-carrying face lands on the gap-inclusive seat inside the 0.24pt
/// grid those exports quantise coordinates to, and misses the bare-ascender
/// seat by up to 0.83pt. Georgia, which declares no gap at all, is the control
/// that keeps the correction from being read as a constant: there the two
/// models coincide and the export agrees with both (issue #1640).
///
/// The 8pt Arial case #629 calibrated the bare-ascender reading on cannot
/// separate the two — see
/// [`test_header_first_baseline_sits_one_line_ascent_below_the_header_distance`].
#[test]
fn test_header_first_baseline_includes_the_face_line_gap() {
    /// The distance native Word for Mac quantises an exported coordinate to.
    const EXPORT_GRID_PT: f64 = 0.24;
    /// Half of it: the noise floor a Word ground truth is compared under.
    const GRID_NOISE_FLOOR_PT: f64 = 0.12;
    const HEADER_DISTANCE_PT: f64 = 36.0;
    const TOP_MARGIN_PT: f64 = 72.0;
    const HEADER_TEXT: &str = "Unit Test Document Header";

    struct HeaderSeatCase {
        family: &'static str,
        metric_faces: &'static [&'static str],
        size_pt: f64,
        native_baseline_pt: f64,
    }

    let cases: [HeaderSeatCase; 4] = [
        HeaderSeatCase {
            family: "Arial",
            metric_faces: &ARIAL_METRIC_FACES,
            size_pt: 24.0,
            native_baseline_pt: 58.56,
        },
        HeaderSeatCase {
            family: "Times New Roman",
            metric_faces: &TIMES_METRIC_FACES,
            size_pt: 24.0,
            native_baseline_pt: 58.32,
        },
        HeaderSeatCase {
            family: "Times New Roman",
            metric_faces: &TIMES_METRIC_FACES,
            size_pt: 12.0,
            native_baseline_pt: 47.28,
        },
        HeaderSeatCase {
            family: "Georgia",
            metric_faces: &GEORGIA_METRIC_FACES,
            size_pt: 24.0,
            native_baseline_pt: 58.08,
        },
    ];

    let mut measured_faces: usize = 0;
    for case in cases {
        let (Some(ascender_em), Some(line_gap_em)) = (
            crate::render::pdf::font_hhea_ascender_em(case.family),
            crate::render::pdf::font_line_gap_em(case.family),
        ) else {
            continue;
        };
        measured_faces += 1;
        let doc = doc_with_header_run(
            Some(HEADER_DISTANCE_PT),
            TOP_MARGIN_PT,
            HEADER_TEXT,
            TextStyle {
                font_family: Some(case.family.to_string()),
                font_size: Some(case.size_pt),
                ..TextStyle::default()
            },
        );

        let baselines: Vec<f64> = baselines_of(&doc, HEADER_TEXT);
        assert_eq!(
            baselines.len(),
            1,
            "{} {}pt: the header is one line, not {baselines:?}",
            case.family,
            case.size_pt
        );
        let bare_ascent_pt: f64 = HEADER_DISTANCE_PT + ascender_em * case.size_pt;
        let expected_pt: f64 = bare_ascent_pt + line_gap_em * case.size_pt;
        assert!(
            (baselines[0] - expected_pt).abs() < 0.01,
            "{} {}pt: header baseline {}pt should be {expected_pt}pt",
            case.family,
            case.size_pt,
            baselines[0]
        );
        // The correction is this face's own line gap at this size, so it can be
        // neither a constant nor a share of the ascent.
        assert!(
            ((baselines[0] - bare_ascent_pt) - line_gap_em * case.size_pt).abs() < 0.01,
            "{} {}pt: the seat moved by {}pt, not the face's {}pt line gap",
            case.family,
            case.size_pt,
            baselines[0] - bare_ascent_pt,
            line_gap_em * case.size_pt
        );

        if !shaped_by(&doc, HEADER_TEXT, case.metric_faces) {
            continue;
        }
        assert!(
            (baselines[0] - case.native_baseline_pt).abs() < GRID_NOISE_FLOOR_PT,
            "{} {}pt: Word's own export measures {}pt, not {}pt",
            case.family,
            case.size_pt,
            case.native_baseline_pt,
            baselines[0]
        );
        if line_gap_em > 0.0 {
            assert!(
                (bare_ascent_pt - case.native_baseline_pt).abs() > EXPORT_GRID_PT,
                "{} {}pt: the bare-ascender seat at {bare_ascent_pt}pt has to miss \
                 Word's {}pt by more than one grid step for this case to discriminate",
                case.family,
                case.size_pt,
                case.native_baseline_pt
            );
        }
    }
    assert!(
        measured_faces > 0,
        "no calibrated face resolved, so nothing was measured"
    );
}

#[cfg(not(target_arch = "wasm32"))]
/// The same placement at a different header distance and font size: the ascent
/// scales with the size and the origin follows `w:header`, so neither term can
/// be a constant.
#[test]
fn test_header_first_baseline_scales_with_font_size_and_header_distance() {
    let ascent_em: f64 = arial_header_line_ascent_em();
    let doc = doc_with_header_run(Some(56.7), 85.05, "Datasheet", arial(12.0));

    let baselines: Vec<f64> = baselines_of(&doc, "Datasheet");
    let expected_pt: f64 = 56.7 + ascent_em * 12.0;
    assert_eq!(baselines.len(), 1, "the header is one line");
    assert!(
        (baselines[0] - expected_pt).abs() < 0.01,
        "header baseline {}pt should be {expected_pt}pt",
        baselines[0]
    );
}

#[cfg(not(target_arch = "wasm32"))]
/// A header line carrying East Asian text keeps the extra ascent Word gives it:
/// half of the 30% its line gains over the font's own (issues #518, #629).
/// `03_meeting_minutes_ko` and `10_research_report_ko` both measure 45.60pt at
/// the same 35.40pt distance where an 8pt Arial header measures 42.72pt.
#[test]
fn test_east_asian_header_baseline_keeps_the_word_line_bonus() {
    let Some(ascender_em) = crate::render::pdf::font_hhea_ascender_em("Malgun Gothic") else {
        return;
    };
    let (_, _, pitch_em) = crate::render::pdf::font_line_metrics_em("Malgun Gothic")
        .expect("a resolved face has line metrics");
    let doc = doc_with_header_run(
        Some(35.4),
        62.35,
        "회의록 | 사내 문서",
        TextStyle {
            font_family: Some("Malgun Gothic".to_string()),
            east_asian_font_family: Some("Malgun Gothic".to_string()),
            font_size: Some(8.0),
            ..TextStyle::default()
        },
    );

    let baselines: Vec<f64> = baselines_of(&doc, "회의록");
    let expected_pt: f64 = 35.4 + (ascender_em + 0.15 * pitch_em) * 8.0;
    assert_eq!(baselines.len(), 1, "the header is one line");
    assert!(
        (baselines[0] - expected_pt).abs() < 0.01,
        "East Asian header baseline {}pt should be {expected_pt}pt",
        baselines[0]
    );
    assert!(
        (baselines[0] - (35.4 + ascender_em * 8.0)).abs() > 1.0,
        "the bonus must lift the baseline clear of the bare ascent"
    );
    assert!(
        !shaped_by(&doc, "회의록", &MALGUN_METRIC_FACES) || (baselines[0] - 45.60).abs() < 0.15,
        "Word's own export measures 45.60pt, not {}pt",
        baselines[0]
    );
}

#[cfg(not(target_arch = "wasm32"))]
/// The face decides the header ascent, not the script of the line's
/// characters: a Latin-only header set in Malgun Gothic keeps the same East
/// Asian bonus a Korean one gets — the rule the body line took in issue #643
/// and the footer in issue #630 (issue #814).
///
/// Measured on a native export: `10_research_report_ko` with its header text
/// replaced by `Monthly Customer Satisfaction Trend Report` — the only patched
/// factor — keeps its first baseline at 45.60pt at `w:header="708"` = 35.40pt,
/// exactly where the Korean control's sits, where the bare hhea ascender would
/// seat it at 44.11pt.
#[test]
fn test_latin_only_header_in_east_asian_face_keeps_the_word_line_bonus() {
    let Some(ascender_em) = crate::render::pdf::font_hhea_ascender_em("Malgun Gothic") else {
        return;
    };
    let (_, _, pitch_em) = crate::render::pdf::font_line_metrics_em("Malgun Gothic")
        .expect("a resolved face has line metrics");
    let doc = doc_with_header_run(
        Some(35.4),
        62.35,
        "Monthly Customer Satisfaction Trend Report",
        TextStyle {
            font_family: Some("Malgun Gothic".to_string()),
            east_asian_font_family: Some("Malgun Gothic".to_string()),
            font_size: Some(8.0),
            ..TextStyle::default()
        },
    );

    let baselines: Vec<f64> = baselines_of(&doc, "Monthly Customer Satisfaction");
    let expected_pt: f64 = 35.4 + (ascender_em + 0.15 * pitch_em) * 8.0;
    assert_eq!(baselines.len(), 1, "the header is one line");
    assert!(
        (baselines[0] - expected_pt).abs() < 0.01,
        "Latin header in a CJK face: baseline {}pt should be {expected_pt}pt",
        baselines[0]
    );
    assert!(
        (baselines[0] - (35.4 + ascender_em * 8.0)).abs() > 1.0,
        "the bonus must lift the baseline clear of the bare ascent"
    );
    assert!(
        !shaped_by(&doc, "Monthly Customer Satisfaction", &MALGUN_METRIC_FACES)
            || (baselines[0] - 45.60).abs() < 0.15,
        "Word's own export measures 45.60pt, not {}pt",
        baselines[0]
    );
}

#[cfg(not(target_arch = "wasm32"))]
/// Moving the band must not touch the story's own line advance.
///
/// The header ascent is a property of where the *first* line sits, not of how
/// far apart the lines are. Declaring it as a `top-edge` on the paragraph made
/// Typst widen every wrapped line's box and stretched an 8pt Arial header's
/// advance from 10.93pt to 12.44pt; shifting the band leaves every box alone
/// (issue #629).
#[test]
fn test_shifting_the_header_band_leaves_the_wrapped_line_advance_alone() {
    let ascent_em: f64 = arial_header_line_ascent_em();
    // Every line has to carry the marker so both wrapped lines are found.
    let wrapping: String = "office2pdf ".repeat(20);

    let pinned: Vec<f64> = baselines_of(
        &doc_with_header_run(Some(35.4), 62.35, &wrapping, arial(8.0)),
        "office2pdf",
    );
    let unpinned: Vec<f64> = baselines_of(
        &doc_with_header_run(None, 62.35, &wrapping, arial(8.0)),
        "office2pdf",
    );

    assert_eq!(
        pinned.len(),
        2,
        "the header paragraph must wrap: {pinned:?}"
    );
    assert_eq!(unpinned.len(), 2, "the header paragraph must wrap");
    let pinned_advance: f64 = pinned[1] - pinned[0];
    let unpinned_advance: f64 = unpinned[1] - unpinned[0];
    assert!(
        (pinned_advance - unpinned_advance).abs() < 0.001,
        "the band shift changed the wrapped advance: {pinned_advance} vs {unpinned_advance}"
    );
    assert!(
        (pinned[0] - (35.4 + ascent_em * 8.0)).abs() < 0.01,
        "the first line still has to land on Word's baseline, not {}pt",
        pinned[0]
    );
    assert!(
        pinned[0] > unpinned[0] + 1.0,
        "the pinned header must actually have moved"
    );
}

#[cfg(not(target_arch = "wasm32"))]
/// The band is sized by the first paragraph the story *emits*, whatever it is
/// made of.
///
/// A `PAGE` field carries its own run properties, so a header whose first
/// paragraph is nothing but a page number still has an ascent to seat. Reading
/// only text runs left the decision unconsumed and handed it to the second
/// paragraph, which then seated the wrong line (issue #629).
#[test]
fn test_header_whose_first_paragraph_is_a_page_field_seats_that_line() {
    use crate::ir::{HFInline, HeaderFooterParagraph};

    let ascent_em: f64 = arial_header_line_ascent_em();
    let page_field = HeaderFooterParagraph {
        style: ParagraphStyle::default(),
        elements: vec![HFInline::PageNumber(arial(8.0))],
        border: None,
        border_space: None,
        sheet_section_is_rich: false,
        frame: None,
    };
    let second = header_text_paragraph("office2pdf CLI Manual v0.6", arial(8.0));

    let pinned = doc_with_header(Some(35.4), 62.35, vec![page_field.clone(), second.clone()]);
    let unpinned = doc_with_header(None, 62.35, vec![page_field, second]);

    let pinned_number: Vec<f64> = baselines_of(&pinned, "1");
    let expected_pt: f64 = 35.4 + ascent_em * 8.0;
    assert!(
        pinned_number
            .first()
            .is_some_and(|first| (first - expected_pt).abs() < 0.01),
        "the page-number line should sit at {expected_pt}pt, not {pinned_number:?}"
    );

    // The second paragraph rides along; the gap between the two is the story's
    // own and must survive the shift.
    let pinned_second: f64 = baselines_of(&pinned, "office2pdf CLI Manual")[0];
    let unpinned_number: f64 = baselines_of(&unpinned, "1")[0];
    let unpinned_second: f64 = baselines_of(&unpinned, "office2pdf CLI Manual")[0];
    assert!(
        ((pinned_second - pinned_number[0]) - (unpinned_second - unpinned_number)).abs() < 0.001,
        "the shift changed the story's paragraph advance"
    );
}

#[cfg(not(target_arch = "wasm32"))]
/// Header ink never reaches the body's first line.
///
/// This once asserted the ink stayed inside the *declared* `w:top - w:header`
/// band, because the shift was clamped to whatever slack the story left — a
/// stand-in noted as holding only "until #736 is modelled". #736 is modelled
/// now: the band grows with the story instead, so the invariant worth keeping
/// is the one the clamp was protecting, that the header never overprints the
/// body.
#[test]
fn test_header_ink_never_reaches_the_body() {
    if crate::render::pdf::font_hhea_ascender_em("Malgun Gothic").is_none() {
        return;
    }
    let korean = |text: &str| {
        header_text_paragraph(
            text,
            TextStyle {
                font_family: Some("Malgun Gothic".to_string()),
                east_asian_font_family: Some("Malgun Gothic".to_string()),
                font_size: Some(12.0),
                ..TextStyle::default()
            },
        )
    };
    let doc = doc_with_header(
        Some(35.4),
        62.35,
        vec![
            korean("주식회사 오피스투피디에프 기술연구소"),
            korean("서울특별시 강남구 테헤란로 000, 00층"),
        ],
    );

    let last_header_baseline: f64 = *baselines_of(&doc, "서울특별시")
        .last()
        .expect("the second header line is placed");
    let first_body_baseline: f64 = *baselines_of(&doc, "Body")
        .first()
        .expect("the body's first line is placed");
    assert!(
        last_header_baseline < first_body_baseline,
        "header ink reached {last_header_baseline}pt, at or past the body's \
         first baseline at {first_body_baseline}pt"
    );
    let body_baseline: f64 = baselines_of(&doc, "Body")[0];
    assert!(
        last_header_baseline < body_baseline,
        "the header overprints the body's first line at {body_baseline}pt"
    );
}

#[cfg(not(target_arch = "wasm32"))]
/// The footer keeps its descender anchor: `w:pgMar/@w:footer` measures to the
/// bottom of the footer, so no ascent is involved (issue #630 tracks its own
/// placement). Adding a shifted header must not disturb it.
#[test]
fn test_header_band_shift_leaves_the_footer_where_it_was() {
    use crate::ir::{HeaderFooter, HeaderFooterParagraph};

    let footer_paragraph: HeaderFooterParagraph = header_text_paragraph("- 1 -", arial(8.0));
    let page = |header: Option<HeaderFooter>| {
        make_doc(vec![Page::Flow(FlowPage {
            first_header: None,
            even_pages: None,
            first_footer: None,
            size: PageSize::default(),
            margins: Margins {
                top: 62.35,
                bottom: 62.35,
                left: 70.85,
                right: 70.85,
            },
            content: vec![make_paragraph("Body")],
            header,
            footer: Some(HeaderFooter {
                shapes: Vec::new(),
                distance_from_edge: Some(35.4),
                sheet_print_scale: None,
                paragraphs: vec![footer_paragraph.clone()],
                ..HeaderFooter::default()
            }),
            columns: None,
            line_grid_pitch: None,
            line_grid_snaps_lines: false,
            line_grid_snaps_cell_lines: false,
            page_numbering: None,
            page_borders: None,
            line_numbering: None,
            vertical_alignment: None,
        })])
    };

    let without_header = page(None);
    let with_header = page(Some(HeaderFooter {
        shapes: Vec::new(),
        distance_from_edge: Some(35.4),
        sheet_print_scale: None,
        paragraphs: vec![header_text_paragraph("Header", arial(8.0))],
        ..HeaderFooter::default()
    }));

    let alone: f64 = baselines_of(&without_header, "- 1 -")[0];
    let alongside: f64 = baselines_of(&with_header, "- 1 -")[0];
    assert!(
        (alone - alongside).abs() < 0.001,
        "the header shift moved the footer from {alone}pt to {alongside}pt"
    );
    let output = generate_typst(&with_header).unwrap();
    assert!(
        output.source.contains("footer-descent: 0pt"),
        "the footer origin must stay on the bottom margin line"
    );
}

#[cfg(not(target_arch = "wasm32"))]
/// A header without `w:pgMar/@w:header` has no origin to measure an ascent
/// from, so its line stays where the renderer seats it.
#[test]
fn test_unpinned_header_keeps_the_renderer_seat() {
    let ascender_em: f64 =
        crate::render::pdf::font_hhea_ascender_em("Arial").expect("Arial metrics should resolve");
    let cap_height_em: f64 =
        crate::render::pdf::font_cap_height_em("Arial").expect("Arial metrics should resolve");
    assert!(
        (ascender_em - cap_height_em).abs() > 0.05,
        "the two seats must differ for this test to mean anything"
    );

    let doc = doc_with_header_run(None, 62.35, "Header", arial(8.0));
    let output = generate_typst(&doc).expect("document should generate");
    assert!(
        !output.source.contains("place(top, dy:"),
        "an unpinned header must not be shifted: {}",
        output.source
    );
    let baseline: f64 = baselines_of(&doc, "Header")[0];
    assert!(
        baseline < 62.35,
        "the unpinned header still sits above the top margin, not at {baseline}pt"
    );
}

/// Word applies the containing run's properties to a `PAGE` field result, so
/// the number must render in the run's font, size, and color rather than the
/// document default.
#[test]
fn test_page_number_field_uses_its_run_style() {
    use crate::ir::{HFInline, HeaderFooter, HeaderFooterParagraph};

    let field_style = TextStyle {
        font_size: Some(8.0),
        color: Some(Color::new(0x88, 0x88, 0x88)),
        ..TextStyle::default()
    };
    let doc = make_doc(vec![Page::Flow(FlowPage {
        first_header: None,
        even_pages: None,
        first_footer: None,
        size: PageSize::default(),
        margins: Margins::default(),
        content: vec![make_paragraph("Body")],
        header: None,
        footer: Some(HeaderFooter {
            shapes: Vec::new(),
            distance_from_edge: None,
            sheet_print_scale: None,
            paragraphs: vec![HeaderFooterParagraph {
                style: ParagraphStyle::default(),
                elements: vec![
                    HFInline::Run(Run {
                        text: "- ".to_string(),
                        style: field_style.clone(),
                        href: None,
                        footnote: None,
                        inline_box: None,
                    }),
                    HFInline::PageNumber(field_style.clone()),
                ],
                border: None,
                border_space: None,
                sheet_section_is_rich: false,
                frame: None,
            }],
            ..HeaderFooter::default()
        }),
        columns: None,
        line_grid_pitch: None,
        line_grid_snaps_lines: false,
        line_grid_snaps_cell_lines: false,
        page_numbering: None,
        page_borders: None,
        line_numbering: None,
        vertical_alignment: None,
    })]);

    let output = generate_typst(&doc).unwrap();
    let counter = output
        .source
        .find(r#"#context counter(page).display("1")"#)
        .expect("page counter emitted");
    let prefix = &output.source[..counter];
    let wrapper = prefix
        .rfind("#text(")
        .expect("the counter is wrapped in its run's text properties");
    assert!(
        prefix[wrapper..].contains("size: 8pt"),
        "the field keeps the run's size, got: {}",
        &prefix[wrapper..]
    );
    assert!(
        prefix[wrapper..].contains("rgb(136, 136, 136)"),
        "the field keeps the run's color"
    );
}

/// An unstyled field stays a bare counter, so documents that never style their
/// page numbers are unchanged.
#[test]
fn test_unstyled_page_number_field_stays_bare() {
    use crate::ir::{HFInline, HeaderFooter, HeaderFooterParagraph};

    let doc = make_doc(vec![Page::Flow(FlowPage {
        first_header: None,
        even_pages: None,
        first_footer: None,
        size: PageSize::default(),
        margins: Margins::default(),
        content: vec![make_paragraph("Body")],
        header: None,
        footer: Some(HeaderFooter {
            shapes: Vec::new(),
            distance_from_edge: None,
            sheet_print_scale: None,
            paragraphs: vec![HeaderFooterParagraph {
                style: ParagraphStyle::default(),
                elements: vec![HFInline::PageNumber(TextStyle::default())],
                border: None,
                border_space: None,
                sheet_section_is_rich: false,
                frame: None,
            }],
            ..HeaderFooter::default()
        }),
        columns: None,
        line_grid_pitch: None,
        line_grid_snaps_lines: false,
        line_grid_snaps_cell_lines: false,
        page_numbering: None,
        page_borders: None,
        line_numbering: None,
        vertical_alignment: None,
    })]);

    let output = generate_typst(&doc).unwrap();
    assert!(
        output
            .source
            .contains(r#"#context counter(page).display("1")"#)
    );
    assert!(
        !output.source.contains("#text()[#counter"),
        "no empty text wrapper"
    );
}

#[test]
fn test_section_page_numbering_updates_the_counter_and_its_numerals() {
    // Word restarts the counter at the section boundary and renders the
    // numerals w:fmt names; Typst counts from the document start in decimal
    // unless told otherwise (issue #582).
    let Page::Flow(mut flow) = make_flow_page(vec![make_paragraph("front matter")]) else {
        unreachable!()
    };
    flow.footer = Some(crate::ir::HeaderFooter {
        shapes: Vec::new(),
        paragraphs: vec![crate::ir::HeaderFooterParagraph {
            style: ParagraphStyle::default(),
            elements: vec![HFInline::PageNumber(TextStyle::default())],
            border: None,
            border_space: None,
            sheet_section_is_rich: false,
            frame: None,
        }],
        distance_from_edge: None,
        sheet_print_scale: None,
        ..HeaderFooter::default()
    });
    flow.page_numbering = Some(crate::ir::PageNumbering {
        start: Some(1),
        format: crate::ir::PageNumberFormat::LowerRoman,
        first_page_parity: None,
    });

    let output = generate_typst(&make_doc(vec![Page::Flow(flow)])).unwrap();

    assert!(
        output.source.contains("#counter(page).update(1)"),
        "the section restarts the counter: {}",
        output.source
    );
    assert!(
        output
            .source
            .contains(r#"#context numbering("i", o2p-page-number())"#),
        "the PAGE field renders the section's numerals: {}",
        output.source
    );
}

#[test]
fn test_contents_block_emits_an_outline_at_its_declared_depth() {
    // The entries, their page numbers, and the leaders between them all come
    // from where the headings land, which only the layout knows (issue #576).
    let doc = make_doc(vec![make_flow_page(vec![
        Block::TableOfContents(crate::ir::TableOfContents::Headings { depth: 3 }),
        Block::Paragraph(Paragraph {
            style: ParagraphStyle {
                heading_level: Some(1),
                ..ParagraphStyle::default()
            },
            runs: vec![Run {
                text: "1. 개요".to_string(),
                style: TextStyle::default(),
                href: None,
                footnote: None,
                inline_box: None,
            }],
        }),
    ])]);

    let output = generate_typst(&doc).unwrap();
    assert!(
        output.source.contains("query(<o2p-toc>)") && output.source.contains("level <= 3"),
        "the contents block resolves against the document's headings, to its          declared depth: {}",
        output.source
    );
    assert!(
        output
            .source
            .contains("#metadata((level: 1, text: \"1. 개요\""),
        "each heading drops the plain text its entry is built from: {}",
        output.source
    );
}

#[test]
fn test_caption_list_queries_the_captions_it_collects() {
    // A caption is not a heading, so Typst's outline cannot reach it. Each one
    // drops an invisible marker as it is laid out and the list queries those,
    // so both the entries and their page numbers come from the layout
    // (issue #576).
    let doc = make_doc(vec![make_flow_page(vec![
        Block::TableOfContents(crate::ir::TableOfContents::Captions {
            identifier: "Figure".to_string(),
        }),
        Block::Caption(crate::ir::Caption {
            identifier: "Figure".to_string(),
            entry_text: "변환 파이프라인".to_string(),
            paragraph: Paragraph {
                style: ParagraphStyle::default(),
                runs: vec![Run {
                    text: "그림 1  변환 파이프라인".to_string(),
                    style: TextStyle::default(),
                    href: None,
                    footnote: None,
                    inline_box: None,
                }],
            },
        }),
    ])]);

    let output = generate_typst(&doc).unwrap();
    assert!(
        output
            .source
            .contains("#metadata[변환 파이프라인]<o2p-seq-Figure>"),
        "the caption carries the marker its list queries: {}",
        output.source
    );
    assert!(
        output.source.contains("query(<o2p-seq-Figure>)")
            && output.source.contains("let target = entry.location()")
            && output.source.contains("counter(page).at(target)"),
        "the list resolves each entry's page from where it landed: {}",
        output.source
    );
    // The caption's own runs still render; the auto-space marker sits between
    // its number and the Korean that follows, which is why this looks for the
    // two halves rather than the joined string. Each Korean eojeol carries the
    // frame that keeps it whole across a line break (issue #626), so the
    // rendered halves are matched in that form while the list entry, built
    // from `#metadata`, keeps the plain string.
    assert!(
        output.source.contains("#box[그림] 1")
            && output.source.contains("#box[변환] #box[파이프라인]")
            && output.source.contains("#metadata[변환 파이프라인]"),
        "the caption still renders as itself, beside its list entry: {}",
        output.source
    );
}

#[test]
fn test_a_caption_identifier_outside_ascii_still_labels() {
    // A `SEQ` name may be written in any script; a Typst label may not.
    let doc = make_doc(vec![make_flow_page(vec![Block::TableOfContents(
        crate::ir::TableOfContents::Captions {
            identifier: "표".to_string(),
        },
    )])]);

    let output = generate_typst(&doc).unwrap();
    assert!(
        output.source.contains("query(<o2p-seq--d45c>)"),
        "the identifier reduces to label characters: {}",
        output.source
    );
}

/// Word numbers a contents entry the way the section it points into numbers
/// its pages, so an entry landing in roman-numbered front matter reads `i`
/// rather than `1` (issue #605). The format travels with the layout, because
/// only the layout knows which section an entry resolved into.
#[test]
fn test_contents_entries_number_in_the_target_sections_format() {
    use crate::ir::{PageNumberFormat, PageNumbering};

    let front_matter = Page::Flow(FlowPage {
        first_header: None,
        even_pages: None,
        first_footer: None,
        size: PageSize::default(),
        margins: Margins::default(),
        content: vec![
            Block::TableOfContents(crate::ir::TableOfContents::Headings { depth: 3 }),
            Block::Paragraph(Paragraph {
                style: ParagraphStyle {
                    heading_level: Some(1),
                    ..ParagraphStyle::default()
                },
                runs: vec![Run {
                    text: "적용 범위".to_string(),
                    style: TextStyle::default(),
                    href: None,
                    footnote: None,
                    inline_box: None,
                }],
            }),
        ],
        header: None,
        footer: None,
        columns: None,
        line_grid_pitch: None,
        line_grid_snaps_lines: false,
        line_grid_snaps_cell_lines: false,
        page_borders: None,
        line_numbering: None,
        vertical_alignment: None,
        page_numbering: Some(PageNumbering {
            start: Some(1),
            format: PageNumberFormat::LowerRoman,
            first_page_parity: None,
        }),
    });
    let body = Page::Flow(FlowPage {
        first_header: None,
        even_pages: None,
        first_footer: None,
        size: PageSize::default(),
        margins: Margins::default(),
        content: vec![Block::Paragraph(Paragraph {
            style: ParagraphStyle {
                heading_level: Some(1),
                ..ParagraphStyle::default()
            },
            runs: vec![Run {
                text: "1. 개요".to_string(),
                style: TextStyle::default(),
                href: None,
                footnote: None,
                inline_box: None,
            }],
        })],
        header: None,
        footer: None,
        columns: None,
        line_grid_pitch: None,
        line_grid_snaps_lines: false,
        line_grid_snaps_cell_lines: false,
        page_borders: None,
        line_numbering: None,
        vertical_alignment: None,
        page_numbering: Some(PageNumbering {
            start: Some(1),
            format: PageNumberFormat::Decimal,
            first_page_parity: None,
        }),
    });

    let output = generate_typst(&make_doc(vec![front_matter, body])).unwrap();

    assert!(
        output.source.contains("state(\"o2p-page-format\""),
        "the section's numeral format is recorded where the layout can read it back: {}",
        output.source
    );
    assert!(
        output.source.contains("o2p-page-format.update(\"i\")"),
        "the roman front matter records its format: {}",
        output.source
    );
    assert!(
        output.source.contains("o2p-page-format.update(\"1\")"),
        "the decimal body records its own: {}",
        output.source
    );
    assert!(
        output.source.contains("show outline.entry"),
        "the outline renders each entry's number through the recorded format: {}",
        output.source
    );
}

/// A caption list is numbered the same way a heading outline is: an entry
/// pointing at a table in roman-numbered front matter reads `i`, not `1`
/// (issue #605). The list builds its own rows, so it has to read the format
/// back at the entry's location just as the outline rule does.
#[test]
fn test_caption_list_numbers_in_the_target_sections_format() {
    use crate::ir::{Caption, PageNumberFormat, PageNumbering};

    let page = Page::Flow(FlowPage {
        first_header: None,
        even_pages: None,
        first_footer: None,
        size: PageSize::default(),
        margins: Margins::default(),
        content: vec![
            Block::TableOfContents(crate::ir::TableOfContents::Captions {
                identifier: "표".to_string(),
            }),
            Block::Caption(Caption {
                identifier: "표".to_string(),
                entry_text: "문서 서지 정보".to_string(),
                paragraph: Paragraph {
                    style: ParagraphStyle::default(),
                    runs: vec![Run {
                        text: "표 1 문서 서지 정보".to_string(),
                        style: TextStyle::default(),
                        href: None,
                        footnote: None,
                        inline_box: None,
                    }],
                },
            }),
        ],
        header: None,
        footer: None,
        columns: None,
        line_grid_pitch: None,
        line_grid_snaps_lines: false,
        line_grid_snaps_cell_lines: false,
        page_borders: None,
        line_numbering: None,
        vertical_alignment: None,
        page_numbering: Some(PageNumbering {
            start: Some(1),
            format: PageNumberFormat::LowerRoman,
            first_page_parity: None,
        }),
    });

    let output = generate_typst(&make_doc(vec![page])).unwrap();

    assert!(
        output.source.contains("o2p-page-format.at(target)"),
        "the caption list reads the format back at each entry's location: {}",
        output.source
    );
    assert!(
        !output.source.contains("#entry_page]"),
        "the raw page count no longer reaches the row: {}",
        output.source
    );
}

/// A footer whose run names an East Asian face, otherwise identical to
/// [`arial`]'s.
#[cfg(not(target_arch = "wasm32"))]
fn malgun(size_pt: f64) -> TextStyle {
    TextStyle {
        font_family: Some("Malgun Gothic".to_string()),
        font_size: Some(size_pt),
        ..TextStyle::default()
    }
}

/// Build a one-section document whose footer holds a single run, at
/// `w:pgMar/@w:footer` = 35.40pt on A4.
#[cfg(not(target_arch = "wasm32"))]
fn doc_with_footer_run(text: &str, style: TextStyle) -> Document {
    doc_with_spaced_footer_run(text, style, None)
}

/// The same footer, with the paragraph's resolved `w:spacing w:after` stated.
#[cfg(not(target_arch = "wasm32"))]
fn doc_with_spaced_footer_run(
    text: &str,
    style: TextStyle,
    space_after_pt: Option<f64>,
) -> Document {
    use crate::ir::HeaderFooter;

    let mut paragraph = header_text_paragraph(text, style);
    paragraph.style.space_after = space_after_pt;

    make_doc(vec![Page::Flow(FlowPage {
        first_header: None,
        even_pages: None,
        first_footer: None,
        size: PageSize::default(),
        margins: Margins {
            top: 62.35,
            bottom: 62.35,
            left: 70.85,
            right: 70.85,
        },
        content: vec![make_paragraph("Body")],
        header: None,
        footer: Some(HeaderFooter {
            shapes: Vec::new(),
            distance_from_edge: Some(35.4),
            sheet_print_scale: None,
            paragraphs: vec![paragraph],
            ..HeaderFooter::default()
        }),
        columns: None,
        line_grid_pitch: None,
        line_grid_snaps_lines: false,
        line_grid_snaps_cell_lines: false,
        page_numbering: None,
        page_borders: None,
        line_numbering: None,
        vertical_alignment: None,
    })])
}

#[cfg(not(target_arch = "wasm32"))]
/// Word reserves the footer's last paragraph's own `w:spacing w:after` between
/// its last line and the `w:footer` anchor, so a stated gap lifts the whole
/// band by exactly that much.
///
/// `tests/fixtures/docx/unit_test_headers.docx` states no `w:pPrDefault`, so
/// its footer resolves Word's built-in `Normal` `w:after="160"` = 8pt; the
/// native export puts that footer baseline 46.56pt above the page bottom
/// against the 38.54pt an unreserved band produces — the gap is that 8pt
/// (issue #1195).
#[test]
fn test_footer_band_reserves_the_last_paragraph_space_after() {
    let unreserved: f64 = baselines_of(
        &doc_with_spaced_footer_run("- 1 -", arial(8.0), Some(0.0)),
        "- 1 -",
    )[0];

    for reserved_pt in [8.0, 16.0] {
        let baseline: f64 = baselines_of(
            &doc_with_spaced_footer_run("- 1 -", arial(8.0), Some(reserved_pt)),
            "- 1 -",
        )[0];
        assert!(
            (unreserved - baseline - reserved_pt).abs() < 0.01,
            "a {reserved_pt}pt `w:after` must lift the footer by {reserved_pt}pt: \
             {unreserved}pt unreserved against {baseline}pt reserved"
        );
    }
}

#[cfg(not(target_arch = "wasm32"))]
/// A story stating no gap at all — every non-DOCX footer, whose paragraphs
/// carry no `w:spacing` — keeps the band it always had.
#[test]
fn test_footer_band_without_a_stated_space_after_is_unchanged() {
    let unstated: f64 = baselines_of(
        &doc_with_spaced_footer_run("- 1 -", arial(8.0), None),
        "- 1 -",
    )[0];
    let zero: f64 = baselines_of(
        &doc_with_spaced_footer_run("- 1 -", arial(8.0), Some(0.0)),
        "- 1 -",
    )[0];

    assert!(
        (unstated - zero).abs() < 0.01,
        "an unstated gap must seat the band where a zero one does: \
         {unstated}pt against {zero}pt"
    );
}

#[cfg(not(target_arch = "wasm32"))]
/// The footer's last baseline is one line-box descent above the `w:footer`
/// edge, and that descent is the resolved face's — not a constant.
///
/// The three golden mocks 01, 02 and 03 differ in their `footer1.xml` only in
/// `w:rFonts`, and Word moves the footer baseline with the font: 804.72pt for
/// Arial against 802.80pt for Malgun Gothic. Typst's `bottom-edge:
/// "descender"` is nearly right for Arial and 2.10pt wrong for Malgun Gothic,
/// so a test that pinned only one font would have passed throughout
/// (issue #630).
///
/// Needs a Korean face to say anything: where none is installed — the Linux CI
/// runner is one — the East Asian side has no metrics, the band keeps the
/// renderer's own seat, and there is no font-driven difference to measure. The
/// emission itself is covered unconditionally by
/// [`test_footer_band_states_its_own_bottom_edge`].
#[test]
fn test_footer_baseline_follows_its_own_font_descent() {
    if crate::render::pdf::font_line_metrics_em("Malgun Gothic").is_none() {
        return;
    }

    let latin: f64 = baselines_of(&doc_with_footer_run("- 1 -", arial(8.0)), "- 1 -")[0];
    let east_asian: f64 = baselines_of(&doc_with_footer_run("- 1 -", malgun(8.0)), "- 1 -")[0];

    assert!(
        east_asian < latin,
        "an East Asian footer carries more below its baseline, so it must sit \
         higher than the Arial one: Malgun {east_asian}pt against Arial {latin}pt"
    );
    // Word's own gap between the two, from the exports named above.
    let gap: f64 = latin - east_asian;
    assert!(
        (gap - 1.92).abs() < 0.35,
        "Word separates the two footers by 1.92pt; this build separates them by {gap}pt"
    );
}

#[cfg(not(target_arch = "wasm32"))]
/// Triangulation for the emission: the band states the descent itself rather
/// than deferring to the renderer's `"descender"`, which is the *normalised*
/// one and so answers a different question.
///
/// Arial, because every runner resolves it — through Liberation Sans where the
/// face itself is absent — so this half of #630 is pinned everywhere.
#[test]
fn test_footer_band_states_its_own_bottom_edge() {
    let (ascender_em, descender_em, pitch_em) =
        crate::render::pdf::font_line_metrics_em("Arial").expect("Arial metrics should resolve");
    let expected_em: f64 = pitch_em - ascender_em;
    assert!(
        (expected_em - descender_em).abs() < 1e-9,
        "a Latin line's sub-baseline share is its descender; the model changed"
    );

    let source = generate_typst(&doc_with_footer_run("- 1 -", arial(8.0)))
        .expect("document should generate")
        .source;

    assert!(
        !source.contains("bottom-edge: \"descender\""),
        "the footer band must not take the renderer's normalised descender: {source}"
    );
    assert!(
        source.contains(&format!("bottom-edge: -{}em", format_f64(expected_em))),
        "the band must state the face's own {expected_em}em descent: {source}"
    );
    assert!(
        source.contains("footer-descent: 0pt"),
        "the footer origin must stay on the bottom margin line: {source}"
    );
}

/// A header rule is spaced from the line's bottom, not the font's descender.
///
/// Regression for #737: Typst's `"descender"` is its *normalised* descender,
/// 0.199em for Malgun Gothic against the 0.4412em its 1.3x line box actually
/// carries, so a Korean header's rule sat 1.98pt high. The assertion is font
/// independent on purpose — CI's Linux runner has no CJK face, so it checks
/// that the header asks [`word_line_box_descent_em`] rather than that the
/// answer is any particular number.
#[test]
fn a_header_rule_is_spaced_from_the_line_box_bottom() {
    use crate::ir::{BorderSide, CellBorder, HFInline, HeaderFooter, HeaderFooterParagraph};

    let run = Run {
        text: "Minutes".to_string(),
        style: TextStyle::default(),
        href: None,
        footnote: None,
        inline_box: None,
    };
    let paragraph = HeaderFooterParagraph {
        style: ParagraphStyle::default(),
        elements: vec![HFInline::Run(run.clone())],
        border: Some(CellBorder {
            top: None,
            bottom: Some(BorderSide {
                width: 0.5,
                color: Color::new(0xCC, 0xCC, 0xCC),
                style: BorderLineStyle::Solid,
                join: LineJoin::Round,
                cap: LineCap::Flat,
            }),
            left: None,
            right: None,
        }),
        border_space: None,
        sheet_section_is_rich: false,
        frame: None,
    };
    let doc = make_doc(vec![Page::Flow(FlowPage {
        first_header: None,
        even_pages: None,
        first_footer: None,
        size: PageSize::default(),
        margins: Margins::default(),
        content: vec![make_paragraph("Body")],
        header: Some(HeaderFooter {
            shapes: Vec::new(),
            distance_from_edge: None,
            sheet_print_scale: None,
            paragraphs: vec![paragraph],
            ..HeaderFooter::default()
        }),
        footer: None,
        columns: None,
        line_grid_pitch: None,
        line_grid_snaps_lines: false,
        line_grid_snaps_cell_lines: false,
        page_numbering: None,
        page_borders: None,
        line_numbering: None,
        vertical_alignment: None,
    })]);

    let source = generate_typst(&doc).unwrap().source;
    let expected: String = crate::render::typst_gen::text::word_line_box_descent_em(&[run])
        .map(|descent_em| format!("bottom-edge: -{}em", format_f64(descent_em)))
        .unwrap_or_else(|| "bottom-edge: \"descender\"".to_string());
    assert!(
        source.contains(&expected),
        "the header rule must be spaced from the line box bottom ({expected}): {source}"
    );
}

/// A header taller than its band grows the top margin (issue #736).
///
/// The two-line case above was only clamped, so it never reached the body and
/// would pass without this fix. Four 12pt lines into the same 26.95pt band do
/// overflow: before the margin grew, the third and fourth header lines
/// interleaved with the body text, which the reference export places below all
/// four.
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn a_header_taller_than_its_band_pushes_the_body_down() {
    if crate::render::pdf::font_hhea_ascender_em("Malgun Gothic").is_none() {
        return;
    }
    let line = |text: &str| {
        header_text_paragraph(
            text,
            TextStyle {
                font_family: Some("Malgun Gothic".to_string()),
                east_asian_font_family: Some("Malgun Gothic".to_string()),
                font_size: Some(12.0),
                ..TextStyle::default()
            },
        )
    };
    // 26.95pt of band against four 12pt East Asian lines.
    let doc = doc_with_header(
        Some(35.4),
        62.35,
        vec![
            line("첫째 줄"),
            line("둘째 줄"),
            line("셋째 줄"),
            line("넷째 줄"),
        ],
    );

    let last_header_baseline: f64 = *baselines_of(&doc, "넷째 줄")
        .last()
        .expect("the fourth header line is placed");
    let first_body_baseline: f64 = *baselines_of(&doc, "Body")
        .first()
        .expect("the body's first line is placed");
    assert!(
        last_header_baseline < first_body_baseline,
        "the fourth header line sits at {last_header_baseline}pt, at or past \
         the body's first baseline at {first_body_baseline}pt — the top margin \
         did not grow"
    );
    // And the growth is real rather than the body merely starting late.
    assert!(
        first_body_baseline > 62.35,
        "the body must be pushed past the declared 62.35pt top margin, got \
         {first_body_baseline}pt"
    );
}

/// The first body baseline under a 12pt Arial header in a 36pt band.
///
/// `w:top` 72pt and `w:header` 36pt leave the header 36pt of band, and three
/// single-spaced 12pt Arial lines (13.8pt each, 41.4pt) already overflow it, so
/// every variant below grows the margin and the body's first baseline moves
/// with the header's height point for point.
#[cfg(not(target_arch = "wasm32"))]
fn body_baseline_below_arial_header(paragraphs: Vec<crate::ir::HeaderFooterParagraph>) -> f64 {
    let doc = doc_with_header(Some(36.0), 72.0, paragraphs);
    *baselines_of(&doc, "Body")
        .first()
        .expect("the body's first line is placed")
}

#[cfg(not(target_arch = "wasm32"))]
fn arial_header_lines(texts: &[&str]) -> Vec<crate::ir::HeaderFooterParagraph> {
    texts
        .iter()
        .map(|text| header_text_paragraph(text, arial(12.0)))
        .collect()
}

/// A header paragraph that wraps grows the margin by every line it takes.
///
/// Word starts the body at `max(w:top, w:header + header height)`, and the
/// header's height counts the lines a paragraph wraps to, not the paragraphs.
/// So one paragraph that wraps to three lines reaches exactly as far down as
/// three one-line paragraphs of the same face: same line pitch, same count.
/// Counting the wrapped paragraph as one line left its 27.6pt fitting the
/// 36pt band, and the third header line overprinted the body.
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn a_wrapped_header_paragraph_grows_the_margin_by_its_lines() {
    let three_paragraphs: f64 =
        body_baseline_below_arial_header(arial_header_lines(&["Header", "Header", "Header"]));

    // About ten "Header " words fit the 453.58pt column, so 25 take three
    // lines; the count is asserted below rather than assumed.
    let wrapping: String = "Header ".repeat(25);
    let wrapped_doc = doc_with_header(Some(36.0), 72.0, arial_header_lines(&[wrapping.trim_end()]));
    let wrapped_lines: usize = baselines_of(&wrapped_doc, "Header").len();
    assert_eq!(
        wrapped_lines, 3,
        "the header paragraph must wrap to three lines"
    );
    let one_wrapped_paragraph: f64 =
        body_baseline_below_arial_header(arial_header_lines(&[wrapping.trim_end()]));

    assert!(
        (one_wrapped_paragraph - three_paragraphs).abs() < 0.01,
        "a paragraph wrapping to three lines must push the body as far as three \
         one-line paragraphs: {one_wrapped_paragraph}pt against {three_paragraphs}pt"
    );
}

/// A header paragraph whose `w:spacing w:lineRule="exact"` states its line.
#[cfg(not(target_arch = "wasm32"))]
fn exact_header_paragraph(
    text: &str,
    style: TextStyle,
    line_pt: f64,
) -> crate::ir::HeaderFooterParagraph {
    let mut paragraph = header_text_paragraph(text, style);
    paragraph.style.line_spacing = Some(crate::ir::LineSpacing::Exact(line_pt));
    paragraph
}

/// The top margin of the single flow page `doc_with_header` builds.
#[cfg(not(target_arch = "wasm32"))]
fn header_top_margin_pt(
    header_distance_pt: f64,
    top_margin_pt: f64,
    paragraphs: Vec<crate::ir::HeaderFooterParagraph>,
) -> f64 {
    let doc = doc_with_header(Some(header_distance_pt), top_margin_pt, paragraphs);
    let Page::Flow(page) = &doc.pages[0] else {
        panic!("the helper creates a flow page");
    };
    flow_page_top_margins_pt(page, &page.size, None, false).0
}

/// An exact header line taller than its band starts the body below that line.
///
/// Word lays an exact line out at its stated height whatever the face, so the
/// body starts at `w:header` plus that height. docxide-pdf's
/// `first-header-no-minimum-control` states a 160pt exact line 6pt below the
/// page top, and Word's reference starts the body at 166pt where the natural
/// line left it on the 36pt margin. The face cannot change this, so a run
/// without a resolvable family reserves the same line.
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn an_exact_header_line_taller_than_its_band_grows_the_margin_to_that_line() {
    for (distance_pt, line_pt, style) in [
        (6.0, 160.0, arial(12.0)),
        (10.0, 100.0, arial(8.0)),
        (6.0, 160.0, TextStyle::default()),
    ] {
        let margin_pt: f64 = header_top_margin_pt(
            distance_pt,
            36.0,
            vec![exact_header_paragraph("Header", style.clone(), line_pt)],
        );
        assert!(
            (margin_pt - (distance_pt + line_pt)).abs() < 0.001,
            "a {line_pt}pt exact line {distance_pt}pt below the page top must start \
             the body at {}pt, got {margin_pt}pt for {style:?}",
            distance_pt + line_pt
        );
    }
}

/// An exact header line that fits its band leaves the declared margin alone.
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn an_exact_header_line_that_fits_its_band_leaves_the_margin() {
    let margin_pt: f64 = header_top_margin_pt(
        6.0,
        36.0,
        vec![exact_header_paragraph("Header", arial(12.0), 12.0)],
    );
    assert!(
        (margin_pt - 36.0).abs() < 0.001,
        "a 12pt exact line inside a 30pt band must keep the 36pt margin, got {margin_pt}pt"
    );
}

/// Every wrapped line of an exact paragraph takes the stated height, and an
/// unstated paragraph after it keeps its face's natural line.
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn an_exact_header_paragraph_reserves_each_line_it_takes() {
    let natural_line_pt: Option<f64> =
        crate::render::typst_gen::text::word_line_advance_pt(&[Run {
            text: "Header".to_string(),
            style: arial(12.0),
            href: None,
            footnote: None,
            inline_box: None,
        }]);
    let Some(natural_line_pt) = natural_line_pt else {
        return; // the face is unavailable on this runner
    };
    // About ten "Header " words fit the 453.58pt column, so 25 take three
    // lines; the count is asserted below rather than assumed.
    let wrapping: String = "Header ".repeat(25);
    let wrapped_doc = doc_with_header(Some(6.0), 36.0, arial_header_lines(&[wrapping.trim_end()]));
    assert_eq!(
        baselines_of(&wrapped_doc, "Header").len(),
        3,
        "the header paragraph must wrap to three lines"
    );

    let wrapped_margin_pt: f64 = header_top_margin_pt(
        6.0,
        36.0,
        vec![exact_header_paragraph(
            wrapping.trim_end(),
            arial(12.0),
            40.0,
        )],
    );
    assert!(
        (wrapped_margin_pt - (6.0 + 3.0 * 40.0)).abs() < 0.001,
        "three 40pt exact lines must start the body at 126pt, got {wrapped_margin_pt}pt"
    );

    let mixed_margin_pt: f64 = header_top_margin_pt(
        6.0,
        36.0,
        vec![
            exact_header_paragraph("Exact", arial(12.0), 100.0),
            header_text_paragraph("Natural", arial(12.0)),
        ],
    );
    assert!(
        (mixed_margin_pt - (6.0 + 100.0 + natural_line_pt)).abs() < 0.001,
        "a 100pt exact line over a natural {natural_line_pt}pt one must start the \
         body at {}pt, got {mixed_margin_pt}pt",
        6.0 + 100.0 + natural_line_pt
    );
}

/// One Arial paragraph in a table cell.
#[cfg(not(target_arch = "wasm32"))]
fn arial_cell_paragraph(text: &str, size_pt: f64) -> Block {
    Block::Paragraph(Paragraph {
        style: ParagraphStyle::default(),
        runs: vec![Run {
            text: text.to_string(),
            style: arial(size_pt),
            href: None,
            footnote: None,
            inline_box: None,
        }],
    })
}

/// A table cell holding these blocks.
#[cfg(not(target_arch = "wasm32"))]
fn header_table_cell(content: Vec<Block>) -> crate::ir::TableCell {
    crate::ir::TableCell {
        content,
        ..crate::ir::TableCell::default()
    }
}

/// A header table of these rows over `column_widths`, with Word's 43-twip
/// top and bottom cell margins from the lesson plan in issue #2250, placed at
/// `w:header` as the parser resolves it.
#[cfg(not(target_arch = "wasm32"))]
fn header_table(
    rows: Vec<crate::ir::TableRow>,
    column_widths: Vec<f64>,
    header_distance_pt: f64,
    flows_in_story: bool,
) -> crate::ir::HeaderFooterShape {
    use crate::ir::{
        FrameAnchor, HeaderFooterFrame, HeaderFooterShape, HeaderFooterShapeContent, Insets,
    };

    let width_pt: f64 = column_widths.iter().sum();
    HeaderFooterShape {
        content: HeaderFooterShapeContent::Table(crate::ir::Table {
            rows,
            column_widths,
            default_cell_padding: Some(Insets {
                top: 2.15,
                right: 2.15,
                bottom: 2.15,
                left: 2.15,
            }),
            ..crate::ir::Table::default()
        }),
        frame: HeaderFooterFrame {
            x: Some(70.85),
            y: Some(header_distance_pt),
            width: Some(width_pt),
            height: None,
            horizontal_anchor: FrameAnchor::Page,
            vertical_anchor: FrameAnchor::Page,
            horizontal_align: None,
            vertical_align: None,
            inset_left: 0.0,
            inset_right: 0.0,
            inset_top: 0.0,
            text_clip_height: None,
            bottom_offset: None,
            wraps_text: true,
            anchor_paragraph_index: None,
        },
        width: width_pt,
        height: 0.0,
        behind_text: true,
        story_position: flows_in_story.then_some(0),
    }
}

/// A table row of these cells with no declared height.
#[cfg(not(target_arch = "wasm32"))]
fn auto_header_table_row(cells: Vec<crate::ir::TableCell>) -> crate::ir::TableRow {
    crate::ir::TableRow {
        cells,
        height: None,
        minimum_height: None,
        cant_split: false,
    }
}

/// The top margin of a one-section page whose header holds this table above
/// these paragraphs.
#[cfg(not(target_arch = "wasm32"))]
fn header_table_top_margin_pt(
    header_distance_pt: f64,
    top_margin_pt: f64,
    table: crate::ir::HeaderFooterShape,
    paragraphs: Vec<crate::ir::HeaderFooterParagraph>,
    continuation_page: bool,
) -> f64 {
    let mut doc = doc_with_header(Some(header_distance_pt), top_margin_pt, paragraphs);
    let Page::Flow(page) = &mut doc.pages[0] else {
        panic!("the helper creates a flow page");
    };
    page.header
        .as_mut()
        .expect("the helper creates a header")
        .shapes
        .push(table);
    flow_page_top_margins_pt(page, &page.size, None, continuation_page).0
}

/// Word's natural line for Arial at this size, or `None` where the face is
/// unavailable on the runner.
#[cfg(not(target_arch = "wasm32"))]
fn arial_natural_line_pt(size_pt: f64) -> Option<f64> {
    crate::render::typst_gen::text::word_line_advance_pt(&[Run {
        text: "Header".to_string(),
        style: arial(size_pt),
        href: None,
        footnote: None,
        inline_box: None,
    }])
}

/// A table in a header's flow starts the body below its rows.
///
/// Word stacks a top-level header table with the story's paragraphs, so the
/// body starts at `w:header` plus the table plus the paragraphs after it. A
/// docxide-pdf lesson plan states `w:top` = `w:header` = 36pt and opens its
/// header with a one-row table of 12pt lines and 43-twip cell margins; Word
/// draws the row's bottom border 19.03pt below `w:header` and starts the body
/// below it, where main started the body as if the table were not there
/// (issue #2250). Each row takes its tallest cell's lines and margins.
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn a_header_table_in_the_story_flow_starts_the_body_below_its_rows() {
    let Some(line_pt) = arial_natural_line_pt(12.0) else {
        return; // the face is unavailable on this runner
    };
    let row_pt: f64 = 2.15 + line_pt + 2.15;
    let one_line_row = || {
        auto_header_table_row(vec![
            header_table_cell(vec![arial_cell_paragraph("District", 12.0)]),
            header_table_cell(vec![arial_cell_paragraph("Isla", 12.0)]),
        ])
    };

    let one_row_pt: f64 = header_table_top_margin_pt(
        36.0,
        36.0,
        header_table(vec![one_line_row()], vec![100.0, 200.0], 36.0, true),
        Vec::new(),
        false,
    );
    assert!(
        (one_row_pt - (36.0 + row_pt)).abs() < 0.001,
        "a one-row table at a 36pt `w:header` must start the body at {}pt, got {one_row_pt}pt",
        36.0 + row_pt
    );

    let two_rows_pt: f64 = header_table_top_margin_pt(
        36.0,
        36.0,
        header_table(
            vec![one_line_row(), one_line_row()],
            vec![100.0, 200.0],
            36.0,
            true,
        ),
        Vec::new(),
        false,
    );
    assert!(
        (two_rows_pt - (36.0 + 2.0 * row_pt)).abs() < 0.001,
        "two rows must start the body at {}pt, got {two_rows_pt}pt",
        36.0 + 2.0 * row_pt
    );

    // The tallest cell sizes the row: two paragraphs beside one.
    let two_paragraph_cell_pt: f64 = header_table_top_margin_pt(
        36.0,
        36.0,
        header_table(
            vec![auto_header_table_row(vec![
                header_table_cell(vec![
                    arial_cell_paragraph("Judgment", 12.0),
                    arial_cell_paragraph("Application", 12.0),
                ]),
                header_table_cell(vec![arial_cell_paragraph("1", 12.0)]),
            ])],
            vec![200.0, 100.0],
            36.0,
            true,
        ),
        Vec::new(),
        false,
    );
    assert!(
        (two_paragraph_cell_pt - (36.0 + 4.3 + 2.0 * line_pt)).abs() < 0.001,
        "a cell of two one-line paragraphs must start the body at {}pt, got \
         {two_paragraph_cell_pt}pt",
        36.0 + 4.3 + 2.0 * line_pt
    );

    // The paragraphs after the table follow it.
    let table_then_line_pt: f64 = header_table_top_margin_pt(
        36.0,
        36.0,
        header_table(vec![one_line_row()], vec![100.0, 200.0], 36.0, true),
        vec![header_text_paragraph("Header", arial(12.0))],
        false,
    );
    assert!(
        (table_then_line_pt - (36.0 + row_pt + line_pt)).abs() < 0.001,
        "a table over a 12pt line must start the body at {}pt, got {table_then_line_pt}pt",
        36.0 + row_pt + line_pt
    );
}

/// A cell paragraph that wraps takes a line for each line it wraps to.
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn a_wrapping_header_table_cell_reserves_each_line() {
    let Some(line_pt) = arial_natural_line_pt(12.0) else {
        return; // the face is unavailable on this runner
    };
    let (Some(word_em), Some(space_em)) = (
        crate::render::pdf::text_advance_em("Arial", false, "Header"),
        crate::render::pdf::text_advance_em("Arial", false, " "),
    ) else {
        return;
    };
    // Two words and their space fit the cell's text width; a third does not,
    // so six words take three lines.
    let text_width_pt: f64 = (2.5 * word_em + 1.5 * space_em) * 12.0;
    let margin_pt: f64 = header_table_top_margin_pt(
        36.0,
        36.0,
        header_table(
            vec![auto_header_table_row(vec![header_table_cell(vec![
                arial_cell_paragraph(&["Header"; 6].join(" "), 12.0),
            ])])],
            vec![text_width_pt + 4.3],
            36.0,
            true,
        ),
        Vec::new(),
        false,
    );
    assert!(
        (margin_pt - (36.0 + 4.3 + 3.0 * line_pt)).abs() < 0.001,
        "six words wrapping two to a line must start the body at {}pt, got {margin_pt}pt",
        36.0 + 4.3 + 3.0 * line_pt
    );
}

/// A page field in a header cell measures as a numeral, as a story
/// paragraph's field does, so the cell still wraps where its words do. The
/// field's marker has no glyph, and measuring it left the whole cell at one
/// line (issue #2338).
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn a_header_table_cell_measures_its_page_field_as_a_numeral() {
    let Some(line_pt) = arial_natural_line_pt(12.0) else {
        return; // the face is unavailable on this runner
    };
    let (Some(word_em), Some(space_em)) = (
        crate::render::pdf::text_advance_em("Arial", false, "Header"),
        crate::render::pdf::text_advance_em("Arial", false, " "),
    ) else {
        return;
    };
    let text_width_pt: f64 = (2.5 * word_em + 1.5 * space_em) * 12.0;
    for marker in [
        crate::ir::PAGE_NUMBER_FIELD_CHAR,
        crate::ir::TOTAL_PAGES_FIELD_CHAR,
    ] {
        // Five words and the field: three lines, the last `Header 1`.
        let text: String = format!("{} {marker}", ["Header"; 5].join(" "));
        let margin_pt: f64 = header_table_top_margin_pt(
            36.0,
            36.0,
            header_table(
                vec![auto_header_table_row(vec![header_table_cell(vec![
                    arial_cell_paragraph(&text, 12.0),
                ])])],
                vec![text_width_pt + 4.3],
                36.0,
                true,
            ),
            Vec::new(),
            false,
        );
        assert!(
            (margin_pt - (36.0 + 4.3 + 3.0 * line_pt)).abs() < 0.001,
            "{text:?} must start the body at {}pt, got {margin_pt}pt",
            36.0 + 4.3 + 3.0 * line_pt
        );
    }
}

/// A row's `w:trHeight` sizes it as Word does: an `atLeast` floor only when
/// it is taller than the row's lines, an `exact` height always.
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn a_header_table_row_takes_its_floor_or_its_exact_height() {
    let Some(line_pt) = arial_natural_line_pt(12.0) else {
        return; // the face is unavailable on this runner
    };
    let content_pt: f64 = 2.15 + line_pt + 2.15;
    for (minimum_height, height, expected_row_pt) in [
        (Some(40.0), None, 40.0),
        (Some(5.0), None, content_pt),
        (None, Some(8.0), 8.0),
        (None, Some(30.0), 30.0),
    ] {
        let mut row = auto_header_table_row(vec![header_table_cell(vec![arial_cell_paragraph(
            "District", 12.0,
        )])]);
        row.minimum_height = minimum_height;
        row.height = height;
        let margin_pt: f64 = header_table_top_margin_pt(
            36.0,
            36.0,
            header_table(vec![row], vec![200.0], 36.0, true),
            Vec::new(),
            false,
        );
        assert!(
            (margin_pt - (36.0 + expected_row_pt)).abs() < 0.001,
            "a row with floor {minimum_height:?} and exact height {height:?} must start \
             the body at {}pt, got {margin_pt}pt",
            36.0 + expected_row_pt
        );
    }
}

/// A header table inside its band leaves `w:top` alone, and a table that
/// `w:tblpPr` positions outside the flow reserves nothing in it.
///
/// docxide-pdf's `case105` header table fits its 43.65pt band, and Word and
/// main start its body within 1pt of each other.
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn a_header_table_inside_its_band_or_out_of_the_flow_leaves_the_margin() {
    let row = || {
        auto_header_table_row(vec![header_table_cell(vec![arial_cell_paragraph(
            "District", 12.0,
        )])])
    };
    let fitting_pt: f64 = header_table_top_margin_pt(
        28.35,
        72.0,
        header_table(vec![row()], vec![200.0], 28.35, true),
        Vec::new(),
        false,
    );
    assert!(
        (fitting_pt - 72.0).abs() < 0.001,
        "a one-line table in a 43.65pt band must keep the 72pt margin, got {fitting_pt}pt"
    );

    let positioned_pt: f64 = header_table_top_margin_pt(
        36.0,
        36.0,
        header_table(vec![row(), row()], vec![200.0], 36.0, false),
        Vec::new(),
        false,
    );
    assert!(
        (positioned_pt - 36.0).abs() < 0.001,
        "a positioned table must not grow the margin, got {positioned_pt}pt"
    );
}

/// The default header's table lowers the pages that show it, not the first page of a
/// `w:titlePg` section. Microsoft's Initials resume template puts a 147.6pt exact-row table
/// in its default header and has no first-page story, so its one page starts at the 43.2pt
/// margin (issue #2216).
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn a_first_page_without_the_default_header_table_starts_at_its_own_margin() {
    let mut row = auto_header_table_row(vec![header_table_cell(vec![arial_cell_paragraph(
        "Banner", 12.0,
    )])]);
    row.height = Some(147.6);
    let mut doc = doc_with_header(Some(28.8), 43.2, Vec::new());
    let Page::Flow(page) = &mut doc.pages[0] else {
        panic!("the helper creates a flow page");
    };
    page.header
        .as_mut()
        .expect("the helper creates a header")
        .shapes
        .push(header_table(vec![row], vec![200.0], 28.8, true));
    page.first_header = Some(crate::ir::HeaderFooter {
        paragraphs: Vec::new(),
        distance_from_edge: Some(28.8),
        sheet_print_scale: None,
        shapes: Vec::new(),
        ..HeaderFooter::default()
    });
    let (margin_pt, first_page_pt) = flow_page_top_margins_pt(page, &page.size, None, false);
    assert!(
        (margin_pt - 176.4).abs() < 0.001 && (first_page_pt + 133.2).abs() < 0.001,
        "the default pages start at 28.8 + 147.6pt and the first at 43.2pt, got {margin_pt}pt \
         and {first_page_pt}pt"
    );
}

/// A continuous section's later pages reserve a flow table the same way its
/// first page does: as rows of the story, not as an overlay whose declared
/// height crosses the margin (issue #1995's rule for positioned shapes).
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn a_continuation_page_reserves_a_flow_header_table_as_the_first_page_does() {
    let Some(line_pt) = arial_natural_line_pt(12.0) else {
        return; // the face is unavailable on this runner
    };
    // The 14pt floor puts the declared table 24..38pt down, across the 36pt
    // margin, while its line makes the row 2.15 + line + 2.15 tall.
    let expected_pt: f64 = 24.0 + (2.15 + line_pt + 2.15) + line_pt;
    let margins_pt: Vec<f64> = [false, true]
        .into_iter()
        .map(|continuation_page| {
            let mut row =
                auto_header_table_row(vec![header_table_cell(vec![arial_cell_paragraph(
                    "District", 12.0,
                )])]);
            row.minimum_height = Some(14.0);
            let mut table = header_table(vec![row], vec![200.0], 24.0, true);
            table.height = 14.0;
            header_table_top_margin_pt(
                24.0,
                36.0,
                table,
                vec![header_text_paragraph("Header", arial(12.0))],
                continuation_page,
            )
        })
        .collect();
    for margin_pt in &margins_pt {
        assert!(
            (margin_pt - expected_pt).abs() < 0.001,
            "a section's first and continuation pages must both start the body at \
             {expected_pt}pt: {margins_pt:?}"
        );
    }
}

/// Word's baseline for an exact line, as a share of the line below its top.
#[cfg(not(target_arch = "wasm32"))]
const WORD_EXACT_LINE_BASELINE_SHARE: f64 = 0.8;

/// An exact header line seats its baseline four fifths of the way down.
///
/// Word puts the baseline of a `w:lineRule="exact"` line 0.8 of the stated
/// height below the line's top, whatever the face and whether the line is
/// taller or shorter than the face's own. docxide-pdf's
/// `first-header-no-minimum-control` and `first-header-small-control` set
/// Aptos 12pt in a 160pt and a 12pt line, and Word seats it 128.08pt and
/// 9.50pt below `w:header`; the 12pt line is shorter than Aptos's 14.65pt
/// natural line. The drawn story gave the line no box and seated it one face
/// ascent down, 12.83pt, whatever the height (issue #2214).
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn an_exact_header_line_seats_its_baseline_at_four_fifths_of_the_line() {
    for (distance_pt, line_pt, style) in [
        (6.0, 160.0, arial(12.0)),
        (6.0, 12.0, arial(12.0)),
        (20.0, 40.0, arial(8.0)),
        (10.0, 30.0, TextStyle::default()),
    ] {
        let doc = doc_with_header(
            Some(distance_pt),
            36.0,
            vec![exact_header_paragraph("Header", style.clone(), line_pt)],
        );
        let baseline_pt: f64 = *baselines_of(&doc, "Header")
            .first()
            .expect("the header line is placed");
        let expected_pt: f64 = distance_pt + WORD_EXACT_LINE_BASELINE_SHARE * line_pt;
        assert!(
            (baseline_pt - expected_pt).abs() < 0.05,
            "a {line_pt}pt exact line {distance_pt}pt below the page top must seat \
             its baseline at {expected_pt}pt, got {baseline_pt}pt for {style:?}"
        );
    }
}

/// Exact header lines advance by their stated heights, and a natural line
/// beside them keeps Word's own ascent and advance.
///
/// Word stacks each line box under the one before it: an exact line is its
/// stated height with the baseline at 0.8 of it, and an unstated line is the
/// face's natural line with the baseline one line ascent down.
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn exact_header_lines_advance_by_their_stated_heights() {
    let Some(natural_line_pt) = natural_header_line_pt(arial(12.0)) else {
        return; // the face is unavailable on this runner
    };
    let ascent_pt: f64 = 12.0 * arial_header_line_ascent_em();
    let share: f64 = WORD_EXACT_LINE_BASELINE_SHARE;
    // About ten "Header " words fit the 453.58pt column, so 25 take three
    // lines; the expectations below count them.
    let wrapping: String = "Header ".repeat(25);
    let wrapped_lines = |top_pt: f64| -> Vec<f64> {
        (0..3)
            .map(|line| top_pt + 40.0 * line as f64 + share * 40.0)
            .collect()
    };
    let mut centred = exact_header_paragraph("Second", arial(12.0), 20.0);
    centred.style.alignment = Some(Alignment::Center);

    type Expected = Vec<(&'static str, Vec<f64>)>;
    let stories: [(&str, Vec<crate::ir::HeaderFooterParagraph>, Expected); 5] = [
        (
            "a wrapped exact paragraph",
            vec![exact_header_paragraph(
                wrapping.trim_end(),
                arial(12.0),
                40.0,
            )],
            vec![("Header", wrapped_lines(6.0))],
        ),
        (
            "two exact paragraphs, the second centred",
            vec![exact_header_paragraph("First", arial(12.0), 30.0), centred],
            vec![
                ("First", vec![6.0 + share * 30.0]),
                ("Second", vec![36.0 + share * 20.0]),
            ],
        ),
        (
            "an exact line over a natural one",
            vec![
                exact_header_paragraph("Exact", arial(12.0), 100.0),
                header_text_paragraph("Natural", arial(12.0)),
            ],
            vec![
                ("Exact", vec![6.0 + share * 100.0]),
                ("Natural", vec![106.0 + ascent_pt]),
            ],
        ),
        (
            "a natural line over an exact one",
            vec![
                header_text_paragraph("Natural", arial(12.0)),
                exact_header_paragraph("Exact", arial(12.0), 50.0),
            ],
            vec![
                ("Natural", vec![6.0 + ascent_pt]),
                ("Exact", vec![6.0 + natural_line_pt + share * 50.0]),
            ],
        ),
        (
            "a natural line over a wrapped exact paragraph",
            vec![
                header_text_paragraph("Natural", arial(12.0)),
                exact_header_paragraph(wrapping.trim_end(), arial(12.0), 40.0),
            ],
            vec![
                ("Natural", vec![6.0 + ascent_pt]),
                ("Header", wrapped_lines(6.0 + natural_line_pt)),
            ],
        ),
    ];
    for (label, paragraphs, expectations) in stories {
        let doc = doc_with_header(Some(6.0), 36.0, paragraphs);
        for (text, expected) in expectations {
            let baselines: Vec<f64> = baselines_of(&doc, text);
            assert!(
                baselines.len() == expected.len()
                    && baselines
                        .iter()
                        .zip(&expected)
                        .all(|(baseline, expected)| (baseline - expected).abs() < 0.05),
                "{label}: {text:?} must sit at {expected:?}, got {baselines:?}"
            );
        }
    }
}

/// An at-least header line keeps its face's line unless the floor is higher.
///
/// `w:lineRule="atLeast"` states a minimum, so a 12pt floor under Arial's
/// 13.8pt line changes nothing: the baseline stays one line ascent down, where
/// the exact rule would put it at 9.6pt, whether or not an exact line elsewhere
/// draws the story as line boxes. A higher floor adds the difference above the
/// baseline, so the next line moves down by it once (issue #2285).
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn an_at_least_header_line_grows_above_its_baseline() {
    let ascent_pt: f64 = 12.0 * arial_header_line_ascent_em();
    let natural_line_pt: f64 = 12.0 * crate::render::pdf::font_line_metrics_em("Arial").unwrap().2;
    let at_least = |text: &str, floor_pt: f64| {
        let mut paragraph = header_text_paragraph(text, arial(12.0));
        paragraph.style.line_spacing = Some(crate::ir::LineSpacing::AtLeast(floor_pt));
        paragraph
    };
    for (label, paragraphs, expected_pt) in [
        ("alone", vec![at_least("Floor", 12.0)], 6.0 + ascent_pt),
        (
            "under an exact line",
            vec![
                exact_header_paragraph("Exact", arial(12.0), 30.0),
                at_least("Floor", 12.0),
            ],
            36.0 + ascent_pt,
        ),
        (
            "under a floor of 24pt",
            vec![at_least("Floor", 24.0)],
            6.0 + 24.0 - natural_line_pt + ascent_pt,
        ),
        (
            "in the line after a floor of 24pt",
            vec![at_least("Upper", 24.0), at_least("Floor", 12.0)],
            30.0 + ascent_pt,
        ),
    ] {
        let doc = doc_with_header(Some(6.0), 36.0, paragraphs);
        let baseline_pt: f64 = *baselines_of(&doc, "Floor")
            .first()
            .expect("the at-least line is placed");
        assert!(
            (baseline_pt - expected_pt).abs() < 0.05,
            "{label}: the at-least line must sit at {expected_pt}pt, got {baseline_pt}pt"
        );
    }
}

/// docxide-pdf `first-header-no-minimum-control` and
/// `first-header-small-control`, unmodified: Word's references seat the
/// first-page header's `Header` at 134.08pt and 15.50pt, 0.8 of its 160pt and
/// 12pt exact line below the 6pt `w:header` (issue #2214).
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn exact_first_page_header_lines_sit_on_words_baselines() {
    let fixtures: [(&[u8], f64); 2] = [
        (
            include_bytes!("../../../../tests/fixtures/docx/docxide/first_header_exact_line.docx"),
            134.08,
        ),
        (
            include_bytes!(
                "../../../../tests/fixtures/docx/docxide/first_header_small_control.docx"
            ),
            15.50,
        ),
    ];
    for (fixture, word_baseline_pt) in fixtures {
        let baseline_pt: f64 = docx_fixture_baseline_pt(fixture, 0, "Header");
        assert!(
            (baseline_pt - word_baseline_pt).abs() < 0.15,
            "`Header` must sit on Word's {word_baseline_pt}pt baseline, got {baseline_pt}pt"
        );
    }
}

/// A header paragraph with no content, whose paragraph mark resolves to `mark`.
#[cfg(not(target_arch = "wasm32"))]
fn empty_header_paragraph(mark: TextStyle) -> crate::ir::HeaderFooterParagraph {
    let mut paragraph = header_text_paragraph("", TextStyle::default());
    paragraph.elements.clear();
    paragraph.style.paragraph_mark_text_style = Some(Box::new(mark));
    paragraph
}

/// Word's single line for a header line set in `style`, or `None` where the
/// face is unavailable on this runner.
#[cfg(not(target_arch = "wasm32"))]
fn natural_header_line_pt(style: TextStyle) -> Option<f64> {
    crate::render::typst_gen::text::word_line_advance_pt(&[Run {
        text: "Header".to_string(),
        style,
        href: None,
        footnote: None,
        inline_box: None,
    }])
}

#[cfg(not(target_arch = "wasm32"))]
fn times(size_pt: f64) -> TextStyle {
    TextStyle {
        font_family: Some("Times New Roman".to_string()),
        font_size: Some(size_pt),
        ..TextStyle::default()
    }
}

/// An empty header paragraph takes one line of its paragraph mark's face.
///
/// Word lays out a paragraph with no runs as one line sized from its mark, so
/// three header lines and a trailing empty paragraph reach one mark line
/// further than the three lines alone. Two scraped docxide-pdf specifications
/// with that header, three Calibri 11pt lines over an empty paragraph whose
/// mark is Times New Roman 11pt in one and 12pt in the other, have Word start
/// the body 1.25pt apart: the difference between those two lines. The mark's
/// own face sets the line, not the text's. Main measured no height at all once
/// a paragraph was empty, and the body overprinted the third header line.
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn a_trailing_empty_header_paragraph_reserves_its_mark_line() {
    let Some(text_line_pt) = natural_header_line_pt(arial(12.0)) else {
        return; // the face is unavailable on this runner
    };
    for mark_size_pt in [11.0, 12.0, 20.0] {
        let Some(mark_line_pt) = natural_header_line_pt(times(mark_size_pt)) else {
            return;
        };
        let mut paragraphs = arial_header_lines(&["One", "Two", "Three"]);
        paragraphs.push(empty_header_paragraph(times(mark_size_pt)));
        let margin_pt: f64 = header_top_margin_pt(36.0, 72.0, paragraphs);
        let expected_pt: f64 = 36.0 + 3.0 * text_line_pt + mark_line_pt;
        assert!(
            (margin_pt - expected_pt).abs() < 0.001,
            "three {text_line_pt}pt lines and a {mark_size_pt}pt empty mark \
             ({mark_line_pt}pt) 36pt below the page top must start the body at \
             {expected_pt}pt, got {margin_pt}pt"
        );
    }
}

/// A header holding nothing but empty paragraphs still reserves their lines.
///
/// A scraped docxide-pdf procurement contract states `w:top` and `w:header`
/// both 36pt over a header part with one empty paragraph, and Word starts the
/// body one line lower than main did; a scraped job description whose header
/// is two empty paragraphs lowers it by two.
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn an_empty_header_story_grows_a_margin_it_overflows() {
    let Some(mark_line_pt) = natural_header_line_pt(arial(11.0)) else {
        return;
    };
    for count in [1_usize, 2, 3] {
        let margin_pt: f64 =
            header_top_margin_pt(36.0, 36.0, vec![empty_header_paragraph(arial(11.0)); count]);
        let expected_pt: f64 = 36.0 + count as f64 * mark_line_pt;
        assert!(
            (margin_pt - expected_pt).abs() < 0.001,
            "{count} empty 11pt Arial header paragraphs on the 36pt margin must \
             start the body at {expected_pt}pt, got {margin_pt}pt"
        );
    }
}

/// An empty header paragraph that fits its band leaves the declared margin,
/// which is Word's own default: one empty Header paragraph 36pt below a 72pt
/// margin.
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn an_empty_header_paragraph_inside_its_band_leaves_the_margin() {
    let margin_pt: f64 =
        header_top_margin_pt(36.0, 72.0, vec![empty_header_paragraph(arial(11.0))]);
    assert!(
        (margin_pt - 72.0).abs() < 0.001,
        "an empty 11pt line in a 36pt band must keep the 72pt margin, got {margin_pt}pt"
    );
}

/// An empty paragraph's exact line is its height, whatever its mark's face.
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn an_empty_header_paragraph_reserves_its_exact_line() {
    for mark in [arial(11.0), TextStyle::default()] {
        let mut paragraph = empty_header_paragraph(mark.clone());
        paragraph.style.line_spacing = Some(crate::ir::LineSpacing::Exact(100.0));
        let margin_pt: f64 = header_top_margin_pt(6.0, 36.0, vec![paragraph]);
        assert!(
            (margin_pt - 106.0).abs() < 0.001,
            "a 100pt exact empty line 6pt below the page top must start the body \
             at 106pt, got {margin_pt}pt for {mark:?}"
        );
    }
}

/// Arial 12pt header lines stating `w:spacing` `w:before` and `w:after`.
#[cfg(not(target_arch = "wasm32"))]
fn spaced_arial_header_lines(gaps: &[(f64, f64)]) -> Vec<crate::ir::HeaderFooterParagraph> {
    gaps.iter()
        .map(|(before_pt, after_pt)| {
            let mut paragraph = header_text_paragraph("Header", arial(12.0));
            paragraph.style.space_before = Some(*before_pt);
            paragraph.style.space_after = Some(*after_pt);
            paragraph
        })
        .collect()
}

/// A header's paragraph spacing grows the margin as Word's story lays it out.
///
/// Word for Mac keeps the first header paragraph's `w:before`, collapses each
/// adjacent `w:after`/`w:before` pair to the larger gap, and keeps the last
/// paragraph's `w:after` below its line; the native probes are pinned by
/// [`header_spacing_probe_variants_start_the_body_where_word_does`]. The shift
/// that seats the first baseline adds nothing, so the margin is Word's reach
/// exactly.
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn header_paragraph_spacing_grows_the_margin_as_word_lays_it_out() {
    let Some(line_pt) = natural_header_line_pt(arial(12.0)) else {
        return; // the face is unavailable on this runner
    };
    for (gaps, spacing_pt) in [
        // Each paragraph's after, the last one's included.
        (vec![(0.0, 12.0), (0.0, 12.0), (0.0, 12.0)], 36.0),
        // The first paragraph's before.
        (vec![(6.0, 0.0), (0.0, 0.0), (0.0, 0.0)], 6.0),
        // Adjacent gaps collapse to the larger, whichever side states it.
        (vec![(0.0, 12.0), (6.0, 0.0), (18.0, 0.0)], 30.0),
        (vec![(10.0, 8.0), (20.0, 4.0), (0.0, 7.0)], 41.0),
    ] {
        let margin_pt: f64 = header_top_margin_pt(36.0, 72.0, spaced_arial_header_lines(&gaps));
        let expected_pt: f64 = 36.0 + 3.0 * line_pt + spacing_pt;
        assert!(
            (margin_pt - expected_pt).abs() < 0.001,
            "three {line_pt}pt lines spaced {gaps:?} 36pt below the page top must \
             start the body at {expected_pt}pt, got {margin_pt}pt"
        );
    }
}

/// Spacing that still fits the band leaves the declared margin alone.
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn header_paragraph_spacing_inside_its_band_leaves_the_margin() {
    let margin_pt: f64 = header_top_margin_pt(36.0, 72.0, spaced_arial_header_lines(&[(6.0, 8.0)]));
    assert!(
        (margin_pt - 72.0).abs() < 0.001,
        "a 12pt line with 14pt of spacing in a 36pt band must keep the 72pt \
         margin, got {margin_pt}pt"
    );
}

/// A proportional header line grows the margin by its multiple of the face's
/// natural line, as `w:lineRule="auto"` scales a body line.
///
/// Every line a paragraph wraps to takes the multiple, and so does an empty
/// paragraph's mark line, as the native probes in
/// [`header_multiple_probe_variants_start_the_body_where_word_does`] show.
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn a_proportional_header_line_grows_the_margin_by_its_multiple() {
    let Some(line_pt) = natural_header_line_pt(arial(12.0)) else {
        return; // the face is unavailable on this runner
    };
    let proportional = |mut paragraph: crate::ir::HeaderFooterParagraph, factor: f64| {
        paragraph.style.line_spacing = Some(crate::ir::LineSpacing::Proportional(factor));
        paragraph
    };
    // About ten "Header " words fit the 453.58pt column, so 25 take three
    // lines, as `a_wrapped_header_paragraph_grows_the_margin_by_its_lines`
    // asserts.
    let wrapping: String = "Header ".repeat(25);
    for factor in [1.2, 1.5, 2.0] {
        let three_lines: Vec<crate::ir::HeaderFooterParagraph> =
            arial_header_lines(&["One", "Two", "Three"])
                .into_iter()
                .map(|paragraph| proportional(paragraph, factor))
                .collect();
        let one_wrapped: Vec<crate::ir::HeaderFooterParagraph> =
            arial_header_lines(&[wrapping.trim_end()])
                .into_iter()
                .map(|paragraph| proportional(paragraph, factor))
                .collect();
        let expected_pt: f64 = 36.0 + 3.0 * line_pt * factor;
        for paragraphs in [three_lines, one_wrapped] {
            let margin_pt: f64 = header_top_margin_pt(36.0, 72.0, paragraphs);
            assert!(
                (margin_pt - expected_pt).abs() < 0.001,
                "three {line_pt}pt lines at {factor}x 36pt below the page top must \
                 start the body at {expected_pt}pt, got {margin_pt}pt"
            );
        }
    }

    let Some(mark_line_pt) = natural_header_line_pt(arial(11.0)) else {
        return;
    };
    for factor in [1.5, 2.0] {
        let margin_pt: f64 = header_top_margin_pt(
            36.0,
            36.0,
            vec![proportional(empty_header_paragraph(arial(11.0)), factor); 2],
        );
        let expected_pt: f64 = 36.0 + 2.0 * mark_line_pt * factor;
        assert!(
            (margin_pt - expected_pt).abs() < 0.001,
            "two empty 11pt Arial lines at {factor}x on the 36pt margin must start \
             the body at {expected_pt}pt, got {margin_pt}pt"
        );
    }
}

/// The body follows the header's spacing in the compiled layout, point for
/// point once Word's reach sets the margin: 6pt more after each of three
/// paragraphs lowers the body by 18pt.
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn header_paragraph_spacing_lowers_the_compiled_body() {
    if natural_header_line_pt(arial(12.0)).is_none() {
        return;
    }
    let body_below = |after_pt: f64| {
        body_baseline_below_arial_header(spaced_arial_header_lines(&[(0.0, after_pt); 3]))
    };
    let (twelve_pt, eighteen_pt) = (body_below(12.0), body_below(18.0));
    assert!(
        (eighteen_pt - twelve_pt - 18.0).abs() < 0.01,
        "6pt more after each of three header paragraphs must lower the body by \
         18pt: {twelve_pt}pt then {eighteen_pt}pt"
    );
}

/// The first body baseline of a native Word probe's base fixture, with its
/// header paragraphs varied by `vary` as the probe's one-factor XML patch
/// varies them, or `None` where Arial does not shape the body.
#[cfg(not(target_arch = "wasm32"))]
fn probe_body_baseline_pt(
    fixture: &[u8],
    vary: impl FnOnce(&mut [crate::ir::HeaderFooterParagraph]),
) -> Option<f64> {
    let (mut document, _warnings) = crate::parser::Parser::parse(
        &crate::parser::docx::DocxParser,
        fixture,
        &crate::config::ConvertOptions::default(),
    )
    .expect("the probe base fixture should parse");
    let Page::Flow(page) = &mut document.pages[0] else {
        panic!("the probe base fixture is a flow document");
    };
    vary(
        &mut page
            .header
            .as_mut()
            .expect("the probe base fixture has a default header")
            .paragraphs,
    );
    if !shaped_by(&document, "Body", &["Arial"]) {
        return None; // the face is unavailable on this runner
    }
    baselines_of(&document, "Body").first().copied()
}

/// Word for Mac 16.114 exports of `scripts/probes/issue-2056-header-spacing.json`:
/// three single-spaced Arial 12pt header paragraphs, 36pt below the page top
/// over a 72pt `w:top`, with one paragraph's `w:spacing` varied per export
/// (issue #2056). Word puts the body's first baseline on its 0.24pt grid, so
/// each must land within one grid step.
///
/// The variants settle the spacing rule: the first `w:before` is kept, an
/// adjacent 12pt `w:after` against a 6, 12 or 18pt `w:before` gives 12, 12 and
/// 18pt (never their sum), and the last paragraph's `w:after` is reserved below
/// it. A 1.5 or 0.5 multiple on every paragraph scales each 13.8pt line; at
/// 0.5 Word's story fits its band and the body returns to the 72pt `w:top`,
/// which the story drawn as Word's line boxes now matches (issue #2062). In the
/// zero-spacing control the body follows the flowed story directly (issue
/// #2065).
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn header_spacing_probe_variants_start_the_body_where_word_does() {
    let fixture: &[u8] =
        include_bytes!("../../../../tests/fixtures/docx/issue-2056-header-spacing.docx");
    type Vary = fn(&mut [crate::ir::HeaderFooterParagraph]);
    let variants: [(&str, Vary, f64); 11] = [
        ("control", |_| {}, 88.56),
        (
            "first-before-120",
            |p| p[0].style.space_before = Some(6.0),
            94.56,
        ),
        (
            "first-after-240",
            |p| p[0].style.space_after = Some(12.0),
            100.56,
        ),
        (
            "second-before-240",
            |p| p[1].style.space_before = Some(12.0),
            100.56,
        ),
        (
            "last-after-240",
            |p| p[2].style.space_after = Some(12.0),
            100.56,
        ),
        (
            "last-after-480",
            |p| p[2].style.space_after = Some(24.0),
            112.56,
        ),
        (
            "first-after-240-second-before-120",
            |p| {
                p[0].style.space_after = Some(12.0);
                p[1].style.space_before = Some(6.0);
            },
            100.56,
        ),
        (
            "first-after-240-second-before-240",
            |p| {
                p[0].style.space_after = Some(12.0);
                p[1].style.space_before = Some(12.0);
            },
            100.56,
        ),
        (
            "first-after-240-second-before-360",
            |p| {
                p[0].style.space_after = Some(12.0);
                p[1].style.space_before = Some(18.0);
            },
            106.56,
        ),
        (
            "line-360-auto",
            |p| {
                for paragraph in p {
                    paragraph.style.line_spacing = Some(crate::ir::LineSpacing::Proportional(1.5));
                }
            },
            109.44,
        ),
        (
            "line-120-auto",
            |p| {
                for paragraph in p {
                    paragraph.style.line_spacing = Some(crate::ir::LineSpacing::Proportional(0.5));
                }
            },
            83.28,
        ),
    ];
    for (name, vary, word_pt) in variants {
        let Some(baseline_pt) = probe_body_baseline_pt(fixture, vary) else {
            return;
        };
        assert!(
            (baseline_pt - word_pt).abs() < 0.25,
            "{name}: Word puts the body's first baseline at {word_pt}pt, got {baseline_pt}pt"
        );
    }
}

/// Word for Mac 16.114 exports of `scripts/probes/issue-2056-header-multiples.json`:
/// an Arial 12pt header paragraph wrapping to three lines, two empty
/// paragraphs and a `Last` line, 36pt below the page top over a 72pt `w:top`
/// (issue #2056). A `w:lineRule="auto"` multiple scales every wrapped line and
/// each empty paragraph's mark line, below 1 as well as above, and an empty
/// paragraph keeps its `w:after`. Each first body baseline must land within one
/// step of Word's 0.24pt grid.
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn header_multiple_probe_variants_start_the_body_where_word_does() {
    let fixture: &[u8] =
        include_bytes!("../../../../tests/fixtures/docx/issue-2056-header-multiples.docx");
    type Vary = fn(&mut [crate::ir::HeaderFooterParagraph]);
    fn scale(paragraph: &mut crate::ir::HeaderFooterParagraph, factor: f64) {
        paragraph.style.line_spacing = Some(crate::ir::LineSpacing::Proportional(factor));
    }
    let variants: [(&str, Vary, f64); 7] = [
        ("control", |_| {}, 130.08),
        ("wrapped-line-360-auto", |p| scale(&mut p[0], 1.5), 150.72),
        ("wrapped-line-120-auto", |p| scale(&mut p[0], 0.5), 109.44),
        (
            "empty-line-360-auto",
            |p| {
                p[1..3]
                    .iter_mut()
                    .for_each(|paragraph| scale(paragraph, 1.5))
            },
            143.76,
        ),
        (
            "empty-line-120-auto",
            |p| {
                p[1..3]
                    .iter_mut()
                    .for_each(|paragraph| scale(paragraph, 0.5))
            },
            116.16,
        ),
        (
            "empty-after-240",
            |p| {
                p[1..3]
                    .iter_mut()
                    .for_each(|paragraph| paragraph.style.space_after = Some(12.0));
            },
            154.08,
        ),
        ("last-line-360-auto", |p| scale(&mut p[3], 1.5), 137.04),
    ];
    for (name, vary, word_pt) in variants {
        let Some(baseline_pt) = probe_body_baseline_pt(fixture, vary) else {
            return;
        };
        assert!(
            (baseline_pt - word_pt).abs() < 0.25,
            "{name}: Word puts the body's first baseline at {word_pt}pt, got {baseline_pt}pt"
        );
    }
}

/// The tracked `last-after-480` probe export, unmodified: Word keeps the last
/// header paragraph's 24pt `w:after` above the body and puts its first
/// baseline at 112.56pt, where main left it at 91.31pt (issue #2056).
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn a_last_header_paragraphs_space_after_lowers_the_body_as_word_does() {
    let fixture: &[u8] =
        include_bytes!("../../../../tests/fixtures/docx/issue-2056-header-last-after.docx");
    let Some(baseline_pt) = probe_body_baseline_pt(fixture, |_| {}) else {
        return;
    };
    assert!(
        (baseline_pt - 112.56).abs() < 0.25,
        "Word puts the body's first baseline at 112.56pt, got {baseline_pt}pt"
    );
}

/// Once a trailing empty paragraph grows the band, the header's first baseline
/// takes Word's full ascent seat instead of a clamped one.
///
/// The band shift that seats it used to be capped at the room the band left
/// below the drawn story. In a 28.8pt band, three 12pt lines left none, so
/// the first line sat on the compiler's cap-height seat: in the scraped
/// specification with `w:top` 64.8pt, 3.47pt above Word's. A story that grows
/// the margin is not clamped now (issue #2216).
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn a_trailing_empty_header_paragraph_leaves_room_for_the_first_line_seat() {
    if natural_header_line_pt(arial(12.0)).is_none() {
        return;
    }
    let mut paragraphs = arial_header_lines(&["One", "Two", "Three"]);
    paragraphs.push(empty_header_paragraph(arial(12.0)));
    let doc = doc_with_header(Some(36.0), 64.8, paragraphs);
    let first_baseline_pt: f64 = *baselines_of(&doc, "One")
        .first()
        .expect("the first header line is placed");
    let expected_pt: f64 = 36.0 + 12.0 * arial_header_line_ascent_em();
    assert!(
        (first_baseline_pt - expected_pt).abs() < 0.05,
        "the first header baseline must sit one Arial ascent below the 36pt \
         header line at {expected_pt}pt, got {first_baseline_pt}pt"
    );
}

/// docxide-pdf `first-header-no-minimum-control`, unmodified: Word starts the
/// body below the first-page header's 160pt exact line.
///
/// Its reference export puts the Arial 12pt `Before` baseline at 177.35pt,
/// one Arial line ascent below the 166pt line bottom, where main kept it on
/// the 36pt margin at 47.26pt.
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn an_exact_first_page_header_line_pushes_the_body_below_it() {
    let fixture: &[u8] =
        include_bytes!("../../../../tests/fixtures/docx/docxide/first_header_exact_line.docx");
    let (document, _warnings) = crate::parser::Parser::parse(
        &crate::parser::docx::DocxParser,
        fixture,
        &crate::config::ConvertOptions::default(),
    )
    .expect("the exact-line header fixture should parse");
    let generated = generate_typst(&document).expect("the fixture should generate");
    let runs: Vec<crate::render::pdf::PlacedTextRun> =
        crate::render::pdf::compiled_text_runs(&generated.source, 0)
            .expect("the fixture's first page should compile");
    let before: &crate::render::pdf::PlacedTextRun = runs
        .iter()
        .find(|run| run.text == "Before")
        .expect("the first page should contain the body's first line");
    assert!(
        (before.baseline_pt - 177.35).abs() < 0.5,
        "the body's first baseline must sit one Arial ascent below the 166pt \
         exact header line, where Word puts it at 177.35pt; got {}pt",
        before.baseline_pt
    );
}

/// docxide-pdf `page-header-ordinary-marker`, unmodified: no part of its
/// styles cascade states a `w:sz`, and Word's reference embeds the first-page
/// header and the body as Tahoma 10, where Typst's own 11pt applied
/// (issue #2234).
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn header_and_body_text_with_no_stated_size_are_set_at_ten_point() {
    let fixture: &[u8] =
        include_bytes!("../../../../tests/fixtures/docx/docxide/page_header_ordinary_marker.docx");
    let (document, _warnings) = crate::parser::Parser::parse(
        &crate::parser::docx::DocxParser,
        fixture,
        &crate::config::ConvertOptions::default(),
    )
    .expect("the header marker fixture should parse");
    let generated = generate_typst(&document).expect("the fixture should generate");
    let runs: Vec<crate::render::pdf::PlacedTextRun> =
        crate::render::pdf::compiled_text_runs(&generated.source, 0)
            .expect("the fixture's first page should compile");
    for text in ["HEADER", "Following"] {
        let run: &crate::render::pdf::PlacedTextRun = runs
            .iter()
            .find(|run| run.text.starts_with(text))
            .unwrap_or_else(|| panic!("the first page should contain {text:?}"));
        assert!(
            (run.font_size_pt - 10.0).abs() < 1e-6,
            "{text:?} must be set at Word's 10pt, got {}pt",
            run.font_size_pt
        );
    }
}

/// The same fixture's `Normal` names Tahoma, which Word embeds. A host without
/// Tahoma painted both lines in the default serif, because the name carries no
/// class token and the substitution table did not list it (issue #2235). Both
/// lines must come from Tahoma or one of its sans stand-ins.
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn header_and_body_tahoma_text_paints_in_a_sans_face() {
    const TAHOMA_OR_SANS_STAND_IN: [&str; 6] = [
        "tahoma",
        "liberation sans",
        "arimo",
        "calibri",
        "dejavu sans",
        "helvetica",
    ];
    let fixture: &[u8] =
        include_bytes!("../../../../tests/fixtures/docx/docxide/page_header_ordinary_marker.docx");
    let (document, _warnings) = crate::parser::Parser::parse(
        &crate::parser::docx::DocxParser,
        fixture,
        &crate::config::ConvertOptions::default(),
    )
    .expect("the header marker fixture should parse");
    let generated = generate_typst(&document).expect("the fixture should generate");
    let runs: Vec<crate::render::pdf::PlacedTextRun> =
        crate::render::pdf::compiled_text_runs(&generated.source, 0)
            .expect("the fixture's first page should compile");
    for text in ["HEADER", "Following"] {
        let run: &crate::render::pdf::PlacedTextRun = runs
            .iter()
            .find(|run| run.text.starts_with(text))
            .unwrap_or_else(|| panic!("the first page should contain {text:?}"));
        assert!(
            TAHOMA_OR_SANS_STAND_IN.contains(&run.family.to_lowercase().as_str()),
            "{text:?} must paint in Tahoma or a sans stand-in, got {:?}",
            run.family
        );
    }
}

/// The baseline of the first line on `page` whose text is `text`, in the
/// generated layout of a committed DOCX fixture.
#[cfg(not(target_arch = "wasm32"))]
fn docx_fixture_baseline_pt(fixture: &[u8], page: usize, text: &str) -> f64 {
    let (document, _warnings) = crate::parser::Parser::parse(
        &crate::parser::docx::DocxParser,
        fixture,
        &crate::config::ConvertOptions::default(),
    )
    .expect("the fixture should parse");
    let generated = generate_typst(&document).expect("the fixture should generate");
    let runs: Vec<crate::render::pdf::PlacedTextRun> =
        crate::render::pdf::compiled_text_runs(&generated.source, page)
            .expect("the fixture's page should compile");
    runs.iter()
        .find(|run| run.text == text)
        .unwrap_or_else(|| panic!("page {page} should contain {text:?}; got {runs:?}"))
        .baseline_pt
}

/// docxide-pdf `empty-frame-control`, unmodified: an empty paragraph in a
/// `w:framePr` frame, then "Following paragraph". Word lifts the frame out of
/// the flow, so the following line keeps the first baseline, 85.03pt, where
/// main gave the empty frame a 16.14pt line of its own (issue #2161).
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn an_empty_frame_takes_no_line_before_the_first_body_text() {
    let following: f64 = docx_fixture_baseline_pt(
        include_bytes!("../../../../tests/fixtures/docx/docxide/empty_frame_control.docx"),
        0,
        "Following paragraph",
    );
    assert!(
        (following - 85.03).abs() < 0.5,
        "the first body line must sit on Word's 85.03pt baseline, got {following}pt"
    );
}

/// docxide-pdf `empty-margin-frame-14-two-empty`, unmodified: a table, then
/// three empty paragraphs sharing one `w:framePr`, the last ending the
/// section, then "Public greeting". Word sets the greeting one 16pt line below
/// the table's last line, at 201.80pt, as if the frame were absent; main gave
/// each empty paragraph a line, 34.51pt lower (issue #2231).
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn a_group_of_empty_frames_takes_no_lines_after_a_table() {
    let fixture: &[u8] =
        include_bytes!("../../../../tests/fixtures/docx/docxide/empty_frame_group.docx");
    let greeting: f64 = docx_fixture_baseline_pt(fixture, 0, "Public greeting");
    assert!(
        (greeting - 201.80).abs() < 0.5,
        "the greeting must sit on Word's 201.80pt baseline, got {greeting}pt"
    );
}

/// docxide-pdf `empty-margin-frame-15-two-empty`, unmodified: the same table,
/// empty frame group and greeting as `empty-margin-frame-14-two-empty`, in
/// compatibility mode 15. There Word keeps the frame's box at the top margin,
/// two 10pt Tahoma lines tall, and starts the table below it: "Public left"
/// at 129.30pt and the greeting at 225.83pt, 24pt lower than in mode 14; main
/// left both where mode 14 has them (issue #2231). The box's lines take the
/// height of whichever face stands in for Tahoma, up to about 1.5pt short of
/// Word's two.
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn a_full_width_table_starts_below_an_empty_frames_box() {
    let fixture: &[u8] =
        include_bytes!("../../../../tests/fixtures/docx/docxide/empty_frame_box.docx");
    for (text, word) in [("Public left", 129.30), ("Public greeting", 225.83)] {
        let baseline: f64 = docx_fixture_baseline_pt(fixture, 0, text);
        assert!(
            (baseline - word).abs() < 1.5,
            "{text:?} must sit near Word's {word}pt baseline, got {baseline}pt"
        );
    }
}

/// docxide-pdf `empty-margin-frame-long-prefix`, unmodified: the table of
/// `empty-margin-frame-15-two-empty` with a cell long enough to carry its row
/// onto page 2, where the empty frame group follows it. Word keeps the box at
/// page 2's top margin and starts the carried part of the row below it, at
/// 129.30pt, and the greeting at 644.70pt, while page 1 starts at the top
/// margin, 105.28pt; main started page 2 at the top margin too, 24pt high
/// (issue #2231). The same Tahoma substitute tolerance applies.
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn table_rows_carried_onto_an_empty_frames_box_page_start_below_it() {
    let fixture: &[u8] =
        include_bytes!("../../../../tests/fixtures/docx/docxide/empty_frame_box_carried_rows.docx");
    for (page, text, word) in [
        (0, "Public left", 105.28),
        (1, "Public recipient", 129.30),
        (1, "Public greeting", 644.70),
    ] {
        let baseline: f64 = docx_fixture_baseline_pt(fixture, page, text);
        assert!(
            (baseline - word).abs() < 1.5,
            "{text:?} on page {page} must sit near Word's {word}pt baseline, got {baseline}pt"
        );
    }
}

/// docxide-pdf `cont-first-first-fits`, unmodified: 38 exact 16pt lines, an
/// empty framed paragraph ending the section, and a continuous section whose
/// first paragraph states 24pt before an exact 16pt line. Word puts its
/// baseline 40pt below the last filler line, at 716.95pt; main gave the
/// frame a 16.10pt line and dropped the 24pt, 7.88pt short (issue #2161).
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn a_continuous_section_after_an_empty_framed_mark_keeps_its_space_before() {
    let fixture: &[u8] = include_bytes!(
        "../../../../tests/fixtures/docx/docxide/continuous_framed_section_mark.docx"
    );
    let last_filler: f64 = docx_fixture_baseline_pt(fixture, 0, "Line 38");
    let continued: f64 = docx_fixture_baseline_pt(fixture, 0, "Continued text");
    assert!(
        (continued - last_filler - 40.0).abs() < 0.05,
        "the continuation must advance Word's 40pt from the last filler line, got {}pt",
        continued - last_filler
    );
    assert!(
        (continued - 716.95).abs() < 0.5,
        "the continuation must sit on Word's 716.95pt baseline, got {continued}pt"
    );
}

/// docxide-pdf `cont-first-empty-overflow`, unmodified: 43 exact 16pt lines
/// end 9.9pt above page 1's bottom margin, followed by an empty framed section
/// mark, an empty single-spaced Times New Roman 14pt paragraph and, in a
/// continuous section, "Continued text" on an exact 16pt line. The empty
/// paragraph's line does not fit, so Word opens page 2 with it and sets the
/// text one line below the first baseline, at 100.78pt; main lost the line at
/// page 1's bottom and set the text at about the first baseline, 84.97pt
/// (issue #2253).
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn an_empty_paragraph_overflowing_a_page_opens_the_next_one() {
    let fixture: &[u8] = include_bytes!(
        "../../../../tests/fixtures/docx/docxide/continuous_empty_paragraph_overflow.docx"
    );
    let first_line: f64 = docx_fixture_baseline_pt(fixture, 0, "Line 1");
    let last_filler: f64 = docx_fixture_baseline_pt(fixture, 0, "Line 43");
    let continued: f64 = docx_fixture_baseline_pt(fixture, 1, "Continued text");
    assert!(
        (last_filler - 756.98).abs() < 0.5,
        "the last filler line must stay on Word's 756.98pt baseline, got {last_filler}pt"
    );
    assert!(
        (continued - first_line - 16.0).abs() < 0.5,
        "the continuation must sit one empty line, Word's 16pt, below the first baseline, got {}pt",
        continued - first_line
    );
    assert!(
        (continued - 100.78).abs() < 0.5,
        "the continuation must sit on Word's 100.78pt baseline, got {continued}pt"
    );
}

/// docxide-pdf `cont-first-text-overflow`, unmodified: 42 exact 16pt lines,
/// an empty framed section mark, and a continuous section opening with
/// "Continued text", 24pt before an exact 16pt line, which no longer fits on
/// page one. Word opens page two with it 24pt below the first baseline, at
/// 108.78pt (its page one's "Line 1" sits at 84.78pt); main dropped the gap
/// at the page top and set it at 84.97pt (issue #2255).
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn a_continuous_section_opening_the_next_page_keeps_its_space_before() {
    let fixture: &[u8] =
        include_bytes!("../../../../tests/fixtures/docx/docxide/continuous_text_overflow.docx");
    let first_line: f64 = docx_fixture_baseline_pt(fixture, 0, "Line 1");
    let continued: f64 = docx_fixture_baseline_pt(fixture, 1, "Continued text");
    assert!(
        (continued - first_line - 24.0).abs() < 0.05,
        "the continuation must sit its 24pt before below the first baseline, got {}pt",
        continued - first_line
    );
    assert!(
        (continued - 108.78).abs() < 0.5,
        "the continuation must sit on Word's 108.78pt baseline, got {continued}pt"
    );
}

/// docxide-pdf `cont-first-text-overflow` and `cont-first-empty-overflow`,
/// unmodified, against the `cont-first-first-fits` control. Each continuous
/// second section states `w:titlePg` and links section one's "FIRST HEADER"
/// and "DEFAULT HEADER". In the first two its opening paragraph, "Continued
/// text" or an empty line, no longer fits on page one, and Word's page two
/// shows "FIRST HEADER". In the control it fits, so page one is that
/// section's first page and Word's page two shows "DEFAULT HEADER". Main
/// printed "DEFAULT HEADER" on all three (issue #2254).
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn a_continuous_section_opening_the_next_page_shows_its_first_page_header_there() {
    let page_two_text = |fixture: &[u8]| -> Vec<String> {
        let (document, _warnings) = crate::parser::Parser::parse(
            &crate::parser::docx::DocxParser,
            fixture,
            &crate::config::ConvertOptions::default(),
        )
        .expect("the fixture should parse");
        let generated = generate_typst(&document).expect("the fixture should generate");
        crate::render::pdf::compiled_text_runs(&generated.source, 1)
            .expect("the fixture's page two should compile")
            .into_iter()
            .map(|run| run.text)
            .collect()
    };
    for (name, fixture) in [
        (
            "continuous_text_overflow",
            &include_bytes!(
                "../../../../tests/fixtures/docx/docxide/continuous_text_overflow.docx"
            )[..],
        ),
        (
            "continuous_empty_paragraph_overflow",
            &include_bytes!(
                "../../../../tests/fixtures/docx/docxide/continuous_empty_paragraph_overflow.docx"
            )[..],
        ),
    ] {
        let page_two: Vec<String> = page_two_text(fixture);
        assert!(
            page_two.iter().any(|text| text == "FIRST HEADER")
                && page_two.iter().any(|text| text == "Continued text")
                && !page_two.iter().any(|text| text == "DEFAULT HEADER"),
            "{name}: Word's page two shows the first-page header, got {page_two:?}"
        );
    }
    let control: Vec<String> = page_two_text(include_bytes!(
        "../../../../tests/fixtures/docx/docxide/continuous_framed_section_mark.docx"
    ));
    assert!(
        control.iter().any(|text| text == "DEFAULT HEADER")
            && !control.iter().any(|text| text == "FIRST HEADER"),
        "the control's page two shows the default header, got {control:?}"
    );
}

/// docxide-pdf `page-header-ordinary-marker`, unmodified: the first section
/// is one bare section mark, and a continuous section holds "Following
/// section". The mark is the first block of its section, so Word lays it out
/// as a Tahoma 10 line (12.07pt) and sets the text's baseline at 94.03pt,
/// where main dropped the mark and set it at 81.38pt (issue #2232). A sans
/// stand-in's own 10pt line is up to about 1.2pt shorter than Tahoma's.
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn an_empty_section_mark_opening_its_section_takes_a_line() {
    let following: f64 = docx_fixture_baseline_pt(
        include_bytes!("../../../../tests/fixtures/docx/docxide/page_header_ordinary_marker.docx"),
        0,
        "Following section",
    );
    assert!(
        (following - 94.03).abs() < 1.5,
        "the text after the mark's line must sit near Word's 94.03pt baseline, got {following}pt"
    );
}

/// docxide-pdf `paragraph-offset-frame-no-frame`, unmodified: the second
/// section holds an empty paragraph with 12pt before, an empty paragraph and
/// an empty Times New Roman 14pt section mark with 4pt after; a continuous
/// section then opens with an empty paragraph and "Dear recipient". Word
/// gives the mark no height and sets "Dear recipient" at 162.30pt, where main
/// kept the mark's 16.1pt line and its 4pt after (issue #2232).
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn an_empty_section_mark_after_other_blocks_takes_no_line() {
    let dear: f64 = docx_fixture_baseline_pt(
        include_bytes!("../../../../tests/fixtures/docx/docxide/spaced_section_mark.docx"),
        0,
        "Dear recipient",
    );
    assert!(
        (dear - 162.30).abs() < 0.5,
        "the text after the mark must sit on Word's 162.30pt baseline, got {dear}pt"
    );
}

/// docxide-pdf `section-mark-after-table-inline-compat15` and `-compat14`,
/// unmodified: an inline two-line table, an empty 1.5-line section mark, and
/// a continuous section opening with "Public greeting". In compatibility mode
/// 15, Word keeps the mark's line and sets the greeting at 141.30pt; in mode
/// 14 it drops the line and sets the greeting right below the table, at
/// 117.28pt, where main kept the line (issue #2232).
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn an_empty_section_mark_after_an_inline_table_takes_a_line_only_in_mode_15() {
    let cases: [(&str, &[u8], f64); 2] = [
        (
            "mode 15",
            include_bytes!(
                "../../../../tests/fixtures/docx/docxide/section_mark_after_inline_table.docx"
            ),
            141.30,
        ),
        (
            "mode 14",
            include_bytes!(
                "../../../../tests/fixtures/docx/docxide/section_mark_after_inline_table_compat14.docx"
            ),
            117.28,
        ),
    ];
    for (mode, fixture, word_baseline) in cases {
        let greeting: f64 = docx_fixture_baseline_pt(fixture, 0, "Public greeting");
        assert!(
            (greeting - word_baseline).abs() < 0.5,
            "in {mode}, the greeting must sit on Word's {word_baseline}pt baseline, got {greeting}pt"
        );
    }
}

/// docxide-pdf `section-mark-after-table-float-compat15`, unmodified: the
/// inline-table case with a full-width `w:tblpPr` table. Word drops the
/// mark's line, and the table still keeps the next section's text off its
/// extent: "Public greeting" sits right below it at 117.28pt. Main kept the
/// line, below the table, and set the greeting at 141.47pt; dropping the line
/// alone painted the greeting over the table (issues #2232, #2369).
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn a_continuous_section_after_a_floating_table_starts_below_it() {
    let greeting: f64 = docx_fixture_baseline_pt(
        include_bytes!(
            "../../../../tests/fixtures/docx/docxide/section_mark_after_floating_table.docx"
        ),
        0,
        "Public greeting",
    );
    assert!(
        (greeting - 117.28).abs() < 0.5,
        "the greeting must sit on Word's 117.28pt baseline below the table, got {greeting}pt"
    );
}

/// `page_header_ordinary_marker.docx`, docxide-pdf's
/// `page-header-ordinary-marker`, sets two Tahoma 10 lines where Word puts
/// them: `HEADER 1` at 38.25pt and `Following section` at 94.03pt below the
/// page top, read with `mutool draw -F stext` from the Microsoft Word export
/// docxide-pdf ships as the case's `reference.pdf`. A host without Tahoma paints them in Liberation
/// Sans, and laying them out on Liberation Sans's metrics too put them 0.52pt
/// and 1.15pt high (issue #2247). The tolerance is half a pixel at 150 DPI,
/// which still separates the substitute's seat.
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn header_and_body_tahoma_lines_sit_on_words_baselines() {
    const WORD_BASELINES_PT: [(&str, f64); 2] = [("HEADER", 38.25), ("Following", 94.03)];
    let fixture: &[u8] =
        include_bytes!("../../../../tests/fixtures/docx/docxide/page_header_ordinary_marker.docx");
    let (document, _warnings) = crate::parser::Parser::parse(
        &crate::parser::docx::DocxParser,
        fixture,
        &crate::config::ConvertOptions::default(),
    )
    .expect("the header marker fixture should parse");
    let generated = generate_typst(&document).expect("the fixture should generate");
    let runs: Vec<crate::render::pdf::PlacedTextRun> =
        crate::render::pdf::compiled_text_runs(&generated.source, 0)
            .expect("the fixture's first page should compile");
    for (text, word_baseline_pt) in WORD_BASELINES_PT {
        let run: &crate::render::pdf::PlacedTextRun = runs
            .iter()
            .find(|run| run.text.starts_with(text))
            .unwrap_or_else(|| panic!("the first page should contain {text:?}"));
        assert!(
            (run.baseline_pt - word_baseline_pt).abs() <= 0.24,
            "{text:?} must sit on Word's {word_baseline_pt}pt baseline, got {}pt",
            run.baseline_pt
        );
    }
}

/// docxide-pdf's `first-header-small-control` and
/// `first-header-no-minimum-control`, unmodified: packages with no styles
/// part, whose three Arial 12pt body paragraphs state `w:after="0"` but no
/// `w:line`. Word spaces them at its built-in `w:line="278"` multiple, 16pt
/// apart, where single spacing advanced Arial's 13.80pt (issue #2215).
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn body_lines_without_a_styles_part_take_words_built_in_pitch() {
    let fixtures: [(&[u8], [f64; 3]); 2] = [
        (
            include_bytes!(
                "../../../../tests/fixtures/docx/docxide/first_header_small_control.docx"
            ),
            [47.27, 63.27, 79.30],
        ),
        (
            include_bytes!("../../../../tests/fixtures/docx/docxide/first_header_exact_line.docx"),
            [177.35, 193.35, 209.35],
        ),
    ];
    for (fixture, word_baselines_pt) in fixtures {
        let (document, _warnings) = crate::parser::Parser::parse(
            &crate::parser::docx::DocxParser,
            fixture,
            &crate::config::ConvertOptions::default(),
        )
        .expect("the first-page header fixture should parse");
        let generated = generate_typst(&document).expect("the fixture should generate");
        let runs: Vec<crate::render::pdf::PlacedTextRun> =
            crate::render::pdf::compiled_text_runs(&generated.source, 0)
                .expect("the fixture's first page should compile");
        for (text, word_baseline_pt) in ["Before", "Minimum", "Second"]
            .into_iter()
            .zip(word_baselines_pt)
        {
            let run: &crate::render::pdf::PlacedTextRun = runs
                .iter()
                .find(|run| run.text == text)
                .unwrap_or_else(|| panic!("the first page should contain {text:?}"));
            assert!(
                (run.baseline_pt - word_baseline_pt).abs() < 0.5,
                "{text:?} must sit on Word's {word_baseline_pt}pt baseline, got {}pt",
                run.baseline_pt
            );
        }
    }
}

/// An inherited floating header table must leave enough room for a continuous
/// section's first body lines on the page where its rendered break lands.
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn continuous_section_body_starts_below_its_inherited_header_table() {
    let fixture: &[u8] =
        include_bytes!("../../../../tests/fixtures/docx/libreoffice/tdf105688.docx");
    let (document, _warnings) = crate::parser::Parser::parse(
        &crate::parser::docx::DocxParser,
        fixture,
        &crate::config::ConvertOptions::default(),
    )
    .expect("the continuous-section fixture should parse");
    let generated = generate_typst(&document).expect("the fixture should generate");
    let mut page_runs: Vec<crate::render::pdf::PlacedTextRun> =
        crate::render::pdf::compiled_text_runs_with_images(&generated.source, &generated.images, 1)
            .expect("the fixture's second page should compile");
    page_runs.sort_by(|left, right| left.baseline_pt.total_cmp(&right.baseline_pt));

    const HEADER_TABLE_BOTTOM_PT: f64 = 92.16;
    let body_heading: &crate::render::pdf::PlacedTextRun = page_runs
        .iter()
        .find(|run| (run.left_pt - 36.0).abs() < 0.5 && run.text == "Xxxxx")
        .expect("the second page should contain the body heading");
    // A full em above the baseline is a conservative bound for visible glyph ink.
    let body_heading_top_pt: f64 = body_heading.baseline_pt - body_heading.font_size_pt;
    assert!(
        body_heading_top_pt > HEADER_TABLE_BOTTOM_PT,
        "the body heading should start below the inherited header table's {HEADER_TABLE_BOTTOM_PT}pt bottom, got a conservative glyph top of {body_heading_top_pt}pt"
    );

    let next_paragraph: &crate::render::pdf::PlacedTextRun = page_runs
        .iter()
        .find(|run| (run.left_pt - 36.0).abs() < 0.5 && run.text == "Xxxxxx")
        .expect("the second page should contain the next body paragraph");
    let next_paragraph_top_pt: f64 = next_paragraph.baseline_pt - next_paragraph.font_size_pt;
    assert!(
        next_paragraph_top_pt > HEADER_TABLE_BOTTOM_PT,
        "the next body paragraph should also start below the inherited header table, got a conservative glyph top of {next_paragraph_top_pt}pt"
    );
}

#[test]
fn a_page_anchored_header_shape_reserves_space_without_measurable_text_metrics() {
    use crate::ir::{
        FrameAnchor, HeaderFooterFrame, HeaderFooterParagraph, HeaderFooterShape,
        HeaderFooterShapeContent, Shape, ShapeKind,
    };

    let mut document: Document = doc_with_header(
        None,
        36.0,
        vec![HeaderFooterParagraph {
            style: ParagraphStyle::default(),
            elements: Vec::new(),
            border: None,
            border_space: None,
            sheet_section_is_rich: false,
            frame: None,
        }],
    );
    let Page::Flow(page) = &mut document.pages[0] else {
        panic!("the helper creates a flow page");
    };
    page.header
        .as_mut()
        .expect("the helper creates a header")
        .shapes
        .push(HeaderFooterShape {
            content: HeaderFooterShapeContent::Shape(Shape {
                kind: ShapeKind::Rectangle,
                fill: None,
                gradient_fill: None,
                pattern_fill: None,
                stroke: None,
                rotation_deg: None,
                opacity: None,
                stroke_opacity: None,
                shadow: None,
                top_bevel: None,
                description: Default::default(),
            }),
            frame: HeaderFooterFrame {
                x: Some(0.0),
                y: Some(20.0),
                width: Some(100.0),
                height: Some(72.16),
                horizontal_anchor: FrameAnchor::Page,
                vertical_anchor: FrameAnchor::Page,
                horizontal_align: None,
                vertical_align: None,
                inset_left: 0.0,
                inset_right: 0.0,
                inset_top: 0.0,
                text_clip_height: None,
                bottom_offset: None,
                wraps_text: true,
                anchor_paragraph_index: None,
            },
            width: 100.0,
            height: 72.16,
            behind_text: true,
            story_position: None,
        });

    let (top_margin_pt, _) = flow_page_top_margins_pt(page, &page.size, None, true);
    assert!(
        (top_margin_pt - 103.16).abs() < 0.001,
        "a measured page-anchored overlay and the fallback empty line box must be reserved when header text metrics are unavailable, got {top_margin_pt}pt"
    );
}

/// A taller first-page header lowers its page's body too (issues #736, #846).
///
/// The margin that serves the section is the default header's, so measuring
/// only that story would leave a taller `w:titlePg` header overprinting page
/// one.
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn a_taller_first_page_header_also_lowers_the_body() {
    use crate::ir::HeaderFooter;

    if crate::render::pdf::font_hhea_ascender_em("Malgun Gothic").is_none() {
        return;
    }
    let line = |text: &str| {
        header_text_paragraph(
            text,
            TextStyle {
                font_family: Some("Malgun Gothic".to_string()),
                east_asian_font_family: Some("Malgun Gothic".to_string()),
                font_size: Some(12.0),
                ..TextStyle::default()
            },
        )
    };
    // The default story fits its band; only the first-page one overflows.
    let mut doc = doc_with_header(Some(35.4), 62.35, vec![line("한 줄")]);
    let Some(Page::Flow(page)) = doc.pages.first_mut() else {
        panic!("the fixture is a flow page");
    };
    page.first_header = Some(HeaderFooter {
        shapes: Vec::new(),
        distance_from_edge: Some(35.4),
        sheet_print_scale: None,
        paragraphs: vec![
            line("표지 첫째 줄"),
            line("표지 둘째 줄"),
            line("표지 셋째 줄"),
            line("표지 넷째 줄"),
        ],
        ..HeaderFooter::default()
    });

    let last_first_page_baseline: f64 = *baselines_of(&doc, "표지 넷째 줄")
        .last()
        .expect("the fourth first-page header line is placed");
    let first_body_baseline: f64 = *baselines_of(&doc, "Body")
        .first()
        .expect("the body's first line is placed");
    assert!(
        last_first_page_baseline < first_body_baseline,
        "the first-page header reaches {last_first_page_baseline}pt against the \
         body's {first_body_baseline}pt — the first page's body start ignored it"
    );
}

/// A header line advances by Word's pitch, not Typst's default leading.
///
/// Regression for #735. The story carried no leading, so its lines took the
/// 0.65em default on top of Typst's cap-height edge — 10.9305pt for 8pt Arial
/// against Word's 9.1992pt. The leading is stated once for the story; a story
/// of several paragraphs also states it as `par(spacing:)`, so a paragraph
/// break advances by the same pitch (issue #2222).
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn a_header_line_advances_by_words_pitch() {
    let runs = vec![Run {
        text: "Header".to_string(),
        style: TextStyle {
            font_family: Some("Arial".to_string()),
            font_size: Some(8.0),
            ..TextStyle::default()
        },
        href: None,
        footnote: None,
        inline_box: None,
    }];
    let Some(expected) = crate::render::typst_gen::text::word_hf_line_leading_pt(&runs, 0.0) else {
        return; // the face is unavailable on this runner
    };
    let doc = doc_with_header(
        Some(35.4),
        62.35,
        vec![header_text_paragraph("Header", runs[0].style.clone())],
    );
    let source = generate_typst(&doc).unwrap().source;

    let marker: String = format!("#set par(leading: {}pt)", format_f64(expected));
    assert_eq!(
        source.matches(marker.as_str()).count(),
        1,
        "the story states its leading exactly once, expected {marker}: {source}"
    );
    // Word's advance is the leading plus the cap-height edge it is measured
    // against, so the emitted value must be strictly less than the advance.
    assert!(
        expected > 0.0 && expected < 9.1992,
        "8pt Arial leading tops the cap-height edge up to Word's 9.1992pt \
         advance, got {expected}pt"
    );
}

/// A bottom edge deeper than Word's line leaves the story no leading at all.
///
/// A pinned footer band takes its edge from the last paragraph, and the leading
/// from the first. Malgun Gothic's 1.3x line box puts 0.4412em under a Korean
/// last line, where an Arial first line leaves only 0.4336em of its pitch below
/// its cap-height edge. No leading shrinks that line's advance to Word's, and
/// none comes closest: answering `None` instead dropped the story to Typst's
/// 0.65em default leading and paragraph spacing (issue #2326).
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn a_bottom_edge_deeper_than_words_line_leaves_no_leading() {
    let runs = [Run {
        text: "Footer".to_string(),
        style: arial(11.0),
        href: None,
        footnote: None,
        inline_box: None,
    }];
    let Some(baseline_leading) =
        crate::render::typst_gen::text::word_hf_line_leading_pt(&runs, 0.0)
    else {
        return; // the face is unavailable on this runner
    };
    let remainder_em: f64 = baseline_leading / 11.0;

    let half: Option<f64> =
        crate::render::typst_gen::text::word_hf_line_leading_pt(&runs, remainder_em / 2.0);
    assert!(
        half.is_some_and(|leading| (leading - baseline_leading / 2.0).abs() < 1e-9),
        "half the remainder taken by the bottom edge leaves half the leading, got {half:?}"
    );
    assert_eq!(
        crate::render::typst_gen::text::word_hf_line_leading_pt(&runs, remainder_em + 0.01),
        Some(0.0),
        "an edge deeper than the remainder leaves no leading"
    );
}

#[cfg(not(target_arch = "wasm32"))]
/// Build a one-section document whose footer is pinned 36pt from the page
/// edge and holds `paragraphs`.
fn doc_with_footer(paragraphs: Vec<crate::ir::HeaderFooterParagraph>) -> Document {
    use crate::ir::HeaderFooter;

    let mut doc = doc_with_header(None, 72.0, Vec::new());
    let Some(Page::Flow(page)) = doc.pages.first_mut() else {
        panic!("the fixture is a flow page");
    };
    page.header = None;
    page.margins.bottom = 57.6;
    page.footer = Some(HeaderFooter {
        shapes: Vec::new(),
        distance_from_edge: Some(36.0),
        sheet_print_scale: None,
        paragraphs,
        ..HeaderFooter::default()
    });
    doc
}

/// A footer paragraph of 11pt Arial runs; each `"\t"` is a `<w:tab/>`.
fn footer_paragraph(
    style: ParagraphStyle,
    elements: Vec<crate::ir::HFInline>,
) -> crate::ir::HeaderFooterParagraph {
    crate::ir::HeaderFooterParagraph {
        style,
        elements,
        border: None,
        border_space: None,
        sheet_section_is_rich: false,
        frame: None,
    }
}

#[cfg(not(target_arch = "wasm32"))]
fn arial_11_run(text: &str) -> crate::ir::HFInline {
    crate::ir::HFInline::Run(Run {
        text: text.to_string(),
        style: arial(11.0),
        href: None,
        footnote: None,
        inline_box: None,
    })
}

#[cfg(not(target_arch = "wasm32"))]
/// The baseline-to-baseline advance from the footer's `Upper` line to its
/// `Lower` line.
fn footer_pitch(
    upper: crate::ir::HeaderFooterParagraph,
    lower: crate::ir::HeaderFooterParagraph,
) -> f64 {
    let doc = doc_with_footer(vec![upper, lower]);
    let upper_baseline: f64 = *baselines_of(&doc, "Upper")
        .first()
        .expect("the upper footer line is placed");
    let lower_baseline: f64 = *baselines_of(&doc, "Lower")
        .first()
        .expect("the lower footer line is placed");
    lower_baseline - upper_baseline
}

#[cfg(not(target_arch = "wasm32"))]
/// Consecutive footer paragraphs advance by one line pitch whatever wraps
/// each one, just as Word advances them.
///
/// A stated `w:jc`, a stop-placed `<w:tab/>`, an indent or a right `w:ptab`
/// each wraps its paragraph in a block-level element, and a story joined by
/// `\` line breaks then split around it: the break became an empty paragraph
/// of its own with the default paragraph gap on both sides. Two `jc="both"`
/// tabbed footer lines that Word draws 13.52pt apart came out 46.6pt apart,
/// the upper one over the last body line (issue #2222).
///
/// The 21.6pt band is that document's, and two lines overflow it upward as
/// they do in Word. A breakable block squeezed the gap to fit the band, so
/// the indent and `w:ptab` pairs advanced 11.70pt.
#[test]
fn footer_paragraphs_advance_by_one_pitch_whatever_wraps_them() {
    use crate::ir::{
        Alignment, HFInline, PositionedTab, PositionedTabAlignment, PositionedTabRelativeTo,
        TabAlignment, TabLeader, TabStop,
    };

    if crate::render::typst_gen::text::word_hf_line_leading_pt(
        &[Run {
            text: "Upper".to_string(),
            style: arial(11.0),
            href: None,
            footnote: None,
            inline_box: None,
        }],
        0.0,
    )
    .is_none()
    {
        return; // the face is unavailable on this runner
    }
    let plain = |text: &str| footer_paragraph(ParagraphStyle::default(), vec![arial_11_run(text)]);
    let plain_pitch: f64 = footer_pitch(plain("Upper"), plain("Lower"));
    assert!(
        (11.0..1.5 * 11.0).contains(&plain_pitch),
        "two plain 11pt footer lines advance by about one line, got {plain_pitch}pt"
    );

    let aligned = |alignment: Alignment, text: &str| {
        footer_paragraph(
            ParagraphStyle {
                alignment: Some(alignment),
                ..ParagraphStyle::default()
            },
            vec![arial_11_run(text)],
        )
    };
    let stop = |position: f64, alignment: TabAlignment| TabStop {
        position,
        alignment,
        leader: TabLeader::None,
    };
    // Centre and right stops inside the 453.58pt measure, where Word's
    // footer style puts them: at half of it and at its end.
    let tabbed_justified = |segments: &[&str]| {
        let mut elements: Vec<HFInline> = Vec::new();
        for segment in segments {
            elements.push(arial_11_run("\t"));
            elements.push(arial_11_run(segment));
        }
        footer_paragraph(
            ParagraphStyle {
                alignment: Some(Alignment::Justify),
                tab_stops: Some(vec![
                    stop(216.0, TabAlignment::Center),
                    stop(432.0, TabAlignment::Right),
                ]),
                ..ParagraphStyle::default()
            },
            elements,
        )
    };
    let indented = |text: &str| {
        footer_paragraph(
            ParagraphStyle {
                indent_left: Some(18.0),
                ..ParagraphStyle::default()
            },
            vec![arial_11_run(text)],
        )
    };
    let right_ptab = |text: &str| {
        footer_paragraph(
            ParagraphStyle::default(),
            vec![
                arial_11_run(text),
                HFInline::PositionedTab(PositionedTab {
                    alignment: PositionedTabAlignment::Right,
                    relative_to: PositionedTabRelativeTo::Margin,
                    leader: TabLeader::None,
                }),
                arial_11_run("Page"),
            ],
        )
    };
    let cases = vec![
        (
            "jc=both with centre and right stops",
            tabbed_justified(&["Upper 1 of 3", "Quality"]),
            tabbed_justified(&["", "Lower"]),
        ),
        (
            "jc=center",
            aligned(Alignment::Center, "Upper"),
            aligned(Alignment::Center, "Lower"),
        ),
        (
            "jc=left over jc=right",
            aligned(Alignment::Left, "Upper"),
            aligned(Alignment::Right, "Lower"),
        ),
        (
            "plain over jc=right",
            plain("Upper"),
            aligned(Alignment::Right, "Lower"),
        ),
        ("left indent", indented("Upper"), indented("Lower")),
        (
            "right margin ptab",
            right_ptab("Upper"),
            right_ptab("Lower"),
        ),
    ];
    for (label, upper, lower) in cases {
        let pitch: f64 = footer_pitch(upper, lower);
        assert!(
            (pitch - plain_pitch).abs() < 0.01,
            "{label}: the footer lines advance {pitch}pt, not the plain story's \
             {plain_pitch}pt"
        );
    }
}

#[cfg(not(target_arch = "wasm32"))]
/// A footer pinned to `w:pgMar/@w:footer` advances each further line by
/// Word's natural line, whether a paragraph break or a wrap starts it.
///
/// The band sets `text(bottom-edge:)` to the last line's descent, so that
/// line's descender lands on the footer distance. Typst advances a line by
/// `top-edge + bottom-edge + leading`, and the leading was computed for the
/// baseline edge, so every further line advanced one descent too far: two
/// 11pt Arial paragraphs 14.98pt against Word's 12.65pt, and a Word
/// document's two-paragraph Calibri footer drew its upper line 3.06pt high
/// (issue #2326). The faces and sizes differ in their descent share, so an
/// excess of any one of them would show.
///
/// The band anchors the last line, so the fix must leave it where a story of
/// that line alone puts it.
#[test]
fn a_pinned_footer_line_advances_by_words_pitch() {
    let run = |text: &str, style: &TextStyle| {
        crate::ir::HFInline::Run(Run {
            text: text.to_string(),
            style: style.clone(),
            href: None,
            footnote: None,
            inline_box: None,
        })
    };
    let paragraph = |text: &str, style: &TextStyle| {
        footer_paragraph(ParagraphStyle::default(), vec![run(text, style)])
    };
    for style in [arial(11.0), arial(8.0), times(12.0)] {
        let label: String = format!(
            "{} {}pt",
            style.font_family.as_deref().unwrap_or_default(),
            style.font_size.unwrap_or_default()
        );
        let Some(word_pitch) = crate::render::typst_gen::text::word_line_advance_pt(&[Run {
            text: "Upper".to_string(),
            style: style.clone(),
            href: None,
            footnote: None,
            inline_box: None,
        }]) else {
            continue; // the face is unavailable on this runner
        };

        let pitch: f64 = footer_pitch(paragraph("Upper", &style), paragraph("Lower", &style));
        assert!(
            (pitch - word_pitch).abs() < 0.01,
            "{label}: two pinned footer paragraphs advance {pitch}pt, not Word's \
             {word_pitch}pt"
        );

        let doc = doc_with_footer(vec![
            paragraph("First", &style),
            paragraph("Second", &style),
            paragraph("Third", &style),
        ]);
        let baselines: Vec<f64> = ["First", "Second", "Third"]
            .iter()
            .map(|text| baselines_of(&doc, text)[0])
            .collect();
        for pair in baselines.windows(2) {
            let pitch: f64 = pair[1] - pair[0];
            assert!(
                (pitch - word_pitch).abs() < 0.01,
                "{label}: three pinned footer paragraphs advance {pitch}pt, not \
                 Word's {word_pitch}pt ({baselines:?})"
            );
        }
        let alone: f64 =
            baselines_of(&doc_with_footer(vec![paragraph("Third", &style)]), "Third")[0];
        assert!(
            (baselines[2] - alone).abs() < 0.01,
            "{label}: the last footer line moved from {alone}pt to {}pt",
            baselines[2]
        );

        let wrapped: Vec<f64> = baselines_of(
            &doc_with_footer(vec![paragraph(&"Wrapped ".repeat(80), &style)]),
            "Wrapped",
        );
        assert!(
            wrapped.len() >= 2,
            "{label}: the long footer paragraph must wrap, got {wrapped:?}"
        );
        for pair in wrapped.windows(2) {
            let pitch: f64 = pair[1] - pair[0];
            assert!(
                (pitch - word_pitch).abs() < 0.01,
                "{label}: a wrapped pinned footer line advances {pitch}pt, not \
                 Word's {word_pitch}pt ({wrapped:?})"
            );
        }
    }
}

/// A header story's banner carries no text, so it never reaches the paragraph
/// path — and `behindDoc="1"` puts it under the page's own content, which the
/// foreground layer cannot do (issue #961).
#[test]
fn a_behind_text_header_banner_is_drawn_on_the_background_layer() {
    use crate::ir::{
        FrameAnchor, GradientFill, GradientStop, HeaderFooter, HeaderFooterFrame,
        HeaderFooterShape, HeaderFooterShapeContent, Shape, ShapeKind,
    };

    let banner = HeaderFooterShape {
        content: HeaderFooterShapeContent::Shape(Shape {
            kind: ShapeKind::Path {
                subpaths: vec![crate::ir::Subpath::closed_outline(vec![
                    (0.0, 0.0),
                    (1.0, 0.0),
                    (1.0, 0.65),
                    (0.0, 1.0),
                ])],
            },
            fill: None,
            gradient_fill: Some(GradientFill {
                stops: vec![
                    GradientStop {
                        position: 0.0,
                        color: Color::new(0x9F, 0xDF, 0xBF),
                        opacity: None,
                    },
                    GradientStop {
                        position: 1.0,
                        color: Color::new(0x4E, 0xB3, 0xCF),
                        opacity: None,
                    },
                ],
                angle: 32.0,
            }),
            pattern_fill: None,
            stroke: None,
            rotation_deg: None,
            opacity: None,
            stroke_opacity: None,
            shadow: None,
            top_bevel: None,
            description: Default::default(),
        }),
        // Wider than the 595.28pt page, centred, so it hangs off both edges.
        width: 609.12,
        height: 327.6,
        frame: HeaderFooterFrame {
            wraps_text: true,
            anchor_paragraph_index: None,
            x: None,
            y: None,
            width: Some(609.12),
            height: Some(327.6),
            horizontal_anchor: FrameAnchor::Page,
            vertical_anchor: FrameAnchor::Page,
            horizontal_align: Some(crate::ir::FrameAlign::Center),
            vertical_align: Some(crate::ir::FrameAlign::Start),
            inset_left: 0.0,
            inset_right: 0.0,
            inset_top: 0.0,
            text_clip_height: None,
            bottom_offset: None,
        },
        behind_text: true,
        story_position: None,
    };

    let doc = make_doc(vec![Page::Flow(FlowPage {
        first_header: None,
        even_pages: None,
        first_footer: None,
        size: PageSize::default(),
        margins: Margins::default(),
        content: vec![make_paragraph("Body")],
        header: Some(HeaderFooter {
            shapes: vec![banner],
            distance_from_edge: None,
            sheet_print_scale: None,
            paragraphs: Vec::new(),
            ..HeaderFooter::default()
        }),
        footer: None,
        columns: None,
        line_grid_pitch: None,
        line_grid_snaps_lines: false,
        line_grid_snaps_cell_lines: false,
        page_numbering: None,
        page_borders: None,
        line_numbering: None,
        vertical_alignment: None,
    })]);

    let output = generate_typst(&doc).unwrap();
    assert!(
        output.source.contains("background: ["),
        "under the body, not over it: {}",
        output.source
    );
    assert!(!output.source.contains("foreground: ["));
    // Centring a 609.12pt banner on a 595.28pt page overhangs by 6.92pt.
    assert!(
        output.source.contains("#place(top + left, dx: -6.92"),
        "{}",
        output.source
    );
    // The box gives `#rotate` a frame of the shape's own extent; without it a
    // turned banner is laid out against the page width instead.
    assert!(
        output
            .source
            .contains("[#box(width: 609.12pt, height: 327.6pt)[#curve(fill-rule: \"even-odd\""),
        "{}",
        output.source
    );
    assert!(
        output
            .source
            .contains("gradient.linear((rgb(159, 223, 191), 0%), ")
            && output
                .source
                .contains(", (rgb(78, 179, 207), 100%), angle: 32deg, space: rgb)"),
        "{}",
        output.source
    );
}

/// A `#set page` stays in force until the next one, so a section or a sheet
/// clears what it does not draw itself (issue #2919).
#[test]
fn a_page_setup_clears_what_the_one_before_it_drew() {
    use crate::ir::{
        FrameAnchor, HeaderFooterFrame, HeaderFooterShape, HeaderFooterShapeContent, Shape,
        ShapeKind,
    };

    let story = |text: &str| HeaderFooter {
        paragraphs: vec![footer_paragraph(
            ParagraphStyle::default(),
            vec![HFInline::Run(Run {
                text: text.to_string(),
                style: TextStyle::default(),
                href: None,
                footnote: None,
                inline_box: None,
            })],
        )],
        ..HeaderFooter::default()
    };
    let banner = HeaderFooterShape {
        content: HeaderFooterShapeContent::Shape(Shape {
            kind: ShapeKind::Rectangle,
            fill: Some(Color::new(0x9F, 0xDF, 0xBF)),
            gradient_fill: None,
            pattern_fill: None,
            stroke: None,
            rotation_deg: None,
            opacity: None,
            stroke_opacity: None,
            shadow: None,
            top_bevel: None,
            description: Default::default(),
        }),
        width: 100.0,
        height: 20.0,
        frame: HeaderFooterFrame {
            wraps_text: true,
            anchor_paragraph_index: None,
            x: Some(0.0),
            y: Some(0.0),
            width: Some(100.0),
            height: Some(20.0),
            horizontal_anchor: FrameAnchor::Page,
            vertical_anchor: FrameAnchor::Page,
            horizontal_align: None,
            vertical_align: None,
            inset_left: 0.0,
            inset_right: 0.0,
            inset_top: 0.0,
            text_clip_height: None,
            bottom_offset: None,
        },
        behind_text: true,
        story_position: None,
    };
    let bare = || {
        (
            make_flow_page(vec![make_paragraph("Body")]),
            make_sheet_page(
                "Sheet",
                300.0,
                200.0,
                Margins::default(),
                make_simple_table(vec![vec!["A"]]),
            ),
        )
    };
    let setups = |pages: Vec<Page>| -> Vec<String> {
        generate_typst(&make_doc(pages))
            .unwrap()
            .source
            .lines()
            .filter(|line| line.starts_with("#set page(width"))
            .map(str::to_string)
            .collect()
    };

    let (mut section, mut sheet) = bare();
    let Page::Flow(flow) = &mut section else {
        unreachable!()
    };
    flow.header = Some(HeaderFooter {
        shapes: vec![banner],
        ..story("Header")
    });
    flow.footer = Some(story("Footer"));
    let Page::Sheet(sheet_page) = &mut sheet else {
        unreachable!()
    };
    sheet_page.header = Some(story("Header"));
    sheet_page.footer = Some(story("Footer"));

    let sections: Vec<String> = setups(vec![section, bare().0, bare().0]);
    let sheets: Vec<String> = setups(vec![sheet, bare().1, bare().1]);
    let clears = |setup: &str, part: &str| setup.contains(&format!(", {part}: none"));
    for (setups, parts) in [
        (&sections, &["header", "footer", "background"][..]),
        (&sheets, &["header", "footer"]),
    ] {
        assert_eq!(setups.len(), 3, "{setups:#?}");
        for part in parts {
            assert!(setups[0].contains(&format!(", {part}: ")), "{}", setups[0]);
            assert!(!clears(&setups[0], part), "{}", setups[0]);
            assert!(clears(&setups[1], part), "{}", setups[1]);
            // Nothing is left to clear.
            assert!(!clears(&setups[2], part), "{}", setups[2]);
        }
    }
}

/// The public regression document keeps its footer line in the page overlay
/// at each page's own text-column position (issue #1990).
#[test]
fn paragraph_relative_footer_line_is_emitted_at_each_page_position() {
    let fixture: &[u8] =
        include_bytes!("../../../../tests/fixtures/docx/libreoffice/tdf105688.docx");
    let (document, _warnings) = crate::parser::Parser::parse(
        &crate::parser::docx::DocxParser,
        fixture,
        &crate::config::ConvertOptions::default(),
    )
    .expect("public footer-line fixture parses");
    let source: String = generate_typst(&document).unwrap().source;

    assert!(
        source.contains(
            "#place(top + left, dx: 30pt, dy: 758.25pt)[#box(width: 590.25pt, height: 0pt)["
        ),
        "page one uses the first text column: {source}"
    );
    assert!(
        source.contains(
            "#place(top + left, dx: 12pt, dy: 758.25pt)[#box(width: 590.25pt, height: 0pt)["
        ),
        "page two uses its own text column: {source}"
    );
}

/// A `#block` fills its region and wraps; a `#box` shrinks to its content and
/// does not. That is the whole difference between the one line `<a:bodyPr
/// wrap="none">` asks for and the two lines a 1.33pt overflow produced
/// (issue #967).
#[test]
fn a_non_wrapping_anchored_frame_sizes_to_its_content() {
    use crate::ir::{
        FrameAnchor, HFInline, HeaderFooter, HeaderFooterFrame, HeaderFooterParagraph,
    };

    let frame = |wraps_text: bool| HeaderFooterFrame {
        x: Some(20.0),
        y: Some(700.0),
        width: Some(65.8),
        height: None,
        horizontal_anchor: FrameAnchor::Page,
        vertical_anchor: FrameAnchor::Page,
        horizontal_align: None,
        vertical_align: None,
        inset_left: 0.0,
        inset_right: 0.0,
        inset_top: 0.0,
        text_clip_height: None,
        bottom_offset: None,
        wraps_text,
        anchor_paragraph_index: None,
    };
    let page = |wraps_text: bool| {
        Page::Flow(FlowPage {
            first_header: None,
            even_pages: None,
            first_footer: None,
            size: PageSize::default(),
            margins: Margins::default(),
            content: vec![make_paragraph("Body")],
            header: None,
            footer: Some(HeaderFooter {
                shapes: Vec::new(),
                distance_from_edge: None,
                sheet_print_scale: None,
                paragraphs: vec![HeaderFooterParagraph {
                    style: ParagraphStyle::default(),
                    elements: vec![HFInline::Run(Run {
                        text: "Sensitivity: Internal".to_string(),
                        style: TextStyle::default(),
                        href: None,
                        footnote: None,
                        inline_box: None,
                    })],
                    border: None,
                    border_space: None,
                    sheet_section_is_rich: false,
                    frame: Some(frame(wraps_text)),
                }],
                ..HeaderFooter::default()
            }),
            columns: None,
            line_grid_pitch: None,
            line_grid_snaps_lines: false,
            line_grid_snaps_cell_lines: false,
            page_numbering: None,
            page_borders: None,
            line_numbering: None,
            vertical_alignment: None,
        })
    };

    let non_wrapping = generate_typst(&make_doc(vec![page(false)])).unwrap().source;
    assert!(non_wrapping.contains("[#box()["), "{non_wrapping}");
    // The column width must not reach the markup at all — stating it is what
    // makes Typst break the line.
    assert!(!non_wrapping.contains("65.8pt"), "{non_wrapping}");

    let wrapping = generate_typst(&make_doc(vec![page(true)])).unwrap().source;
    assert!(wrapping.contains("[#block(width: 65.8pt)["), "{wrapping}");
}

/// The #1370 reference's bottom-seated WPS text box pins the last line's em box
/// above its bottom inset; it does not put the text baseline directly on the
/// inset line.
///
/// `Place your event title here.docx` declares an 8pt one-line footer with a
/// 15pt `bIns`. Its reference PDF therefore puts the baseline about 23pt above
/// the Letter page bottom, while placing the baseline at only 15pt produces
/// the 8.05pt downward error tracked in issue #1370.
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn a_bottom_seated_anchored_frame_keeps_one_em_above_its_bottom_inset() {
    use crate::ir::{
        FrameAlign, FrameAnchor, HFInline, HeaderFooter, HeaderFooterFrame, HeaderFooterParagraph,
    };

    for (declared_size, expected_size) in [(Some(8.0), 8.0), (Some(12.0), 12.0), (None, 11.0)] {
        let doc = make_doc(vec![Page::Flow(FlowPage {
            first_header: None,
            even_pages: None,
            first_footer: None,
            size: PageSize::default(),
            margins: Margins::default(),
            content: vec![make_paragraph("Body")],
            header: None,
            footer: Some(HeaderFooter {
                shapes: Vec::new(),
                distance_from_edge: None,
                sheet_print_scale: None,
                paragraphs: vec![HeaderFooterParagraph {
                    style: ParagraphStyle::default(),
                    elements: vec![HFInline::Run(Run {
                        text: "Sensitivity: Internal".to_string(),
                        style: declared_size.map_or_else(TextStyle::default, arial),
                        href: None,
                        footnote: None,
                        inline_box: None,
                    })],
                    border: None,
                    border_space: None,
                    sheet_section_is_rich: false,
                    frame: Some(HeaderFooterFrame {
                        x: None,
                        y: None,
                        width: Some(65.8),
                        height: Some(25.55),
                        horizontal_anchor: FrameAnchor::Page,
                        vertical_anchor: FrameAnchor::Page,
                        horizontal_align: Some(FrameAlign::Start),
                        vertical_align: Some(FrameAlign::End),
                        inset_left: 20.0,
                        inset_right: 0.0,
                        inset_top: 0.0,
                        text_clip_height: None,
                        bottom_offset: Some(15.0),
                        wraps_text: false,
                        anchor_paragraph_index: None,
                    }),
                }],
                ..HeaderFooter::default()
            }),
            columns: None,
            line_grid_pitch: None,
            line_grid_snaps_lines: false,
            line_grid_snaps_cell_lines: false,
            page_numbering: None,
            page_borders: None,
            line_numbering: None,
            vertical_alignment: None,
        })]);

        let baselines = baselines_of(&doc, "Sensitivity: Internal");
        assert_eq!(baselines.len(), 1, "the footer label is one line");
        let expected = PageSize::default().height - 15.0 - expected_size;
        assert!(
            (baselines[0] - expected).abs() < 0.01,
            "bottom-seated {expected_size}pt baseline {}pt should be {expected}pt",
            baselines[0]
        );
    }
}

/// The page-left-aligned WPS footer in the #1219 / PR #1407 reference declares
/// a 20pt left inset, but LibreOffice 26.2.5.2 seats the run origin at 20.15pt.
/// This is the frame's horizontal seat, independent of the already-matched
/// bottom baseline and natural text width (issue #1487).
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn a_page_left_aligned_wps_footer_uses_the_writer_text_origin_seat() {
    use crate::ir::{
        FrameAlign, FrameAnchor, HFInline, HeaderFooter, HeaderFooterFrame, HeaderFooterParagraph,
    };

    let doc = make_doc(vec![Page::Flow(FlowPage {
        first_header: None,
        even_pages: None,
        first_footer: None,
        size: PageSize::default(),
        margins: Margins::default(),
        content: vec![make_paragraph("Body")],
        header: None,
        footer: Some(HeaderFooter {
            shapes: Vec::new(),
            distance_from_edge: None,
            sheet_print_scale: None,
            paragraphs: vec![HeaderFooterParagraph {
                style: ParagraphStyle::default(),
                elements: vec![HFInline::Run(Run {
                    text: "Sensitivity: Internal".to_string(),
                    style: arial(8.0),
                    href: None,
                    footnote: None,
                    inline_box: None,
                })],
                border: None,
                border_space: None,
                sheet_section_is_rich: false,
                frame: Some(HeaderFooterFrame {
                    x: None,
                    y: None,
                    width: Some(65.8),
                    height: Some(25.55),
                    horizontal_anchor: FrameAnchor::Page,
                    vertical_anchor: FrameAnchor::Page,
                    horizontal_align: Some(FrameAlign::Start),
                    vertical_align: Some(FrameAlign::End),
                    inset_left: 20.0,
                    inset_right: 0.0,
                    inset_top: 0.0,
                    text_clip_height: None,
                    bottom_offset: Some(15.0),
                    wraps_text: false,
                    anchor_paragraph_index: None,
                }),
            }],
            ..HeaderFooter::default()
        }),
        columns: None,
        line_grid_pitch: None,
        line_grid_snaps_lines: false,
        line_grid_snaps_cell_lines: false,
        page_numbering: None,
        page_borders: None,
        line_numbering: None,
        vertical_alignment: None,
    })]);

    let run = placed_runs(&doc)
        .into_iter()
        .find(|run| run.text.contains("Sensitivity: Internal"))
        .expect("the footer label should be laid out");
    assert!(
        (run.left_pt - 20.15).abs() < 0.01,
        "Writer seats the page-left-aligned footer at 20.15pt, got {}pt",
        run.left_pt
    );
    let expected_baseline_pt: f64 = PageSize::default().height - 15.0 - 8.0;
    assert!(
        (run.baseline_pt - expected_baseline_pt).abs() < 0.01,
        "the horizontal correction must not move the matched {expected_baseline_pt}pt baseline, got {}pt",
        run.baseline_pt
    );
}

/// A concrete `<wp:posOffset>` is already the requested page coordinate and
/// must not inherit the Writer-only seat used for a page-left alignment.
#[test]
fn an_explicit_header_footer_x_offset_does_not_take_the_writer_aligned_seat() {
    use crate::ir::{FrameAlign, FrameAnchor, HeaderFooterFrame};

    let frame = HeaderFooterFrame {
        x: Some(12.5),
        y: None,
        width: Some(65.8),
        height: Some(25.55),
        horizontal_anchor: FrameAnchor::Page,
        vertical_anchor: FrameAnchor::Page,
        horizontal_align: Some(FrameAlign::Start),
        vertical_align: None,
        inset_left: 20.0,
        inset_right: 0.0,
        inset_top: 0.0,
        text_clip_height: None,
        bottom_offset: None,
        wraps_text: false,
        anchor_paragraph_index: None,
    };

    assert_eq!(hf_frame_text_x_pt(&frame, 12.5), 32.5);
}

/// A 5 × 60pt grid on A4 portrait with 0.7in margins: the probe workbook of
/// issue #1110, whose native Excel-for-Mac export puts the printed grid's
/// left edge at 146pt. Its 50.4pt sides reach the renderer on the whole point
/// Excel prints against (issue #1127).
fn centered_sheet_page(centers: bool, column_widths: Vec<f64>) -> Page {
    Page::Sheet(SheetPage {
        name: "Sheet1".to_string(),
        // Excel's whole-point A4, as the XLSX parser emits it (issue #1730).
        size: PageSize {
            width: 595.0,
            height: 842.0,
        },
        margins: Margins {
            top: 54.0,
            bottom: 54.0,
            left: 50.0,
            right: 50.0,
        },
        table: Table {
            rows: vec![TableRow {
                cant_split: false,
                minimum_height: None,
                cells: column_widths.iter().map(|_| TableCell::default()).collect(),
                height: None,
            }],
            column_widths,
            centers_between_print_margins: centers,
            ..Table::default()
        },
        header: None,
        footer: None,
        charts: vec![],
        images: Vec::new(),
        text_boxes: Vec::new(),
        shapes: Vec::new(),
        paper_map: None,
    })
}

/// The inset the emitted centring `#pad` states, or `None` when the page emits
/// none. The centring pad states only `left`; a scaled sheet's paint offset is
/// a four-sided `#pad` around it and is skipped (issue #2472).
fn sheet_centering_inset_pt(source: &str) -> Option<f64> {
    source.split("#pad(left: ").skip(1).find_map(|rest| {
        let value: &str = rest.split_once("pt)[")?.0;
        value.parse().ok()
    })
}

#[test]
fn test_horizontally_centered_sheet_insets_the_grid_from_the_left_margin() {
    let source = generate_typst(&make_doc(vec![centered_sheet_page(true, vec![60.0; 5])]))
        .unwrap()
        .source;
    let inset_pt: f64 = sheet_centering_inset_pt(&source)
        .unwrap_or_else(|| panic!("a centred sheet must inset its grid: {source}"));

    // 595pt page, 50pt margins, 300pt grid: the exact centre is 147.5pt from
    // the page edge and Excel prints the grid at floor(147.5) - 1 = 146pt
    // (issue #1110).
    let grid_left_pt: f64 = 50.0 + inset_pt;
    assert!(
        (grid_left_pt - 146.0).abs() < 1e-9,
        "grid left edge {grid_left_pt}pt must land on Excel's 146pt: {source}"
    );
}

#[test]
fn test_uncentered_sheet_keeps_its_grid_on_the_left_margin() {
    let source = generate_typst(&make_doc(vec![centered_sheet_page(false, vec![60.0; 5])]))
        .unwrap()
        .source;
    assert_eq!(
        sheet_centering_inset_pt(&source),
        None,
        "a sheet without printOptions horizontalCentered must print flush: {source}"
    );
}

#[test]
fn test_centered_sheet_wider_than_the_printable_width_is_not_inset() {
    // Nothing is left to centre once the grid fills the page, and a negative
    // inset would push the first column off the left margin.
    let source = generate_typst(&make_doc(vec![centered_sheet_page(true, vec![200.0; 5])]))
        .unwrap()
        .source;
    assert_eq!(
        sheet_centering_inset_pt(&source),
        None,
        "an overflowing grid must not be inset: {source}"
    );
}

/// The fit-to-page A3 sheet attached to issue #1538 has a 1,078.30pt printed
/// grid centred on Excel's whole-point 1,191pt landscape page (issue #1730)
/// with 50pt side and 54pt top margins. Excel lays the paper box out in sheet
/// space before applying the 0.82 print scale. Its resulting origin is
/// (-0.06, -0.70)pt from the converter's table origin. The grid and cell text
/// share this translation. The first painted boundary lands at
/// 55 - 0.06 + 8.20 = 63.14pt, matching the pinned native trace.
#[test]
fn a_fit_scaled_a3_sheet_uses_its_scaled_paper_space_body_seat() {
    let Page::Sheet(mut sheet) = centered_sheet_page(true, vec![1_078.3]) else {
        unreachable!("centered_sheet_page builds a sheet page")
    };
    sheet.size = PageSize {
        width: 1_191.0,
        height: 842.0,
    };
    sheet.table.print_scale = Some(0.82);

    let source = generate_typst(&make_doc(vec![Page::Sheet(sheet)]))
        .unwrap()
        .source;
    assert!(
        source.contains("#pad(left: -0.06pt, right: 0.06pt, top: -0.7pt, bottom: 0.7pt)["),
        "the scaled paint must start from Excel's sheet-space paper origin: {source}"
    );
    assert!(
        !source.contains("#move(dx: 0.06pt, dy: 0.7pt)["),
        "cell text must inherit the grid's snapped origin: {source}"
    );
    let inset_pt = sheet_centering_inset_pt(&source)
        .unwrap_or_else(|| panic!("the centred sheet needs its physical inset: {source}"));
    assert!((inset_pt - 5.0).abs() < 1e-9, "got {inset_pt}pt");
}

/// Triangulates the #1538 paper box on the #1719 budget page's geometry: an A3
/// portrait 842pt page, 18pt side and 54pt top margins, fitted at 0.78. Its
/// sheet-space printable width is `ceil(806 / .78) = 1,034` points from the
/// snapped `floor(18 / .78) * .78 = 17.94pt` left edge, so a 600pt grid
/// centres at `17.94 + (806.52 - 600) / 2 - .78 = 120.42pt` against the
/// physical `18 + (806 - 600) / 2 - 1 = 120pt`.
#[test]
fn a_fit_scaled_a3_portrait_sheet_snaps_its_printable_width_up() {
    let Page::Sheet(mut sheet) = centered_sheet_page(true, vec![600.0]) else {
        unreachable!("centered_sheet_page builds a sheet page")
    };
    sheet.size = PageSize {
        width: 842.0,
        height: 1_191.0,
    };
    sheet.margins.left = 18.0;
    sheet.margins.right = 18.0;
    sheet.table.print_scale = Some(0.78);

    let source = generate_typst(&make_doc(vec![Page::Sheet(sheet)]))
        .unwrap()
        .source;
    assert!(
        source.contains("#pad(left: 0.42pt, right: -0.42pt, top: -0.18pt, bottom: 0.18pt)["),
        "the scaled paint must start from Excel's sheet-space paper origin: {source}"
    );
}

/// One-factor control for issue #1538: the same paper, margins and grid without
/// a fit scale keep the existing paper-space origin and centring calculation.
#[test]
fn an_unscaled_a3_sheet_does_not_take_the_scaled_body_seat() {
    let Page::Sheet(mut sheet) = centered_sheet_page(true, vec![1_078.3]) else {
        unreachable!("centered_sheet_page builds a sheet page")
    };
    sheet.size = PageSize {
        width: 1_191.0,
        height: 842.0,
    };

    let source = generate_typst(&make_doc(vec![Page::Sheet(sheet)]))
        .unwrap()
        .source;
    assert!(
        !source.contains("#pad(left: -0.06pt, right: 0.06pt, top: -0.7pt, bottom: 0.7pt)["),
        "an unscaled sheet must keep its existing body origin: {source}"
    );
    let inset_pt = sheet_centering_inset_pt(&source)
        .unwrap_or_else(|| panic!("the unscaled centred sheet needs its normal inset: {source}"));
    assert!((inset_pt - 5.0).abs() < 1e-9, "got {inset_pt}pt");
}

#[test]
fn test_centered_sheet_moves_its_drawings_with_the_grid() {
    // Excel centres the printed sheet whole: a drawing floating over the
    // cells keeps its position relative to them (issue #1110).
    let Page::Sheet(mut sheet) = centered_sheet_page(true, vec![60.0; 5]) else {
        unreachable!("centered_sheet_page builds a sheet page")
    };
    sheet.text_boxes.push(crate::ir::SheetTextBox {
        anchor_row: 1,
        x_offset_pt: 120.0,
        y_offset_pt: 0.0,
        width: 40.0,
        height: 20.0,
        paragraphs: vec![Paragraph {
            style: ParagraphStyle::default(),
            runs: vec![Run {
                text: "floating".to_string(),
                style: TextStyle::default(),
                href: None,
                footnote: None,
                inline_box: None,
            }],
        }],
        fill: None,
        border: None,
        vertical_center: false,
    });
    let source = generate_typst(&make_doc(vec![Page::Sheet(sheet)]))
        .unwrap()
        .source;

    // The grid takes the inset from a `#pad`, but the drawing layer floats in
    // the page foreground, outside that flow, so it has to carry the same
    // inset in its own offsets (issue #1168).
    let inset_pt: f64 = sheet_centering_inset_pt(&source)
        .unwrap_or_else(|| panic!("a centred sheet must inset its grid: {source}"));
    let dx: String = format!("dx: {}pt", 50.0 + inset_pt + 120.0);
    assert!(
        source.contains(&dx),
        "the drawing must move with the centred grid ({dx}): {source}"
    );
}

/// A worksheet line shape floats in the drawing layer like a picture does,
/// and paints as a stroked line at its anchor's page offset: the budget
/// workbook's separators are `a:ln w="12700"` connectors traced by Excel as
/// 0.78pt #D9D9D9 lines on the fitted page (issue #1566).
#[test]
fn test_sheet_line_shape_paints_as_a_stroked_line_in_the_drawing_layer() {
    use crate::ir::{ArrowHead, BorderLineStyle, BorderSide, Color, LineJoin, Shape, ShapeKind};

    let Page::Sheet(mut sheet) = centered_sheet_page(false, vec![60.0; 5]) else {
        unreachable!("centered_sheet_page builds a sheet page")
    };
    sheet.shapes.push(crate::ir::SheetShape {
        anchor_row: 4,
        x_offset_pt: 120.0,
        y_offset_pt: 30.5,
        width: 0.0,
        height: 154.05,
        shape: Shape {
            kind: ShapeKind::Line {
                x1: 0.0,
                y1: 0.0,
                x2: 0.0,
                y2: 154.05,
                head_end: ArrowHead::None,
                tail_end: ArrowHead::None,
            },
            fill: None,
            gradient_fill: None,
            pattern_fill: None,
            stroke: Some(BorderSide {
                width: 0.78,
                color: Color::new(217, 217, 217),
                style: BorderLineStyle::Solid,
                join: LineJoin::Round,
                cap: LineCap::Flat,
            }),
            rotation_deg: None,
            opacity: None,
            stroke_opacity: None,
            shadow: None,
            top_bevel: None,
            description: Default::default(),
        },
    });
    let source = generate_typst(&make_doc(vec![Page::Sheet(sheet)]))
        .unwrap()
        .source;

    assert!(
        source.contains(", foreground: "),
        "a sheet whose only drawing is a line still floats a drawing layer: {source}"
    );
    // Offsets are page-relative: the 50pt left and 54pt top margins fold in.
    assert!(
        source.contains("#place(top + left, dy: 84.5pt)[#place(top + left, dx: 170pt)["),
        "the line is placed at its anchor's page offset: {source}"
    );
    assert!(
        source.contains(
            "#line(start: (0pt, 0pt), end: (0pt, 154.05pt), stroke: (paint: rgb(217, 217, 217), thickness: 0.78pt, join: \"round\"))"
        ),
        "the line is stroked with its declared width and colour: {source}"
    );
}

/// A sheet whose grid is one filled panel, with a picture anchored inside it.
///
/// Modelled on the reported workbook's `Gift budget and tracker` sheet, whose
/// photo sits inside a pale `#F8F0F1` panel (issue #1168).
#[cfg(not(target_arch = "wasm32"))]
fn sheet_with_a_picture_over_a_filled_panel() -> Page {
    use crate::ir::{Color, ImageData, ImageFormat, SheetImage};

    const PANEL: Color = Color {
        r: 0xF8,
        g: 0xF0,
        b: 0xF1,
    };
    /// A 1x1 opaque PNG, enough for the layout engine to place a picture.
    const PIXEL_PNG: &[u8] = &[
        0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A, 0x00, 0x00, 0x00, 0x0D, 0x49, 0x48, 0x44,
        0x52, 0x00, 0x00, 0x00, 0x01, 0x00, 0x00, 0x00, 0x01, 0x08, 0x02, 0x00, 0x00, 0x00, 0x90,
        0x77, 0x53, 0xDE, 0x00, 0x00, 0x00, 0x0C, 0x49, 0x44, 0x41, 0x54, 0x08, 0xD7, 0x63, 0xF8,
        0xCF, 0xC0, 0x00, 0x00, 0x03, 0x01, 0x01, 0x00, 0x18, 0xDD, 0x8D, 0xB0, 0x00, 0x00, 0x00,
        0x00, 0x49, 0x45, 0x4E, 0x44, 0xAE, 0x42, 0x60, 0x82,
    ];

    let panel_row = |height_pt: f64| TableRow {
        cant_split: false,
        minimum_height: None,
        height: Some(height_pt),
        cells: vec![TableCell {
            content: Vec::new(),
            background: Some(PANEL),
            ..TableCell::default()
        }],
    };

    Page::Sheet(SheetPage {
        name: "Gift budget and tracker".to_string(),
        size: PageSize::default(),
        margins: Margins::default(),
        table: Table {
            rows: vec![panel_row(200.0), panel_row(40.0), panel_row(40.0)],
            column_widths: vec![200.0],
            ..Table::default()
        },
        header: None,
        footer: None,
        charts: Vec::new(),
        images: vec![SheetImage {
            anchor_row: 1,
            x_offset_pt: 20.0,
            y_offset_pt: 10.0,
            clip_width_pt: None,
            image: ImageData {
                data: PIXEL_PNG.to_vec(),
                format: ImageFormat::Png,
                width: Some(120.0),
                height: Some(90.0),
                rotation_deg: None,
                flip_h: false,
                flip_v: false,
                crop: None,
                stroke: None,
                alignment: None,
                stroke_outline: None,
                clip_shape: None,
                fill_rect: None,
                shadow: None,
                paragraph_spacing: None,
                paragraph_indent: None,
                description: Default::default(),
            },
        }],
        text_boxes: Vec::new(),
        shapes: Vec::new(),
        paper_map: None,
    })
}

/// Excel floats a drawing above the cells, so a picture anchored inside a
/// filled panel stays visible. Painting the drawing before the grid put every
/// cell fill on top of it and the picture disappeared entirely (issue #1168).
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn test_anchored_sheet_picture_paints_above_the_cell_fills() {
    use crate::render::pdf::{PaintedKind, compiled_paint_sequence};

    let doc = make_doc(vec![sheet_with_a_picture_over_a_filled_panel()]);
    let output = generate_typst(&doc).unwrap();
    let painted =
        compiled_paint_sequence(&output.source, &output.images, 0).expect("the sheet compiles");

    let picture_at: usize = painted
        .iter()
        .position(|item| item.kind == PaintedKind::Image)
        .unwrap_or_else(|| panic!("the sheet's picture is painted: {painted:?}"));
    let picture = painted[picture_at].clone();
    let covering: Vec<usize> = painted
        .iter()
        .enumerate()
        .filter(|(index, item)| {
            *index != picture_at && item.kind == PaintedKind::Shape && item.covers(&picture)
        })
        .map(|(index, _)| index)
        .collect();

    // Without a fill that reaches over the picture the ordering is untestable,
    // so the panel's coverage is asserted before the order it is painted in.
    assert!(
        !covering.is_empty(),
        "the panel fills must cover the picture's box for this to test anything: {painted:?}"
    );
    assert!(
        covering.iter().all(|index| *index < picture_at),
        "cell fills at {covering:?} paint over the picture at {picture_at}: {painted:?}"
    );
}

/// The same sheet, with `row_count` panel rows of `row_height_pt` each, so a
/// tall one breaks across printed pages the way Typst paginates any grid.
#[cfg(not(target_arch = "wasm32"))]
fn sheet_with_a_picture_over_rows(row_count: usize, row_height_pt: f64) -> Page {
    let Page::Sheet(mut sheet) = sheet_with_a_picture_over_a_filled_panel() else {
        unreachable!("sheet_with_a_picture_over_a_filled_panel builds a sheet page")
    };
    let row = sheet.table.rows[1].clone();
    sheet.table.rows = std::iter::repeat_n(row, row_count)
        .map(|mut row| {
            row.height = Some(row_height_pt);
            row
        })
        .collect();
    Page::Sheet(sheet)
}

/// Excel prints a drawing on the page its anchor sits on. A sheet taller than
/// one page breaks across regions, and a `#place` following the grid resolves
/// against the last of them — which is why the drawings float in the page
/// foreground rather than simply being emitted after the grid (issue #1168).
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn test_a_sheet_taller_than_one_page_keeps_its_drawing_on_the_first() {
    use crate::render::pdf::{PaintedKind, compiled_paint_sequence};

    let doc = make_doc(vec![sheet_with_a_picture_over_rows(20, 100.0)]);
    let output = generate_typst(&doc).unwrap();
    let pictures_on = |page_index: usize| -> usize {
        compiled_paint_sequence(&output.source, &output.images, page_index)
            .unwrap_or_else(|error| panic!("page {page_index} compiles: {error}"))
            .iter()
            .filter(|item| item.kind == PaintedKind::Image)
            .count()
    };

    assert_eq!(
        pictures_on(0),
        1,
        "the anchored picture prints on the sheet's first page"
    );
    assert_eq!(
        pictures_on(1),
        0,
        "the picture must not repeat on, or move to, a continuation page"
    );
}

/// A `#set page` rule carries forward, so a sheet that declares no drawings
/// still inherits the previous sheet's foreground. It must draw nothing there:
/// the layer recognises its own sheet by the marker in its content (#1168).
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn test_a_later_sheet_does_not_repeat_the_previous_sheets_drawings() {
    use crate::render::pdf::{PaintedKind, compiled_paint_sequence};

    let Page::Sheet(mut plain) = sheet_with_a_picture_over_a_filled_panel() else {
        unreachable!("sheet_with_a_picture_over_a_filled_panel builds a sheet page")
    };
    plain.name = "Data".to_string();
    plain.images.clear();

    let doc = make_doc(vec![
        sheet_with_a_picture_over_a_filled_panel(),
        Page::Sheet(plain),
    ]);
    let output = generate_typst(&doc).unwrap();
    let pictures_on = |page_index: usize| -> usize {
        compiled_paint_sequence(&output.source, &output.images, page_index)
            .unwrap_or_else(|error| panic!("page {page_index} compiles: {error}"))
            .iter()
            .filter(|item| item.kind == PaintedKind::Image)
            .count()
    };

    assert_eq!(pictures_on(0), 1, "the first sheet keeps its picture");
    assert_eq!(
        pictures_on(1),
        0,
        "a sheet with no drawings of its own prints none"
    );
}

/// Restate the drawing geometry of the public #982 workbook without making
/// the regression depend on an installed Segoe UI face. The original fits at
/// 82%; its 100% control splits at a 1,070pt column group. Both native exports
/// keep the same declared chart and picture dimensions before scaling.
#[cfg(not(target_arch = "wasm32"))]
fn gift_drawing_origin_probe(scale: f64) -> Vec<crate::render::pdf::PaintedPrimitive> {
    gift_drawing_origin_probe_with_grid_scale(scale, true)
}

#[cfg(not(target_arch = "wasm32"))]
fn gift_drawing_origin_probe_with_grid_scale(
    scale: f64,
    fitted_grid: bool,
) -> Vec<crate::render::pdf::PaintedPrimitive> {
    gift_drawing_origin_probe_with_chart(scale, fitted_grid, |_| {})
}

#[cfg(not(target_arch = "wasm32"))]
fn gift_drawing_origin_probe_with_chart(
    scale: f64,
    fitted_grid: bool,
    configure: impl FnOnce(&mut Chart),
) -> Vec<crate::render::pdf::PaintedPrimitive> {
    let mut sheet = sheet_page_with_chart_print_scale(scale);
    // Excel's whole-point A3 landscape box (issue #1730).
    sheet.size = PageSize {
        width: 1_191.0,
        height: 842.0,
    };
    sheet.margins = Margins {
        top: 54.0,
        bottom: 54.0,
        left: 50.0,
        right: 50.0,
    };
    sheet.table = Table {
        rows: vec![TableRow {
            cant_split: false,
            cells: vec![TableCell::default()],
            height: Some(20.0),
            minimum_height: None,
        }],
        column_widths: vec![if scale == 1.0 { 1_070.0 } else { 1_078.3 }],
        centers_between_print_margins: true,
        print_scale: (fitted_grid && scale < 1.0).then_some(scale),
        ..Table::default()
    };
    let chart = &mut sheet.charts[0];
    chart.placement = Some(crate::ir::SheetChartPlacement {
        x_offset_pt: 285.9874 * scale,
        y_offset_pt: 78.0126 * scale,
        width: 1_015.978_4,
        height: 307.9732,
        print_scale: scale,
        clip_window: None,
    });
    chart.chart.host = crate::ir::ChartHost::Spreadsheet;
    chart.chart.chart_type = ChartType::Column;
    chart.chart.text_font_family = Some("Calibri".to_string());
    chart.chart.text_style.size_pt = Some(9.0);
    chart.chart.categories = [
        "Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec",
    ]
    .into_iter()
    .map(str::to_string)
    .collect();
    chart.chart.series[0].values = vec![
        30.0, 0.0, 0.0, 20.0, 0.0, 180.0, 70.0, 0.0, 0.0, 0.0, 0.0, 0.0,
    ];
    chart.chart.title = None;
    chart.chart.has_legend = true;
    chart.chart.legend_position = LegendPosition::Bottom;
    chart.chart.auto_title_deleted = true;
    chart.chart.chart_area_fill = crate::ir::ChartAreaFill::Solid(Color {
        r: 255,
        g: 255,
        b: 255,
    });
    chart.chart.chart_area_outline = ChartAreaOutline::Suppressed;
    configure(&mut chart.chart);

    let Page::Sheet(picture_sheet) = sheet_with_a_picture_over_a_filled_panel() else {
        unreachable!("the picture helper builds a sheet")
    };
    sheet.images = picture_sheet.images;
    let picture = &mut sheet.images[0];
    picture.x_offset_pt = 10.935437 * scale;
    picture.y_offset_pt = 467.40316 * scale;
    picture.image.width = Some(234.94803 * scale);
    picture.image.height = Some(171.0504 * scale);

    let output = generate_typst(&make_doc(vec![Page::Sheet(sheet)])).unwrap();
    crate::render::pdf::compiled_paint_sequence(&output.source, &output.images, 0)
        .expect("the drawing-origin probe compiles")
}

#[cfg(not(target_arch = "wasm32"))]
fn assert_gift_drawing_bounds(
    scale: f64,
    expected_chart: (f64, f64, f64, f64),
    expected_image: (f64, f64, f64, f64),
) {
    use crate::render::pdf::PaintedKind;

    let painted = gift_drawing_origin_probe(scale);
    let chart = painted
        .iter()
        .find(|item| {
            item.kind == PaintedKind::Shape
                && ((item.bounds.2 - item.bounds.0) - 1_015.978_4 * scale).abs() < 0.01
                && ((item.bounds.3 - item.bounds.1) - 307.9732 * scale).abs() < 0.01
        })
        .expect("the chart paints its full declared frame");
    let image = painted
        .iter()
        .find(|item| item.kind == PaintedKind::Image)
        .expect("the anchored image is present");
    for (name, actual, expected) in [
        ("chart", chart.bounds, expected_chart),
        ("image", image.bounds, expected_image),
    ] {
        for (edge, actual, expected) in [
            ("left", actual.0, expected.0),
            ("top", actual.1, expected.1),
            ("right", actual.2, expected.2),
            ("bottom", actual.3, expected.3),
        ] {
            assert!(
                (actual - expected).abs() < 0.01,
                "{name} {edge} at {scale}: got {actual}pt, expected {expected}pt"
            );
        }
    }
}

/// Fresh native Excel page-2 frame/image bounds for issue #1542. This checks
/// compiled page coordinates, so moving a grid-only marker cannot satisfy it.
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn fitted_drawing_frames_use_the_native_sheet_origin() {
    assert_gift_drawing_bounds(
        0.82,
        (289.4497, 117.2703, 1_122.552_0, 369.8083),
        (63.90705, 436.57063, 256.56445, 576.83193),
    );
}

/// The 100% control's chart frame matches the native trace
/// (344.9874..1360.965pt): on Excel's whole-point 1,191pt page the centred
/// grid lands on `floor(50 + (1091 - 1070) / 2) - 1 = 59pt` (issues #1110,
/// #1730). The fractional page left it 0.275pt right. The anchored image
/// moves with the grid.
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn unscaled_drawing_frames_keep_their_existing_origin() {
    assert_gift_drawing_bounds(
        1.0,
        (344.9874, 132.0126, 1_360.965_8, 439.9858),
        (69.935437, 521.40316, 304.883467, 692.45356),
    );
}

/// Native Excel for Mac 16.112 exports of the gift workbook put the column
/// plot's top gridline 11 sheet points below the chart frame and its bottom
/// axis rule 48.793 sheet points (11 + the 9pt category and legend bands)
/// above the frame's bottom edge, at the fitted 0.82 print scale (frame top
/// 117.2703pt, rules 126.2903..329.7977pt) and at the unscaled control (frame
/// top 132.0126pt, rules 143.0126..391.1924pt) alike. The chart content
/// therefore shares the frame's fitted sheet origin rather than keeping the
/// converter's physical one, which sat 0.854 sheet points lower at 0.82 and
/// left the unscaled plot 0.854pt high (issue #1607).
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn worksheet_column_plot_edges_follow_native_at_every_print_scale() {
    for (scale, expected_top, expected_bottom) in
        [(1.0, 143.0126, 391.1924), (0.82, 126.2903, 329.7977)]
    {
        let rules: Vec<f64> = gift_drawing_origin_probe(scale)
            .into_iter()
            .filter(|item| {
                item.stroke.is_some()
                    && item.bounds.2 - item.bounds.0 > 700.0 * scale
                    && item.bounds.3 - item.bounds.1 < 1.0
            })
            .map(|item| (item.bounds.1 + item.bounds.3) / 2.0)
            .collect();
        assert!(
            rules.len() >= 11,
            "at {scale}: expected the plot's value rules, got {rules:?}"
        );
        let top: f64 = rules.iter().copied().fold(f64::INFINITY, f64::min);
        let bottom: f64 = rules.iter().copied().fold(f64::NEG_INFINITY, f64::max);
        assert!(
            (top - expected_top).abs() < 0.02,
            "plot top rule at {scale}: got {top}pt, native {expected_top}pt"
        );
        assert!(
            (bottom - expected_bottom).abs() < 0.02,
            "plot bottom rule at {scale}: got {bottom}pt, native {expected_bottom}pt"
        );
    }
}

/// The translation the fitted sheet origin applies to the chart frame at
/// `scale`, read off the compiled frame itself: its bounds with the grid on
/// the physical origin against the same grid on the fitted one.
#[cfg(not(target_arch = "wasm32"))]
fn fitted_frame_shift(scale: f64) -> (f64, f64) {
    use crate::render::pdf::PaintedKind;

    let frame_origin = |fitted_grid: bool| {
        gift_drawing_origin_probe_with_grid_scale(scale, fitted_grid)
            .into_iter()
            .find(|item| {
                item.kind == PaintedKind::Shape
                    && ((item.bounds.2 - item.bounds.0) - 1_015.978_4 * scale).abs() < 0.01
                    && ((item.bounds.3 - item.bounds.1) - 307.9732 * scale).abs() < 0.01
            })
            .map(|item| (item.bounds.0, item.bounds.1))
            .expect("the chart paints its full declared frame")
    };
    let physical = frame_origin(false);
    let fitted = frame_origin(true);
    let shift = (fitted.0 - physical.0, fitted.1 - physical.1);
    assert!(
        shift.0.abs() > 0.05 || shift.1.abs() > 0.05,
        "the probe must move the frame onto a distinct fitted origin: {shift:?}"
    );
    shift
}

/// Check that every text run of a fitted chart followed its frame onto the
/// fitted sheet origin: a run either moves by exactly the frame's shift, or
/// it is value-axis chrome that Excel seats on absolute whole sheet points
/// (#1471) and so moves by a whole number of printed sheet points instead.
/// Returns how many runs moved with the frame exactly.
#[cfg(not(target_arch = "wasm32"))]
fn assert_text_runs_follow_the_frame(
    context: &str,
    scale: f64,
    physical: &[(f64, f64, f64, f64)],
    fitted: &[(f64, f64, f64, f64)],
    (dx, dy): (f64, f64),
) -> usize {
    assert!(
        !physical.is_empty(),
        "{context}: the chart must contain text"
    );
    assert_eq!(
        physical.len(),
        fitted.len(),
        "{context}: the runs must not reflow"
    );
    let mut exact: usize = 0;
    for (index, (before, after)) in physical.iter().zip(fitted).enumerate() {
        let moved_sheet_pt: f64 = (after.1 - before.1) / scale;
        let with_frame: bool = (after.1 - before.1 - dy).abs() < 0.01;
        let on_whole_sheet_points: bool =
            (moved_sheet_pt - moved_sheet_pt.round()).abs() < 0.01 && moved_sheet_pt.abs() <= 2.0;
        assert!(
            (after.0 - before.0 - dx).abs() < 0.01 && (with_frame || on_whole_sheet_points),
            "{context}, run {index}: did not follow the frame's ({dx}, {dy})pt shift: {before:?} -> {after:?}"
        );
        exact += usize::from(with_frame);
    }
    assert!(
        exact > 0,
        "{context}: no run followed the frame exactly, so the shift is not the frame's"
    );
    exact
}

/// Excel lays a chart out inside the frame it paints, so the fitted origin
/// correction of #1542 carries the chart's text with the frame: every run
/// moves by the frame's own shift, none stays on the physical origin
/// (issue #1607).
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn fitted_drawing_frames_carry_chart_text_with_the_frame() {
    use crate::render::pdf::PaintedKind;

    let text_bounds = |fitted_grid| {
        gift_drawing_origin_probe_with_grid_scale(0.82, fitted_grid)
            .into_iter()
            .filter(|item| item.kind == PaintedKind::Text)
            .map(|item| item.bounds)
            .collect::<Vec<_>>()
    };
    let shift = fitted_frame_shift(0.82);
    let physical = text_bounds(false);
    let fitted = text_bounds(true);
    assert_text_runs_follow_the_frame("gift chart at 0.82", 0.82, &physical, &fitted, shift);
    // The category labels and the legend sit under the plot's bottom rule
    // (329.80pt on the page) and are not snapped, so they carry the frame's
    // exact shift; only the value labels above it may re-round.
    for (index, (before, after)) in physical.iter().zip(&fitted).enumerate() {
        if before.1 < 330.0 {
            continue;
        }
        assert!(
            (after.1 - before.1 - shift.1).abs() < 0.01,
            "run {index} below the plot did not follow the frame's {}pt shift: {before:?} -> {after:?}",
            shift.1
        );
    }
}

/// The plot's top and bottom rules are laid out from the frame's edges, so
/// they follow the frame onto the fitted origin by exactly its shift. The
/// interior gridlines snap to whole sheet points on that origin and are
/// pinned against native by `worksheet_column_plot_edges_follow_native_at_every_print_scale`
/// and the sheet-space snapping tests (issue #1607).
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn fitted_drawing_frames_carry_the_plot_edges_with_the_frame() {
    let plot_edges = |fitted_grid| {
        let rules: Vec<(f64, f64)> = gift_drawing_origin_probe_with_grid_scale(0.82, fitted_grid)
            .into_iter()
            .filter(|item| {
                item.stroke.is_some()
                    && item.bounds.2 - item.bounds.0 > 700.0
                    && item.bounds.3 - item.bounds.1 < 1.0
            })
            .map(|item| (item.bounds.0, (item.bounds.1 + item.bounds.3) / 2.0))
            .collect();
        assert!(rules.len() >= 5, "the probe must contain plot gridlines");
        let top = rules
            .iter()
            .copied()
            .min_by(|a, b| a.1.total_cmp(&b.1))
            .expect("a top rule");
        let bottom = rules
            .iter()
            .copied()
            .max_by(|a, b| a.1.total_cmp(&b.1))
            .expect("a bottom rule");
        (top, bottom)
    };
    let (dx, dy) = fitted_frame_shift(0.82);
    let (before_top, before_bottom) = plot_edges(false);
    let (after_top, after_bottom) = plot_edges(true);
    for (name, before, after) in [
        ("top", before_top, after_top),
        ("bottom", before_bottom, after_bottom),
    ] {
        assert!(
            (after.0 - before.0 - dx).abs() < 0.01 && (after.1 - before.1 - dy).abs() < 0.01,
            "plot {name} rule did not follow the frame's ({dx}, {dy})pt shift: {before:?} -> {after:?}"
        );
    }
}

/// The bottom legend's filled key is seated from the frame's bottom edge and
/// follows it onto the fitted origin like the rest of the content.
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn fitted_drawing_frames_carry_the_legend_key_with_the_frame() {
    use crate::render::pdf::PaintedKind;

    let key = |fitted_grid| {
        gift_drawing_origin_probe_with_grid_scale(0.82, fitted_grid)
            .into_iter()
            .find(|item| {
                item.kind == PaintedKind::Shape
                    && item.stroke.is_none()
                    && item.bounds.1 > 340.0
                    && item.bounds.2 - item.bounds.0 < 25.0
                    && item.bounds.3 - item.bounds.1 < 10.0
            })
            .expect("the bottom legend contains a filled key")
            .bounds
    };
    let (dx, dy) = fitted_frame_shift(0.82);
    let before = key(false);
    let after = key(true);
    for (before, after, offset) in [
        (before.0, after.0, dx),
        (before.1, after.1, dy),
        (before.2, after.2, dx),
        (before.3, after.3, dy),
    ] {
        assert!(
            (after - before - offset).abs() < 0.01,
            "legend key edge did not follow the frame's shift {offset}pt: {before} -> {after}"
        );
    }
}

#[cfg(not(target_arch = "wasm32"))]
#[test]
fn fitted_drawing_frames_preserve_chart_text_flow_at_other_scales() {
    use crate::render::pdf::PaintedKind;

    for scale in [0.64, 0.78] {
        for chart_type in [ChartType::Column, ChartType::Bar, ChartType::Line] {
            let bounds = |fitted_grid| {
                gift_drawing_origin_probe_with_chart(scale, fitted_grid, |chart| {
                    chart.chart_type = chart_type.clone();
                    chart.title = Some("Budget by month\nPlanned and actual spending".to_string());
                    chart.auto_title_deleted = false;
                    chart.series[0].name = Some("Planned spending\nCurrent year".to_string());
                    chart.categories[0] = "Beginning of January".to_string();
                })
                .into_iter()
                .filter(|item| item.kind == PaintedKind::Text)
                .map(|item| item.bounds)
                .collect::<Vec<_>>()
            };
            let shift = fitted_frame_shift(scale);
            let _ = assert_text_runs_follow_the_frame(
                &format!("{chart_type:?} at {scale}"),
                scale,
                &bounds(false),
                &bounds(true),
                shift,
            );
        }
    }
}

#[test]
fn header_word_measurement_does_not_break_at_formatting_run_boundaries() {
    for word in ["International", "Documentation"] {
        let unsplit = header_text_paragraph(word, arial(12.0));
        let mut split = header_text_paragraph(&word[..5], arial(12.0));
        split
            .elements
            .extend(header_text_paragraph(&word[5..], arial(12.0)).elements);
        assert_eq!(
            hf_paragraph_lines(&split, 50.0).len(),
            hf_paragraph_lines(&unsplit, 50.0).len(),
            "splitting {word} into identical-format runs must preserve its line count"
        );
    }
}

#[test]
fn header_trailing_space_does_not_create_an_empty_wrapped_line() {
    let paragraph = header_text_paragraph("International ", arial(12.0));
    assert_eq!(hf_paragraph_lines(&paragraph, 50.0).len(), 1);
}

#[cfg(not(target_arch = "wasm32"))]
#[test]
fn wrapped_native_header_fixture_keeps_body_below_every_header_line() {
    let data: &[u8] =
        include_bytes!("../../../../tests/fixtures/docx/issue-2056-wrapped-header.docx");
    let (document, _) = crate::parser::Parser::parse(
        &crate::parser::docx::DocxParser,
        data,
        &crate::config::ConvertOptions::default(),
    )
    .unwrap();
    let header = baselines_of(&document, "Header");
    let body = baselines_of(&document, "Body");
    assert!(header.len() > 1);
    assert!(
        body[0] > *header.last().unwrap(),
        "body must follow the complete wrapped header: {header:?}, {body:?}"
    );
}

/// The document's own language reaches Typst, which drives its line breaking
/// and the language the PDF declares (`/Lang`). The direction is stated with it
/// because Typst derives `dir: auto` from the language, and the language must
/// not turn a left-to-right document's paragraphs around.
#[test]
fn test_document_language_is_set_for_the_whole_document() {
    let mut doc = make_doc(vec![make_flow_page(vec![make_paragraph("Aftale")])]);
    doc.styles.default_language = Some(crate::ir::DocumentLanguage {
        language: "da".to_string(),
        region: Some("DK".to_string()),
    });
    let result = generate_typst(&doc).unwrap().source;
    let preamble_end = result.find("#set page").unwrap_or(result.len());
    assert!(
        result[..preamble_end].contains(r#"#set text(lang: "da", region: "DK", dir: ltr)"#),
        "the document language must precede the first page: {result}"
    );
}

#[test]
fn test_document_language_without_region() {
    let mut doc = make_doc(vec![make_flow_page(vec![make_paragraph("Vertrag")])]);
    doc.styles.default_language = Some(crate::ir::DocumentLanguage {
        language: "de".to_string(),
        region: None,
    });
    let result = generate_typst(&doc).unwrap().source;
    assert!(
        result.contains(r#"#set text(lang: "de", dir: ltr)"#),
        "a language without a region must still be set: {result}"
    );
}

/// A workbook, or any document that states no language, keeps Typst's default.
#[test]
fn test_no_document_language_sets_none() {
    let doc = make_doc(vec![make_flow_page(vec![make_paragraph("Agreement")])]);
    let result = generate_typst(&doc).unwrap().source;
    assert!(
        !result.contains("lang:"),
        "no language may be invented: {result}"
    );
}

/// Which story of a native Word probe's base fixture a test varies.
#[cfg(not(target_arch = "wasm32"))]
#[derive(Clone, Copy)]
enum ProbeStory {
    Header,
    Footer,
}

/// The first baseline of each line `labels` names, top to bottom, in a native
/// Word probe's base fixture once `vary` has varied the chosen story's
/// paragraphs as the probe's one-factor XML patch does, or `None` where
/// `face` does not shape them on this runner. A label that wraps or repeats
/// contributes every distinct baseline it takes.
#[cfg(not(target_arch = "wasm32"))]
fn probe_story_baselines_pt(
    fixture: &[u8],
    story: ProbeStory,
    face: &str,
    labels: &[&str],
    vary: impl FnOnce(&mut Vec<crate::ir::HeaderFooterParagraph>),
) -> Option<Vec<f64>> {
    let (mut document, _warnings) = crate::parser::Parser::parse(
        &crate::parser::docx::DocxParser,
        fixture,
        &crate::config::ConvertOptions::default(),
    )
    .expect("the probe base fixture should parse");
    let Page::Flow(page) = &mut document.pages[0] else {
        panic!("the probe base fixture is a flow document");
    };
    let hf: &mut HeaderFooter = match story {
        ProbeStory::Header => page.header.as_mut(),
        ProbeStory::Footer => page.footer.as_mut(),
    }
    .expect("the probe base fixture has the story it varies");
    vary(&mut hf.paragraphs);
    if !shaped_by(&document, labels[0], &[face]) {
        return None; // the face is unavailable on this runner
    }
    Some(
        labels
            .iter()
            .flat_map(|label| baselines_of(&document, label))
            .collect(),
    )
}

/// An empty paragraph the parser would read from a probe's added `w:p`, its
/// mark in the face and size of `like`'s first run.
#[cfg(not(target_arch = "wasm32"))]
fn empty_probe_paragraph(
    like: &crate::ir::HeaderFooterParagraph,
) -> crate::ir::HeaderFooterParagraph {
    let mut paragraph = like.clone();
    let mark: TextStyle = match like.elements.first() {
        Some(HFInline::Run(run)) => run.style.clone(),
        _ => panic!("the probe paragraph starts with a run"),
    };
    paragraph.elements.clear();
    paragraph.style.paragraph_mark_text_style = Some(Box::new(mark));
    paragraph
}

/// Assert each probe variant's baselines against Word's.
///
/// Word puts every baseline on its 0.24pt export grid, so each must land
/// within one grid step. The line that carries a `w:before` gets one more:
/// Word drew each such line one 0.24pt device pixel higher than the gap it
/// states, in headers and footers alike, where the next line keeps the full
/// gap (recorded in #1874).
#[cfg(not(target_arch = "wasm32"))]
fn assert_probe_baselines(name: &str, got: &[f64], word: &[f64], carries_before: Option<usize>) {
    assert_eq!(
        got.len(),
        word.len(),
        "{name}: lines {got:?} against Word's {word:?}"
    );
    for (index, (got_pt, word_pt)) in got.iter().zip(word).enumerate() {
        let tolerance_pt: f64 = if carries_before == Some(index) {
            0.35
        } else {
            0.25
        };
        assert!(
            (got_pt - word_pt).abs() < tolerance_pt,
            "{name}: line {index} at {got_pt}pt where Word draws it at {word_pt}pt \
             (all lines {got:?} against {word:?})"
        );
    }
}

type ProbeVary = fn(&mut Vec<crate::ir::HeaderFooterParagraph>);

/// The drawn header keeps Word's paragraph gaps and line multiples.
///
/// Word for Mac 16.114.3 exports of `scripts/probes/issue-2056-header-spacing.json`:
/// three Arial 12pt header paragraphs `w:header` 36pt below the page top. Word
/// lowers each later line by the first `w:before` and by the larger of each
/// adjacent `w:after`/`w:before` pair, and spaces lines by their multiple of
/// the 13.8pt line; at 0.5 the first baseline rises as well and the body
/// returns to the 72pt `w:top`. The flowed story drew all of these bunched at
/// 47.25, 61.05 and 74.85pt (issue #2062).
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn drawn_header_lines_keep_words_paragraph_gaps_and_multiples() {
    let fixture: &[u8] =
        include_bytes!("../../../../tests/fixtures/docx/issue-2056-header-spacing.docx");
    fn scale(paragraphs: &mut [crate::ir::HeaderFooterParagraph], factor: f64) {
        for paragraph in paragraphs {
            paragraph.style.line_spacing = Some(crate::ir::LineSpacing::Proportional(factor));
        }
    }
    let variants: [(&str, ProbeVary, [f64; 4], Option<usize>); 7] = [
        ("control", |_| {}, [47.28, 60.96, 74.88, 88.56], None),
        (
            "first-before-120",
            |p| p[0].style.space_before = Some(6.0),
            [53.04, 66.96, 80.88, 94.56],
            Some(0),
        ),
        (
            "first-after-240",
            |p| p[0].style.space_after = Some(12.0),
            [47.28, 72.96, 86.88, 100.56],
            None,
        ),
        (
            "second-before-240",
            |p| p[1].style.space_before = Some(12.0),
            [47.28, 72.72, 86.88, 100.56],
            Some(1),
        ),
        (
            "first-after-240-second-before-360",
            |p| {
                p[0].style.space_after = Some(12.0);
                p[1].style.space_before = Some(18.0);
            },
            [47.28, 78.72, 92.88, 106.56],
            Some(1),
        ),
        (
            "line-360-auto",
            |p| scale(p, 1.5),
            [47.28, 67.92, 88.56, 109.44],
            None,
        ),
        (
            "line-120-auto",
            |p| scale(p, 0.5),
            [41.76, 48.48, 55.44, 83.28],
            None,
        ),
    ];
    for (name, vary, word, carries_before) in variants {
        let Some(got) = probe_story_baselines_pt(
            fixture,
            ProbeStory::Header,
            "Arial",
            &["One", "Two", "Three", "Body"],
            vary,
        ) else {
            return;
        };
        assert_probe_baselines(name, &got, &word, carries_before);
    }
}

/// The drawn header keeps an empty paragraph's line and scales wrapped and
/// empty lines by their multiple.
///
/// Word for Mac 16.114.3 exports of `scripts/probes/issue-2056-header-multiples.json`:
/// an Arial 12pt header paragraph wrapping to three lines, two empty
/// paragraphs and `Last`. Word leaves the two empty lines above `Last`, where
/// the flowed story drew it directly under the wrapped lines at 88.66pt
/// (issue #2062).
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn drawn_header_keeps_empty_lines_and_scales_them_with_wrapped_lines() {
    let fixture: &[u8] =
        include_bytes!("../../../../tests/fixtures/docx/issue-2056-header-multiples.docx");
    fn scale(paragraph: &mut crate::ir::HeaderFooterParagraph, factor: f64) {
        paragraph.style.line_spacing = Some(crate::ir::LineSpacing::Proportional(factor));
    }
    let variants: [(&str, ProbeVary, [f64; 5]); 6] = [
        ("control", |_| {}, [47.28, 60.96, 74.88, 116.16, 130.08]),
        (
            "empty-after-240",
            |p| {
                p[1..3]
                    .iter_mut()
                    .for_each(|paragraph| paragraph.style.space_after = Some(12.0));
            },
            [47.28, 60.96, 74.88, 140.16, 154.08],
        ),
        (
            "empty-line-120-auto",
            |p| {
                p[1..3]
                    .iter_mut()
                    .for_each(|paragraph| scale(paragraph, 0.5))
            },
            [47.28, 60.96, 74.88, 102.48, 116.16],
        ),
        (
            "empty-line-360-auto",
            |p| {
                p[1..3]
                    .iter_mut()
                    .for_each(|paragraph| scale(paragraph, 1.5))
            },
            [47.28, 60.96, 74.88, 130.08, 143.76],
        ),
        (
            "wrapped-line-120-auto",
            |p| scale(&mut p[0], 0.5),
            [41.76, 48.48, 55.44, 95.52, 109.44],
        ),
        (
            "wrapped-line-360-auto",
            |p| scale(&mut p[0], 1.5),
            [47.28, 67.92, 88.56, 137.04, 150.72],
        ),
    ];
    for (name, vary, word) in variants {
        let Some(got) = probe_story_baselines_pt(
            fixture,
            ProbeStory::Header,
            "Arial",
            &["Header", "Last", "Body"],
            vary,
        ) else {
            return;
        };
        assert_probe_baselines(name, &got, &word, None);
    }
}

/// A `w:lineRule="auto"` multiple below 1 scales a header line's whole box.
///
/// Word for Mac 16.114.3 exports of
/// `scripts/probes/issue-2062-header-multiple-seat.json`: two Courier New 48pt
/// header lines, whose 39.96pt ascent share of a 54.38pt line separates the
/// candidate rules. At 0.5 Word seats the first baseline 19.92pt below the
/// band top and at 0.75 30.00pt: the multiple times the natural seat, not the
/// exact line's four-fifths share (21.75 and 32.63pt) nor the natural seat
/// less the lost height (12.77 and 26.37pt). At 1.5 the extra goes below the
/// line.
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn a_header_multiple_below_one_scales_the_whole_line_box() {
    let fixture: &[u8] =
        include_bytes!("../../../../tests/fixtures/docx/issue-2062-header-multiple-seat.docx");
    fn scale(paragraph: &mut crate::ir::HeaderFooterParagraph, factor: f64) {
        paragraph.style.line_spacing = Some(crate::ir::LineSpacing::Proportional(factor));
    }
    let variants: [(&str, ProbeVary, [f64; 3]); 4] = [
        (
            "seat-line-120-auto",
            |p| scale(&mut p[0], 0.5),
            [55.92, 103.20, 128.88],
        ),
        (
            "seat-line-180-auto",
            |p| scale(&mut p[0], 0.75),
            [66.00, 116.64, 142.32],
        ),
        (
            "seat-line-360-auto",
            |p| scale(&mut p[0], 1.5),
            [76.08, 157.44, 183.12],
        ),
        (
            "next-line-120-auto",
            |p| scale(&mut p[1], 0.5),
            [76.08, 110.40, 128.88],
        ),
    ];
    for (name, vary, word) in variants {
        let Some(got) = probe_story_baselines_pt(
            fixture,
            ProbeStory::Header,
            "Courier New",
            &["Seat", "Next", "Body"],
            vary,
        ) else {
            return;
        };
        assert_probe_baselines(name, &got, &word, None);
    }
}

/// The drawn footer stacks Word's line boxes, gaps and empty lines up from its
/// anchor.
///
/// Word for Mac 16.114.3 exports of `scripts/probes/issue-2062-footer-spacing.json`:
/// three Arial 12pt footer paragraphs over a 36pt `w:footer`. An empty
/// paragraph or an interior gap lifts every line above it; a multiple above 1
/// adds its extra below each line, lifting the lines above it too, and one
/// below 1 shrinks each box; a first `w:before` moves no line. The flowed
/// story dropped all of these (issue #2062).
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn drawn_footer_lines_stack_words_boxes_gaps_and_empty_lines_up_from_the_anchor() {
    let fixture: &[u8] =
        include_bytes!("../../../../tests/fixtures/docx/issue-2062-footer-spacing.docx");
    fn scale(paragraph: &mut crate::ir::HeaderFooterParagraph, factor: f64) {
        paragraph.style.line_spacing = Some(crate::ir::LineSpacing::Proportional(factor));
    }
    let variants: [(&str, ProbeVary, [f64; 3], Option<usize>); 11] = [
        ("control", |_| {}, [775.68, 789.60, 803.28], None),
        (
            "trailing-empty",
            |p| {
                let empty = empty_probe_paragraph(&p[2]);
                p.push(empty);
            },
            [762.00, 775.68, 789.60],
            None,
        ),
        (
            "interior-empty",
            |p| {
                let empty = empty_probe_paragraph(&p[0]);
                p.insert(1, empty);
            },
            [762.00, 789.60, 803.28],
            None,
        ),
        (
            "first-before-240",
            |p| p[0].style.space_before = Some(12.0),
            [775.44, 789.60, 803.28],
            Some(0),
        ),
        (
            "first-after-240",
            |p| p[0].style.space_after = Some(12.0),
            [763.68, 789.60, 803.28],
            None,
        ),
        (
            "second-before-240",
            |p| p[1].style.space_before = Some(12.0),
            [763.68, 789.36, 803.28],
            Some(1),
        ),
        (
            "last-after-240",
            |p| p[2].style.space_after = Some(12.0),
            [763.68, 777.60, 791.28],
            None,
        ),
        (
            "line-360-auto",
            |p| p.iter_mut().for_each(|paragraph| scale(paragraph, 1.5)),
            [755.04, 775.68, 796.56],
            None,
        ),
        (
            "line-120-auto",
            |p| p.iter_mut().for_each(|paragraph| scale(paragraph, 0.5)),
            [790.80, 797.76, 804.72],
            None,
        ),
        (
            "last-line-360-auto",
            |p| scale(&mut p[2], 1.5),
            [768.96, 782.64, 796.56],
            None,
        ),
        (
            "first-line-120-auto",
            |p| scale(&mut p[0], 0.5),
            [777.12, 789.60, 803.28],
            None,
        ),
    ];
    for (name, vary, word, carries_before) in variants {
        let Some(got) = probe_story_baselines_pt(
            fixture,
            ProbeStory::Footer,
            "Arial",
            &["One", "Two", "Three"],
            vary,
        ) else {
            return;
        };
        assert_probe_baselines(name, &got, &word, carries_before);
    }
}

/// Word for Mac 16.118 export of twelve header and twelve footer text boxes.
/// Boxes 1 to 5 and 11 paint nothing; the others paint what they state, or
/// what their `<wps:style>` references where they state nothing (issues #2691
/// and #2426). An unpainted box used to reach Typst as a bare `rect`, which
/// strokes itself in black.
#[test]
fn header_and_footer_boxes_paint_only_what_word_paints() {
    let fixture: &[u8] =
        include_bytes!("../../../../tests/fixtures/docx/issue-2691-header-footer-box-paint.docx");
    let (document, _) = crate::parser::Parser::parse(
        &crate::parser::docx::DocxParser,
        fixture,
        &crate::config::ConvertOptions::default(),
    )
    .expect("the fixture parses");
    let Page::Flow(page) = &document.pages[0] else {
        panic!("a flow page");
    };
    let accent = Color::new(0x4F, 0x81, 0xBD);
    let red = Color::new(0xFF, 0, 0);
    let expected = [
        (None, None, Some((2.0, accent))),
        (None, None, Some((1.0, accent))),
        (None, None, Some((1.0, red))),
        (Some(Color::new(0xFF, 0xFF, 0)), None, None),
        (
            Some(Color::new(0xB9, 0xCD, 0xE5)),
            None,
            Some((2.0, accent)),
        ),
        (Some(red), Some(0.5), None),
    ];
    for story in [&page.header, &page.footer] {
        let painted: Vec<_> = story
            .as_ref()
            .expect("a story")
            .shapes
            .iter()
            .map(|element| match &element.content {
                crate::ir::HeaderFooterShapeContent::Shape(shape) => (
                    shape.fill,
                    shape.opacity,
                    shape.stroke.as_ref().map(|line| (line.width, line.color)),
                ),
                other => panic!("only shapes are anchored: {other:?}"),
            })
            .collect();
        assert_eq!(painted, expected);
    }
}

/// Word for Mac 16.118 paints both stories before the body, a `behindDoc="0"`
/// box and its text included, so neither a filled box's own text nor the body
/// text it crosses is hidden (issue #2691).
#[test]
fn a_filled_header_box_in_front_of_the_text_hides_no_text() {
    let fixture: &[u8] =
        include_bytes!("../../../../tests/fixtures/docx/issue-2691-header-footer-box-paint.docx");
    let (mut document, _) = crate::parser::Parser::parse(
        &crate::parser::docx::DocxParser,
        fixture,
        &crate::config::ConvertOptions::default(),
    )
    .expect("the fixture parses");
    let Page::Flow(page) = &mut document.pages[0] else {
        panic!("a flow page");
    };
    for story in [&mut page.header, &mut page.footer] {
        for shape in &mut story.as_mut().expect("a story").shapes {
            shape.behind_text = false;
        }
    }
    let source = generate_typst(&document)
        .expect("the source generates")
        .source;
    let background = source.find("background: ").expect("a background layer");
    let last_fill = source.rfind("rgb(255, 255, 0").expect("the yellow boxes");
    let first_label = source.find("[1]").expect("the first box's text");
    assert!(!source.contains("foreground: "), "{source}");
    assert!(
        background < last_fill && last_fill < first_label,
        "{source}"
    );
}

/// Word for Mac 16.118 export of ten header and six footer text boxes, placed
/// by offset or alignment against the page, its margins, the four margin strips,
/// the column and the paragraph. Each box is 70 by 18pt with an 8pt left inset
/// (issue #2852).
///
/// Boxes 1, 2, 11 and 12 are measured from the story's second paragraph, whose
/// own place depends on the host's fonts, so their heights are read from it.
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn header_and_footer_boxes_and_their_text_sit_where_word_puts_them() {
    let fixture: &[u8] =
        include_bytes!("../../../../tests/fixtures/docx/issue-2852-header-footer-box-anchors.docx");
    let (document, _) = crate::parser::Parser::parse(
        &crate::parser::docx::DocxParser,
        fixture,
        &crate::config::ConvertOptions::default(),
    )
    .expect("the fixture parses");
    let Page::Flow(page) = &document.pages[0] else {
        panic!("a flow page");
    };
    let word_boxes: [(f64, f64); 16] = [
        (300.0, 0.0),
        (425.3, 20.0),
        (272.6, 100.0),
        (525.3, 0.0),
        (262.6, 132.0),
        (25.0, 150.0),
        (510.3, 426.9),
        (500.3, 703.9),
        (10.0, 721.9),
        (0.0, 411.9),
        (300.0, 0.0),
        (425.3, -20.0),
        (272.6, 726.9),
        (525.3, 823.9),
        (262.6, 823.9),
        (425.3, 650.0),
    ];
    let header = page.header.as_ref().expect("a header");
    let footer = page.footer.as_ref().expect("a footer");
    let boxes: Vec<(HfFramePlacement, f64)> = [(header, false), (footer, true)]
        .into_iter()
        .flat_map(|(story, is_footer)| {
            story.shapes.iter().map(move |element| {
                let frame = &element.frame;
                let size = (element.width, element.height);
                let placement = hf_frame_placement(story, frame, size, page, &page.size, is_footer)
                    .expect("every box has a place");
                let origin_y = match frame.vertical_anchor {
                    FrameAnchor::Text => {
                        hf_story_paragraph_span_pt(story, 1, &page.size, 468.0, is_footer)
                            .expect("a second paragraph")
                            .0
                    }
                    _ => 0.0,
                };
                (placement, origin_y)
            })
        })
        .collect();
    assert_eq!(boxes.len(), word_boxes.len());
    let runs = placed_runs(&document);
    for (((placement, origin_y), (word_x, word_y)), label) in boxes.iter().zip(word_boxes).zip(1..)
    {
        let y: f64 = placement.y - origin_y;
        assert!(
            (placement.x - word_x).abs() < 0.3 && (y - word_y).abs() < 0.3,
            "box {label} is at ({}, {y}), not Word's ({word_x}, {word_y})",
            placement.x,
        );
        let run = runs
            .iter()
            .find(|run| run.text == label.to_string())
            .unwrap_or_else(|| panic!("box {label} lost its text"));
        assert!(
            (run.left_pt - placement.x - 8.0).abs() < 0.3,
            "the text of box {label} starts at {}, not 8pt inside {}",
            run.left_pt,
            placement.x
        );
        assert!(
            (placement.y..placement.y + 18.0).contains(&run.baseline_pt),
            "the text of box {label} is at {}, outside its box at {}",
            run.baseline_pt,
            placement.y
        );
    }
}

/// A drawing's text takes no line in its story, so a tall header of page
/// anchored boxes leaves the body where it is (issue #2852).
#[test]
fn the_text_of_a_header_box_adds_nothing_to_the_header_height() {
    let fixture: &[u8] =
        include_bytes!("../../../../tests/fixtures/docx/issue-2691-header-footer-box-paint.docx");
    let (document, _) = crate::parser::Parser::parse(
        &crate::parser::docx::DocxParser,
        fixture,
        &crate::config::ConvertOptions::default(),
    )
    .expect("the fixture parses");
    let Page::Flow(page) = &document.pages[0] else {
        panic!("a flow page");
    };
    let header = page.header.as_ref().expect("a header");
    let mut without_boxes = header.clone();
    without_boxes
        .paragraphs
        .retain(|paragraph| paragraph.frame.is_none());
    assert_eq!(header.paragraphs.len(), without_boxes.paragraphs.len() + 12);
    for line_heights in [HfLineHeights::Natural, HfLineHeights::Declared] {
        assert_eq!(
            hf_content_height_pt(header, None, false, 400.0, line_heights),
            hf_content_height_pt(&without_boxes, None, false, 400.0, line_heights)
        );
    }
}
