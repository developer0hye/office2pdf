//! Which texts of a document need the font search (issue #2938).

use std::collections::BTreeMap;

use super::*;
use crate::ir::{
    FixedElement, FixedPage, FlowPage, FrameAnchor, HeaderFooterFrame, HeaderFooterParagraph,
    HeaderFooterShape, List, ListItem, ListKind, ListLevelStyle, Margins, Metadata,
    NumberingPattern, PageSize, ParagraphStyle, SmartArt, SmartArtNode, TableCell, TableRow,
};

const LATIN: &str = "Pier 4";
const HANGUL: &str = "항만 4";

fn style(latin: Option<&str>, east_asian: Option<&str>) -> TextStyle {
    TextStyle {
        font_family: latin.map(str::to_string),
        east_asian_font_family: east_asian.map(str::to_string),
        ..TextStyle::default()
    }
}

fn run(text: &str, latin: Option<&str>, east_asian: Option<&str>) -> Run {
    Run {
        text: text.to_string(),
        style: style(latin, east_asian),
        href: None,
        footnote: None,
        inline_box: None,
    }
}

fn paragraph(runs: Vec<Run>) -> Paragraph {
    Paragraph {
        style: ParagraphStyle::default(),
        runs,
    }
}

fn table(runs: Vec<Run>) -> Table {
    Table {
        rows: vec![TableRow {
            cells: vec![TableCell {
                content: vec![Block::Paragraph(paragraph(runs))],
                ..TableCell::default()
            }],
            height: None,
            minimum_height: None,
            cant_split: false,
        }],
        column_widths: vec![100.0],
        ..Table::default()
    }
}

fn document(pages: Vec<Page>) -> Document {
    Document {
        metadata: Metadata::default(),
        pages,
        styles: StyleSheet::default(),
    }
}

fn flow_document(content: Vec<Block>, header: Option<HeaderFooter>) -> Document {
    document(vec![Page::Flow(FlowPage {
        first_header: None,
        even_pages: None,
        first_footer: None,
        size: PageSize::default(),
        margins: Margins::default(),
        content,
        header,
        footer: None,
        columns: None,
        line_grid_pitch: None,
        line_grid_snaps_lines: false,
        page_numbering: None,
        page_borders: None,
        line_numbering: None,
        vertical_alignment: None,
    })])
}

fn body(run: Run) -> Document {
    flow_document(vec![Block::Paragraph(paragraph(vec![run]))], None)
}

fn note(note: Run) -> Document {
    body(Run {
        footnote: Some(vec![note]),
        ..run(LATIN, Some("Arial"), None)
    })
}

fn list(level_style: ListLevelStyle) -> Document {
    flow_document(
        vec![Block::List(List {
            kind: level_style.kind,
            items: vec![ListItem {
                content: vec![paragraph(vec![run(LATIN, Some("Arial"), None)])],
                level: 0,
                start_at: None,
            }],
            level_styles: BTreeMap::from([(0, level_style)]),
        })],
        None,
    )
}

fn bullets(text: &str, family: &str) -> Document {
    list(ListLevelStyle {
        kind: ListKind::Unordered,
        numbering_pattern: None,
        full_numbering: false,
        marker_text: Some(text.to_string()),
        marker_style: Some(style(Some(family), None)),
    })
}

fn numbers(pattern: &str, family: &str) -> Document {
    list(ListLevelStyle {
        kind: ListKind::Ordered,
        numbering_pattern: Some(NumberingPattern::parse(pattern)),
        full_numbering: false,
        marker_text: None,
        marker_style: Some(style(Some(family), None)),
    })
}

fn page_number_in_header(family: &str) -> Document {
    flow_document(
        Vec::new(),
        Some(HeaderFooter {
            paragraphs: vec![HeaderFooterParagraph {
                style: ParagraphStyle::default(),
                elements: vec![HFInline::PageNumber(style(Some(family), None))],
                border: None,
                border_space: None,
                frame: None,
                sheet_section_is_rich: false,
            }],
            ..HeaderFooter::default()
        }),
    )
}

fn floating_header_table(run: Run) -> Document {
    flow_document(
        Vec::new(),
        Some(HeaderFooter {
            shapes: vec![HeaderFooterShape {
                content: HeaderFooterShapeContent::Table(table(vec![run])),
                frame: HeaderFooterFrame {
                    x: Some(0.0),
                    y: Some(0.0),
                    width: None,
                    height: None,
                    horizontal_anchor: FrameAnchor::Page,
                    vertical_anchor: FrameAnchor::Page,
                    horizontal_align: None,
                    vertical_align: None,
                    inset_left: 0.0,
                    inset_right: 0.0,
                    inset_top: 0.0,
                    bottom_offset: None,
                    wraps_text: true,
                    anchor_paragraph_index: None,
                },
                width: 100.0,
                height: 20.0,
                behind_text: false,
                story_position: None,
            }],
            ..HeaderFooter::default()
        }),
    )
}

fn smart_art(text: &str) -> Document {
    document(vec![Page::Fixed(FixedPage {
        size: PageSize::default(),
        elements: vec![FixedElement {
            x: 0.0,
            y: 0.0,
            width: 100.0,
            height: 100.0,
            kind: FixedElementKind::SmartArt(SmartArt {
                items: vec![SmartArtNode {
                    text: text.to_string(),
                    depth: 0,
                }],
            }),
        }],
        background_color: None,
        background_gradient: None,
        links: Vec::new(),
    })])
}

#[test]
fn text_that_only_the_font_search_can_serve_requests_it() {
    for (name, document) in [
        ("Hangul in Arial", body(run(HANGUL, Some("Arial"), None))),
        (
            "Hangul with an East Asian family",
            body(run(HANGUL, Some("Arial"), Some("Batang"))),
        ),
        ("Hangul without a family", body(run(HANGUL, None, None))),
        ("a note", note(run(LATIN, Some("Calibri"), None))),
        ("Hangul in a note", note(run(HANGUL, Some("Arial"), None))),
        ("a bullet", bullets("Step", "Calibri")),
        ("a list number", numbers("1.", "Calibri")),
        ("Hangul around a list number", numbers("제1장", "Arial")),
        ("a page number", page_number_in_header("Calibri")),
        (
            "a table that floats in the header",
            floating_header_table(run(LATIN, Some("Calibri"), None)),
        ),
        ("Hangul in SmartArt", smart_art(HANGUL)),
    ] {
        assert!(document_requests_font_families(&document), "{name}");
    }
}

#[test]
fn latin_text_in_a_family_with_static_substitutes_requests_no_search() {
    for (name, document) in [
        (
            "an East Asian family without East Asian text",
            body(run(LATIN, Some("Arial"), Some("Batang"))),
        ),
        ("a note", note(run(LATIN, Some("Times New Roman"), None))),
        ("a bullet", bullets("Step", "Arial")),
        ("a bullet of a symbol font", bullets("\u{f0b7}", "Symbol")),
        (
            "a private bullet of a symbol font",
            bullets("\u{f06c}", "Wingdings"),
        ),
        ("a list number", numbers("1.", "Arial")),
        ("a page number", page_number_in_header("Arial")),
        (
            "a table that floats in the header",
            floating_header_table(run(LATIN, Some("Arial"), None)),
        ),
        ("SmartArt", smart_art(LATIN)),
    ] {
        assert!(!document_requests_font_families(&document), "{name}");
    }
}

#[test]
fn a_run_requests_each_family_for_the_text_that_it_draws() {
    let requests = |document: &Document| {
        collect_document_font_requests(document)
            .into_iter()
            .collect::<Vec<FontRequest>>()
    };
    let request = |family: &str, script: TextScript| (family.to_string(), script);
    assert_eq!(
        requests(&body(run(HANGUL, Some("Arial"), Some("Batang")))),
        [
            request("Arial", TextScript::Latin),
            request("Batang", TextScript::Korean)
        ]
    );
    assert_eq!(
        requests(&body(run(LATIN, Some("Arial"), Some("Batang")))),
        [request("Arial", TextScript::Latin)]
    );
    assert_eq!(
        requests(&body(run(HANGUL, Some("Arial"), None))),
        [request("Arial", TextScript::Korean)]
    );
}
