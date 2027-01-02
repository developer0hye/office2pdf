//! Which texts of a document need the font search (issue #2938).

use std::collections::BTreeMap;

use super::*;
use crate::ir::{
    FixedElement, FixedPage, FloatingImage, FloatingImageVerticalAnchor, FlowPage, Footnote,
    FrameAnchor, HeaderFooterFrame, HeaderFooterParagraph, HeaderFooterPicture, HeaderFooterShape,
    HeaderFooterTextBox, Insets, List, ListItem, ListKind, ListLevelStyle, Margins, Metadata,
    NumberingPattern, PageSize, ParagraphStyle, SheetImage, SheetPage, SmartArt, SmartArtNode,
    TableCell, TableRow, TextBoxVerticalAlign, WrapMode,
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
        line_grid_snaps_cell_lines: false,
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
        footnote: Some(Box::new(Footnote {
            content: vec![note],
            ..Footnote::default()
        })),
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
    header(HFInline::PageNumber(style(Some(family), None)))
}

fn header(inline: HFInline) -> Document {
    flow_document(
        Vec::new(),
        Some(HeaderFooter {
            paragraphs: vec![HeaderFooterParagraph {
                style: ParagraphStyle::default(),
                elements: vec![inline],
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
    floating_in_header(HeaderFooterShapeContent::Table(table(vec![run])))
}

fn header_text_box(run: Run) -> Document {
    floating_in_header(HeaderFooterShapeContent::TextBox(HeaderFooterTextBox {
        content: vec![Block::Table(table(vec![run]))],
        padding: Insets::default(),
        vertical_align: TextBoxVerticalAlign::Top,
    }))
}

fn floating_in_header(content: HeaderFooterShapeContent) -> Document {
    flow_document(
        Vec::new(),
        Some(HeaderFooter {
            shapes: vec![HeaderFooterShape {
                content,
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
                    text_clip_height: None,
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
    slide(FixedElementKind::SmartArt(SmartArt {
        items: vec![SmartArtNode {
            text: text.to_string(),
            depth: 0,
        }],
        description: Default::default(),
    }))
}

fn slide(kind: FixedElementKind) -> Document {
    document(vec![Page::Fixed(FixedPage {
        size: PageSize::default(),
        elements: vec![FixedElement {
            x: 0.0,
            y: 0.0,
            width: 100.0,
            height: 100.0,
            kind,
        }],
        background_color: None,
        background_gradient: None,
        links: Vec::new(),
    })])
}

/// A picture as the metafile converters write it.
fn picture(families: &str, text: &str) -> ImageData {
    ImageData {
        data: format!(
            "<svg><path d=\"M0 0\"/><text y=\"9\" font-family=\"{families}\" x=\"0\">\
             <tspan x=\"0\">{text}</tspan></text></svg>"
        )
        .into_bytes(),
        rotation_deg: None,
        flip_h: false,
        flip_v: false,
        format: ImageFormat::Svg,
        width: Some(10.0),
        height: Some(10.0),
        crop: None,
        stroke: None,
        stroke_outline: None,
        alignment: None,
        clip_shape: None,
        fill_rect: None,
        shadow: None,
        paragraph_spacing: None,
        paragraph_indent: None,
        description: Default::default(),
    }
}

/// A document of nothing but `image`, for each place that a picture can have.
fn picture_documents(image: &ImageData) -> Vec<(&'static str, Document)> {
    let image = || image.clone();
    let flow = |block: Block| flow_document(vec![block], None);
    let sheet = SheetPage {
        name: String::new(),
        size: PageSize::default(),
        margins: Margins::default(),
        table: Table::default(),
        header: None,
        footer: None,
        charts: Vec::new(),
        images: vec![SheetImage {
            anchor_row: 1,
            x_offset_pt: 0.0,
            y_offset_pt: 0.0,
            image: image(),
            clip_width_pt: None,
        }],
        text_boxes: Vec::new(),
        shapes: Vec::new(),
        paper_map: None,
    };
    vec![
        ("a block", flow(Block::Image(image()))),
        ("a line", flow(Block::InlineImages(vec![image()]))),
        (
            "a floating picture",
            flow(Block::FloatingImage(FloatingImage {
                image: image(),
                wrap_mode: WrapMode::Square,
                horizontal_anchor: FrameAnchor::Text,
                horizontal_align: None,
                vertical_anchor: FloatingImageVerticalAnchor::Margin,
                vertical_position_align: None,
                offset_x: 0.0,
                offset_y: 0.0,
            })),
        ),
        ("a header", header(HFInline::Image(image()))),
        (
            "a floating picture of a header",
            floating_in_header(HeaderFooterShapeContent::Picture(HeaderFooterPicture {
                image: image(),
                wrap_mode: WrapMode::Square,
                wrap_distance: Insets::default(),
            })),
        ),
        ("a slide", slide(FixedElementKind::Image(image()))),
        ("a sheet", document(vec![Page::Sheet(sheet)])),
    ]
}

/// The converters choose the characters of a symbol font by the installed one, so
/// a document of pictures alone needs the search as well (issue #2981).
#[test]
fn text_of_a_picture_requests_its_fonts() {
    for (name, document) in picture_documents(&picture("'Symbol', 'Arial'", "\u{F0B4}")) {
        assert!(document_requests_font_families(&document), "{name}");
        assert_eq!(
            collect_document_font_requests(&document),
            BTreeSet::from([("Symbol".to_string(), TextScript::Latin)]),
            "{name}"
        );
    }
    for (name, document) in picture_documents(&picture("'Arial', 'Helvetica'", LATIN)) {
        assert!(!document_requests_font_families(&document), "{name}");
    }
    for (name, document) in picture_documents(&picture("'Arial', 'Helvetica'", HANGUL)) {
        assert!(document_requests_font_families(&document), "{name}");
    }
    for (name, document) in picture_documents(&ImageData {
        format: ImageFormat::Png,
        ..picture("'Symbol'", LATIN)
    }) {
        assert!(!document_requests_font_families(&document), "{name}");
    }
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
        (
            "a table in a text box of the header",
            header_text_box(run(LATIN, Some("Calibri"), None)),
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

#[test]
fn a_document_belongs_to_the_application_of_its_pages() {
    let picture = picture("Arial", LATIN);
    let (_, sheet) = picture_documents(&picture)
        .into_iter()
        .find(|(_, document)| matches!(document.pages[..], [Page::Sheet(_)]))
        .expect("one of the places is a sheet");
    let slide = slide(FixedElementKind::Image(picture));
    let without_settings = body(run(LATIN, None, None));
    let mut word = body(run(LATIN, None, None));
    word.styles.word_compatibility_mode = Some(crate::ir::WordCompatibilityMode::Legacy);
    for (document, application) in [
        (sheet, Application::Excel),
        (slide, Application::PowerPoint),
        (word, Application::Word),
        (without_settings, Application::Unknown),
        (document(Vec::new()), Application::Unknown),
    ] {
        assert_eq!(Application::of(&document), application);
    }
}
