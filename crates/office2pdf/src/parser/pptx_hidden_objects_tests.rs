use super::{Layer, without_hidden_objects};
use crate::config::ConvertOptions;
use crate::ir::{Block, FixedElement, FixedElementKind, Page};
use crate::parser::Parser;
use crate::parser::pptx::PptxParser;

const FIXTURE: &[u8] =
    include_bytes!("../../../../tests/fixtures/pptx/issue-2979-hidden-objects.pptx");

fn text_of(blocks: &[Block]) -> String {
    blocks
        .iter()
        .map(|block| match block {
            Block::Paragraph(paragraph) => {
                paragraph.runs.iter().map(|run| run.text.as_str()).collect()
            }
            Block::List(list) => list
                .items
                .iter()
                .flat_map(|item| &item.content)
                .flat_map(|paragraph| &paragraph.runs)
                .map(|run| run.text.as_str())
                .collect(),
            _ => String::new(),
        })
        .collect()
}

/// What each element shows.
fn shown(elements: &[FixedElement]) -> Vec<String> {
    elements
        .iter()
        .flat_map(|element| match &element.kind {
            FixedElementKind::TextBox(text_box) => vec![text_of(&text_box.content)],
            FixedElementKind::Table(table) => vec![text_of(&table.rows[0].cells[0].content)],
            FixedElementKind::Image(_) => vec!["picture".to_string()],
            FixedElementKind::Shape(_) => vec!["line".to_string()],
            other => panic!("the fixture has no {other:?}"),
        })
        .collect()
}

/// The deck hides shapes, a picture, a connector, a group and a table on its slide, and
/// shapes on its layout and its master. These are the objects that PowerPoint 16.118 for
/// Mac prints.
#[test]
fn hidden_objects_stay_off_the_page() {
    let (document, _) = PptxParser
        .parse(FIXTURE, &ConvertOptions::default())
        .unwrap();
    let Page::Fixed(page) = &document.pages[0] else {
        panic!("a slide is a fixed page");
    };
    assert_eq!(
        shown(&page.elements),
        [
            "master shown",
            "layout shown",
            "shape shown",
            "shape zero",
            "picture",
            "line",
            "group a",
            "group b",
            "kid shown",
            "table shown",
            "slide body, its layout one is hidden",
        ]
    );
    let body: &FixedElement = page.elements.last().unwrap();
    assert!(
        (body.x - 300_000.0 / 12_700.0).abs() < 0.01
            && (body.y - 5_000_000.0 / 12_700.0).abs() < 0.01,
        "the hidden placeholder of the layout still gives its place: {body:?}"
    );
}

#[test]
fn only_the_hidden_object_is_cut_from_the_xml() {
    let object = |kind: &str, attributes: &str, inner: &str| {
        format!(
            r#"<p:{kind}><p:nvPr><p:cNvPr id="2" name="hidden"{attributes}/></p:nvPr>{inner}</p:{kind}>"#
        )
    };
    let hidden = r#" hidden="1""#;
    let shown = object("sp", "", "");
    let placeholder = object("sp", hidden, r#"<p:ph type="body"/>"#);
    let preview = object("graphicFrame", "", &object("pic", hidden, ""));
    for (tree, layer, expected) in [
        (
            format!("{shown}{}{shown}", object("cxnSp", hidden, "")),
            Layer::Slide,
            format!("{shown}{shown}"),
        ),
        // A hidden group goes with its children, hidden or not.
        (
            object(
                "grpSp",
                hidden,
                &format!("{}{shown}", object("pic", hidden, "")),
            ),
            Layer::Slide,
            String::new(),
        ),
        (
            object(
                "grpSp",
                "",
                &format!("{}{shown}", object("pic", hidden, "")),
            ),
            Layer::Slide,
            object("grpSp", "", &shown),
        ),
        (placeholder.clone(), Layer::Slide, String::new()),
        (placeholder.clone(), Layer::Template, placeholder),
        // The preview of an embedded object follows its frame.
        (preview.clone(), Layer::Slide, preview),
        (
            object("sp", r#" hidden="false""#, ""),
            Layer::Slide,
            object("sp", r#" hidden="false""#, ""),
        ),
    ] {
        for start in ["", "\u{FEFF}", "\u{FEFF}<?xml version=\"1.0\"?>\r\n"] {
            let slide = |tree: &str| format!("{start}<p:sld><p:spTree>{tree}</p:spTree></p:sld>");
            assert_eq!(
                without_hidden_objects(&slide(&tree), layer),
                slide(&expected),
                "{start:?} {tree}"
            );
        }
    }
}

#[test]
fn xml_that_is_not_well_formed_is_left_for_the_slide_parser() {
    let broken = r#"<p:sld><p:sp><p:cNvPr hidden="1"/></p:pic></p:sld>"#;
    assert_eq!(without_hidden_objects(broken, Layer::Slide), broken);
}
