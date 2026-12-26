//! A picture keeps the size of its `a:xfrm` when an `a:extLst` follows it, whose
//! entries are named `a:ext` as well (issue #2435).
use super::*;

/// The size of every picture here, 100 by 50pt.
const SIZE: &str = r#"cx="1270000" cy="635000""#;

const PICTURE: &str = "http://schemas.openxmlformats.org/drawingml/2006/picture";
const WORD_2010: &str = "http://schemas.microsoft.com/office/word/2010";

/// A picture turned by 30 degrees without its left quarter. `in_shape` ends its
/// `pic:spPr` and `after_shape` its `pic:pic`.
fn picture(in_shape: &str, after_shape: &str) -> String {
    format!(
        r#"<pic:pic><pic:nvPicPr><pic:cNvPr id="1" name="Picture 1"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rIdImage1"/><a:srcRect l="25000"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm rot="1800000"><a:off x="0" y="0"/><a:ext {SIZE}/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>{in_shape}</pic:spPr>{after_shape}</pic:pic>"#
    )
}

fn inline(uri: &str, graphic: &str) -> String {
    format!(
        r#"<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent {SIZE}/><wp:docPr id="2" name="Drawing 2"/><a:graphic><a:graphicData uri="{uri}">{graphic}</a:graphicData></a:graphic></wp:inline></w:drawing></w:r>"#
    )
}

fn anchored(uri: &str, graphic: &str) -> String {
    format!(
        r#"<w:r><w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="2" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="page"><wp:posOffset>914400</wp:posOffset></wp:positionH><wp:positionV relativeFrom="page"><wp:posOffset>914400</wp:posOffset></wp:positionV><wp:extent {SIZE}/><wp:wrapNone/><wp:docPr id="2" name="Drawing 2"/><a:graphic><a:graphicData uri="{uri}">{graphic}</a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>"#
    )
}

/// The pictures in `blocks`, also those in a line, a cell or a text box.
fn pictures(blocks: &[Block]) -> Vec<&ImageData> {
    blocks
        .iter()
        .flat_map(|block| match block {
            Block::Image(image) => vec![image],
            Block::InlineImages(images) => images.iter().collect(),
            Block::FloatingImage(floating) => vec![&floating.image],
            Block::FloatingTextBox(text_box) => pictures(&text_box.content),
            Block::Table(table) => table
                .rows
                .iter()
                .flat_map(|row| &row.cells)
                .flat_map(|cell| pictures(&cell.content))
                .collect(),
            Block::Paragraph(paragraph) => paragraph
                .runs
                .iter()
                .filter_map(|run| run.inline_box.as_deref())
                .flat_map(|inline_box| pictures(&inline_box.content))
                .collect(),
            _ => Vec::new(),
        })
        .collect()
}

fn header_pictures(header: &HeaderFooter) -> Vec<&ImageData> {
    let overlays = header
        .shapes
        .iter()
        .filter_map(|shape| match &shape.content {
            HeaderFooterShapeContent::Picture(picture) => Some(&picture.image),
            _ => None,
        });
    let in_lines = header
        .paragraphs
        .iter()
        .flat_map(|paragraph| &paragraph.elements)
        .filter_map(|element| match element {
            HFInline::Run(run) => run.inline_box.as_deref(),
            _ => None,
        })
        .flat_map(|inline_box| pictures(&inline_box.content));
    overlays.chain(in_lines).collect()
}

/// Each place that a picture can have, as the body and the header of a document.
fn places(picture: &str) -> Vec<(&'static str, String, Option<String>)> {
    const TEXT: &str = "<w:r><w:t>Text</w:t></w:r>";
    let paragraph = |runs: &str| format!("<w:p>{runs}</w:p>");
    let text: String = paragraph(TEXT);
    let line: String = paragraph(&inline(PICTURE, picture));
    let box_with_line: String = format!(
        r#"<wps:wsp><wps:cNvSpPr txBox="1"/><wps:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></wps:spPr><wps:txbx><w:txbxContent>{line}</w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp>"#
    );
    let shape: String = format!("{WORD_2010}/wordprocessingShape");
    let canvas: String = format!("{WORD_2010}/wordprocessingCanvas");
    vec![
        ("a paragraph of its own", line.clone(), None),
        (
            "a line of text",
            paragraph(&format!("{TEXT}{}", inline(PICTURE, picture))),
            None,
        ),
        ("an anchor", paragraph(&anchored(PICTURE, picture)), None),
        (
            "a table cell",
            format!(
                r#"<w:tbl><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc>{line}</w:tc></w:tr></w:tbl>{text}"#
            ),
            None,
        ),
        (
            "a text box",
            paragraph(&anchored(&shape, &box_with_line)),
            None,
        ),
        (
            "a canvas",
            paragraph(&inline(
                &canvas,
                &format!(
                    r#"<wpc:wpc xmlns:wpc="{canvas}"><wpc:bg/><wpc:whole/>{picture}</wpc:wpc>"#
                ),
            )),
            None,
        ),
        ("a line of the header", text.clone(), Some(line)),
        (
            "an anchor in the header",
            text,
            Some(paragraph(&anchored(PICTURE, picture))),
        ),
    ]
}

#[test]
fn an_extension_of_a_picture_is_not_its_size() {
    const OBSCURED: &str = r#"<a:extLst><a:ext uri="{53640926-AAD7-44D8-BBD7-CCE9431645EC}"><a14:shadowObscured xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main"/></a:ext></a:extLst>"#;
    const EMPTY: &str =
        r#"<a:extLst><a:ext uri="{53640926-AAD7-44D8-BBD7-CCE9431645EC}"/></a:extLst>"#;
    const OF_PICTURE: &str = r#"<pic14:extLst xmlns:pic14="http://schemas.microsoft.com/office/drawing/2010/picture"><a:ext uri="urn:other"/></pic14:extLst>"#;
    let in_outline: String = format!("<a:ln><a:noFill/>{EMPTY}</a:ln>");
    for (in_shape, after_shape) in [
        ("", ""),
        (OBSCURED, ""),
        (EMPTY, ""),
        (&in_outline, ""),
        ("", OF_PICTURE),
    ] {
        for (place, body, header) in places(&picture(in_shape, after_shape)) {
            let package: Vec<u8> =
                super::hidden_drawing_tests::build_package(&body, header.as_deref());
            let (document, _warnings) = DocxParser
                .parse(&package, &ConvertOptions::default())
                .unwrap();
            let Page::Flow(page) = &document.pages[0] else {
                panic!("a DOCX section is a flow page");
            };
            let mut found: Vec<&ImageData> = pictures(&page.content);
            found.extend(page.header.iter().flat_map(header_pictures));

            let case: String = format!("{place} with {in_shape}{after_shape}");
            let [found] = found.as_slice() else {
                panic!("{} pictures in {case}", found.len());
            };
            assert_eq!(
                (found.width, found.height),
                (Some(100.0), Some(50.0)),
                "{case}"
            );
            assert_eq!(found.rotation_deg, Some(30.0), "{case}");
            assert_eq!(found.crop.map(|crop| crop.left), Some(0.25), "{case}");
        }
    }
}

/// A row is as tall as a picture anchored in one of its cells, which docx-rs tells
/// without going through the picture that is drawn.
#[test]
fn an_extension_does_not_take_the_height_of_a_row() {
    let row_height = |in_shape: &str| -> Option<f64> {
        let body: String = format!(
            r#"<w:tbl><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:p>{}</w:p></w:tc></w:tr></w:tbl><w:p/>"#,
            anchored(PICTURE, &picture(in_shape, ""))
        );
        let package: Vec<u8> = super::hidden_drawing_tests::build_package(&body, None);
        let (document, _warnings) = DocxParser
            .parse(&package, &ConvertOptions::default())
            .unwrap();
        let Page::Flow(page) = &document.pages[0] else {
            panic!("a DOCX section is a flow page");
        };
        page.content.iter().find_map(|block| match block {
            Block::Table(table) => table.rows[0].minimum_height.or(table.rows[0].height),
            _ => None,
        })
    };
    let stated: Option<f64> = row_height("");
    assert!(stated.is_some_and(|height| height >= 50.0), "{stated:?}");
    assert_eq!(
        row_height(r#"<a:extLst><a:ext uri="urn:other"/></a:extLst>"#),
        stated
    );
}
