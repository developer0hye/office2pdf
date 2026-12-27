//! A header or footer text box that holds a table is drawn with everything in
//! it (issue #2932).

use super::horizontal_rule_tests::build_docx_with_header_and_footer;
use super::*;
use crate::ir::{HeaderFooterShape, HeaderFooterShapeContent, HeaderFooterTextBox};

pub(super) const EMU_PER_PT: i64 = 12_700;
pub(super) const DRAWING_NAMESPACES: &str = r#"xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture""#;
const FONTS: &str =
    r#"<w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="22"/></w:rPr>"#;
/// The place and the size of the boxes, in points from the corner of the page.
const BOX: (i64, i64, i64, i64) = (300, 150, 200, 120);

pub(super) fn run(text: &str) -> String {
    format!("<w:r>{FONTS}<w:t>{text}</w:t></w:r>")
}

/// A single-spaced paragraph.
pub(super) fn line(content: &str) -> String {
    format!(
        r#"<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/></w:pPr>{content}</w:p>"#
    )
}

/// A table of one column without borders, one row per cell content.
pub(super) fn table(cells: &[&str]) -> String {
    let rows: String = cells
        .iter()
        .map(|cell| {
            format!(
                r#"<w:tr><w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>{}</w:tc></w:tr>"#,
                line(cell)
            )
        })
        .collect();
    format!(
        r#"<w:tbl><w:tblPr><w:tblW w:w="3000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid>{rows}</w:tbl>"#
    )
}

/// A run with a text box at [`BOX`], outlined, without insets, whose text is
/// `content` and stands at the `anchor` of its height.
pub(super) fn text_box(content: &str, anchor: &str) -> String {
    let (x, y, width, height) = BOX;
    let [x, y, width, height] = [x, y, width, height].map(|points| points * EMU_PER_PT);
    format!(
        r#"<w:r><w:drawing {DRAWING_NAMESPACES}><wp:anchor behindDoc="0"><wp:positionH relativeFrom="page"><wp:posOffset>{x}</wp:posOffset></wp:positionH><wp:positionV relativeFrom="page"><wp:posOffset>{y}</wp:posOffset></wp:positionV><wp:extent cx="{width}" cy="{height}"/><wp:wrapNone/><wp:docPr id="8" name="Box"/><a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp><wps:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:ln w="12700"><a:solidFill><a:srgbClr val="1F4E79"/></a:solidFill></a:ln></wps:spPr><wps:txbx><w:txbxContent>{content}</w:txbxContent></wps:txbx><wps:bodyPr lIns="0" tIns="0" rIns="0" bIns="0" anchor="{anchor}"/></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>"#
    )
}

pub(super) fn parse(header: &str, footer: &str) -> Document {
    let data: Vec<u8> = build_docx_with_header_and_footer(header, footer);
    let (document, _) = DocxParser.parse(&data, &ConvertOptions::default()).unwrap();
    document
}

pub(super) fn header(document: &Document) -> &HeaderFooter {
    let Page::Flow(page) = &document.pages[0] else {
        panic!("a DOCX page flows");
    };
    page.header.as_ref().expect("a header")
}

fn boxes(story: &HeaderFooter) -> Vec<(&HeaderFooterShape, &HeaderFooterTextBox)> {
    story
        .shapes
        .iter()
        .filter_map(|shape| match &shape.content {
            HeaderFooterShapeContent::TextBox(text_box) => Some((shape, text_box)),
            _ => None,
        })
        .collect()
}

/// Where each of `texts` starts on the first page, from its left and top edge.
#[cfg(not(target_arch = "wasm32"))]
pub(super) fn positions(document: &Document, texts: &[&str]) -> Vec<(f64, f64)> {
    let source: String = crate::render::typst_gen::generate_typst(document)
        .unwrap()
        .source;
    let runs = crate::render::pdf::compiled_text_runs(&source, 0).unwrap();
    texts
        .iter()
        .map(|text| {
            let run = runs
                .iter()
                .find(|run| run.text.contains(text))
                .unwrap_or_else(|| panic!("no {text} in {source}"));
            (run.left_pt, run.baseline_pt)
        })
        .collect()
}

#[test]
fn a_box_with_a_table_keeps_its_blocks_in_order() {
    let content: String = line(&run("above")) + &table(&[&run("cell")]) + &line(&run("below"));
    let document = parse(&line(&(run("letter head") + &text_box(&content, "t"))), "");
    let story = header(&document);
    let boxes = boxes(story);
    let [(shape, text_box)] = boxes.as_slice() else {
        panic!("one box, not {boxes:?}");
    };
    assert!(
        matches!(
            text_box.content.as_slice(),
            [Block::Paragraph(_), Block::Table(_), Block::Paragraph(_)]
        ),
        "{:?}",
        text_box.content
    );
    assert_eq!((shape.width, shape.height), (200.0, 120.0));
    assert_eq!((shape.frame.x, shape.frame.y), (Some(300.0), Some(150.0)));
    assert!(
        story
            .paragraphs
            .iter()
            .all(|paragraph| paragraph.frame.is_none()),
        "no line of the box is left among the story's: {:?}",
        story.paragraphs
    );
}

/// The lines follow one another from the edge of the box that `bodyPr` names.
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn a_box_with_a_table_stands_at_its_anchor() {
    let content: String = line(&run("above")) + &table(&[&run("cell")]) + &line(&run("below"));
    let texts = ["above", "cell", "below"];
    let [top, center, bottom] = ["t", "ctr", "b"].map(|anchor| {
        let document = parse(
            &line(&(run("letter head") + &text_box(&content, anchor))),
            "",
        );
        positions(&document, &texts)
    });
    let pitch: f64 = top[1].1 - top[0].1;
    assert!((12.0..14.0).contains(&pitch), "one line of 11pt: {pitch}");
    for lines in [&top, &center, &bottom] {
        assert!((lines[0].0 - 300.0).abs() < 0.5, "{lines:?}");
        for pair in lines.windows(2) {
            assert!((pair[1].1 - pair[0].1 - pitch).abs() < 0.6, "{lines:?}");
        }
    }
    let slack: f64 = 120.0 - 3.0 * pitch;
    assert!((150.0..150.0 + pitch).contains(&top[0].1), "{top:?}");
    assert!(
        (center[1].1 - top[1].1 - slack / 2.0).abs() < 1.0,
        "{top:?} {center:?}"
    );
    assert!(
        (bottom[1].1 - top[1].1 - slack).abs() < 1.0,
        "{top:?} {bottom:?}"
    );
}

/// A footer's box shows the number of the page, not the saved result.
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn a_page_field_in_a_box_shows_the_page() {
    let field: String = format!(
        r#"{}<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> PAGE </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>{}<w:r><w:fldChar w:fldCharType="end"/></w:r>"#,
        run("Page"),
        run("777")
    );
    let footer: String = line(&text_box(&(table(&[&field]) + &line("")), "t"));
    let document = parse("", &footer);
    let source: String = crate::render::typst_gen::generate_typst(&document)
        .unwrap()
        .source;
    let runs = crate::render::pdf::compiled_text_runs(&source, 0).unwrap();
    let text: String = runs.iter().map(|run| run.text.as_str()).collect();
    assert!(text.contains("Page1"), "{text}");
    assert!(!text.contains("777"), "{text}");
}

/// The extent and the outline of a drawing inside the box are not the box's.
#[test]
fn a_picture_in_a_box_leaves_the_box_its_size() {
    let picture = format!(
        r#"<w:r><w:drawing {DRAWING_NAMESPACES}><wp:inline><wp:extent cx="254000" cy="127000"/><wp:docPr id="9" name="Logo" hidden="1"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:spPr><a:prstGeom prst="ellipse"><a:avLst/></a:prstGeom><a:ln><a:noFill/></a:ln></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>"#
    );
    let content: String = table(&[&(run("cell") + &picture)]) + &line("");
    let document = parse(&line(&text_box(&content, "t")), "");
    let story = header(&document);
    let sizes: Vec<(f64, f64)> = story
        .shapes
        .iter()
        .map(|shape| (shape.width, shape.height))
        .collect();
    assert_eq!(
        sizes,
        [(200.0, 120.0); 2],
        "the outline and the text: {:?}",
        story.shapes
    );
}

/// The properties that docx-rs drops are read for the paragraphs of the box, not for the
/// ones around it.
#[test]
fn the_paragraphs_of_a_box_have_their_own_properties() {
    let shaded = |text: &str, fill: &str| -> String {
        format!(
            r#"<w:p><w:pPr><w:shd w:val="clear" w:color="auto" w:fill="{fill}"/></w:pPr>{}</w:p>"#,
            run(text)
        )
    };
    let hidden_picture = format!(
        r#"<w:r><w:drawing {DRAWING_NAMESPACES}><wp:anchor behindDoc="0"><wp:positionH relativeFrom="column"><wp:posOffset>0</wp:posOffset></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV><wp:extent cx="254000" cy="127000"/><wp:wrapNone/><wp:docPr id="9" name="Hidden" hidden="1"/><a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp><wps:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></wps:spPr><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>"#
    );
    let content: String = shaded("above", "00FF00")
        + &table(&[&(run("cell") + &hidden_picture)])
        + &shaded("below", "0000FF");
    let story: String = line(&(run("letter head") + &text_box(&content, "t")));
    let document = parse(&(shaded("first", "FF0000") + &story), "");
    let boxes = boxes(header(&document));
    let [
        Block::Paragraph(above),
        Block::Table(table),
        Block::Paragraph(below),
    ] = boxes[0].1.content.as_slice()
    else {
        panic!("{boxes:?}");
    };
    assert_eq!(above.style.background, Some(Color::new(0, 255, 0)));
    assert_eq!(below.style.background, Some(Color::new(0, 0, 255)));
    let cell: &[Block] = &table.rows[0].cells[0].content;
    assert!(
        matches!(cell, [Block::Paragraph(_)]),
        "the hidden shape is not there: {cell:?}"
    );
}

/// Word writes a text box twice, the second time as VML for older versions.
/// The paragraphs of that copy are no paragraphs of the story, so the box of a
/// later paragraph keeps its anchor.
#[test]
fn the_older_copy_of_a_box_does_not_shift_the_anchors_after_it() {
    let two_lines: String = line(&run("first")) + &line(&run("second"));
    let written_twice = format!(
        r#"<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice Requires="wps">{drawing}</mc:Choice><mc:Fallback><w:pict><v:shape style="width:200pt;height:120pt"><v:textbox><w:txbxContent>{two_lines}</w:txbxContent></v:textbox></v:shape></w:pict></mc:Fallback></mc:AlternateContent>"#,
        drawing = text_box(&two_lines, "t")
            .trim_start_matches("<w:r>")
            .trim_end_matches("</w:r>"),
    );
    let story: String = line(&format!("<w:r>{written_twice}</w:r>"))
        + &line(&text_box(&line(&run("later box")), "t"))
        + &line(&text_box(&table(&[&run("cell")]), "t"));
    let document = parse(&story, "");
    let story = header(&document);
    let framed: Vec<String> = story
        .paragraphs
        .iter()
        .filter(|paragraph| paragraph.frame.is_some())
        .map(|paragraph| {
            paragraph
                .elements
                .iter()
                .filter_map(|element| match element {
                    crate::ir::HFInline::Run(run) => Some(run.text.as_str()),
                    _ => None,
                })
                .collect()
        })
        .collect();
    assert_eq!(framed, ["first", "second", "later box"]);
    assert_eq!(boxes(story).len(), 1);
}
