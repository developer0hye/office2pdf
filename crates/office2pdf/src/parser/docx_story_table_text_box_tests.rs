//! A floating text box in a cell of a header or footer table is the box that the document
//! states, as in a cell of the body (issue #3046). The distances are Word's for Mac 16.118.

#[cfg(not(target_arch = "wasm32"))]
use super::story_text_box_table_tests::positions;
use super::story_text_box_table_tests::{
    DRAWING_NAMESPACES, EMU_PER_PT, header, line, parse, run, table,
};
use super::*;
use crate::ir::{FloatingTextBox, HeaderFooter, HeaderFooterShapeContent, Insets, WrapMode};

const TEXT: &str = "Student: write your name here, and the date of the lesson";
const NO_WRAP: &str = "<wp:wrapNone/>";
const ABOVE_AND_BELOW: &str = "<wp:wrapTopAndBottom/>";
const SQUARE: &str = r#"<wp:wrapSquare wrapText="bothSides"/>"#;

/// A run with a filled and outlined box of `width` by `height` points at its paragraph.
/// Its text is as far from the left edge as `inset`.
fn cell_box((width, height): (i64, i64), inset: i64, wrap: &str, text: &str) -> String {
    placed_box(("column", "paragraph"), (width, height), inset, wrap, text)
}

fn placed_box(
    (from_h, from_v): (&str, &str),
    (width, height): (i64, i64),
    inset: i64,
    wrap: &str,
    text: &str,
) -> String {
    let [width, height, inset] = [width, height, inset].map(|points| points * EMU_PER_PT);
    let content: String = line(&run(text));
    format!(
        r#"<w:r><w:drawing {DRAWING_NAMESPACES}><wp:anchor behindDoc="0"><wp:positionH relativeFrom="{from_h}"><wp:posOffset>0</wp:posOffset></wp:positionH><wp:positionV relativeFrom="{from_v}"><wp:posOffset>0</wp:posOffset></wp:positionV><wp:extent cx="{width}" cy="{height}"/>{wrap}<wp:docPr id="8" name="Box"/><a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp><wps:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="FFF2CC"/></a:solidFill><a:ln w="12700"><a:solidFill><a:srgbClr val="C55A11"/></a:solidFill></a:ln></wps:spPr><wps:txbx><w:txbxContent>{content}</w:txbxContent></wps:txbx><wps:bodyPr lIns="{inset}" tIns="0" rIns="0" bIns="0"/></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>"#
    )
}

/// The text boxes in the cells of the tables of a story, in their order.
fn boxes(story: &HeaderFooter) -> Vec<&FloatingTextBox> {
    story
        .shapes
        .iter()
        .filter_map(|shape| match &shape.content {
            HeaderFooterShapeContent::Table(table) => Some(table),
            _ => None,
        })
        .flat_map(|table| &table.rows)
        .flat_map(|row| &row.cells)
        .flat_map(|cell| &cell.content)
        .filter_map(|block| match block {
            Block::FloatingTextBox(text_box) => Some(text_box),
            _ => None,
        })
        .collect()
}

#[track_caller]
fn assert_states(text_box: &FloatingTextBox, size: (f64, f64), left_pt: f64, wrap: WrapMode) {
    assert_eq!((text_box.width, text_box.height), size);
    assert_eq!(text_box.fill, Some(Color::new(0xFF, 0xF2, 0xCC)));
    let stroke = text_box.stroke.as_ref().expect("an outline");
    assert_eq!(
        (stroke.width, stroke.color),
        (1.0, Color::new(0xC5, 0x5A, 0x11))
    );
    // Word sets the text half an outline further in.
    let left_pt: f64 = left_pt + 0.5;
    assert!(
        matches!(text_box.padding, Insets { left, .. } if (left - left_pt).abs() < 0.01),
        "{:?}",
        text_box.padding
    );
    assert_eq!(text_box.wrap_mode, wrap);
}

#[test]
fn a_box_in_a_header_or_footer_table_has_what_it_states() {
    let story: String = table(&[&cell_box((320, 24), 7, NO_WRAP, TEXT)]) + &line("");
    for (part, document) in [("header", parse(&story, "")), ("footer", parse("", &story))] {
        let Page::Flow(page) = &document.pages[0] else {
            panic!("a DOCX page flows");
        };
        let story = if part == "header" {
            &page.header
        } else {
            &page.footer
        };
        let boxes = boxes(story.as_ref().expect(part));
        assert_eq!(boxes.len(), 1, "{part}");
        assert_states(boxes[0], (320.0, 24.0), 7.0, WrapMode::None);
    }
}

#[cfg(not(target_arch = "wasm32"))]
#[test]
fn the_text_of_a_box_in_a_header_table_is_as_wide_as_the_box() {
    let story: String = table(&[&cell_box((320, 24), 7, NO_WRAP, TEXT)]) + &line("");
    let source: String = crate::render::typst_gen::generate_typst(&parse(&story, ""))
        .unwrap()
        .source;
    let runs = crate::render::pdf::compiled_text_runs(&source, 0).unwrap();
    let lines: Vec<f64> = runs
        .iter()
        .filter(|run| !run.text.trim().is_empty() && TEXT.contains(run.text.trim()))
        .map(|run| run.baseline_pt)
        .collect();
    assert!(!lines.is_empty());
    assert!(
        lines
            .iter()
            .all(|baseline| (baseline - lines[0]).abs() < 0.1),
        "one line, not {lines:?}"
    );
}

/// The boxes of the story's own paragraphs are drawn without the scans that the ones in
/// the tables are converted with.
#[test]
fn a_box_above_the_tables_does_not_give_them_its_size() {
    let story: String = line(&(run("own") + &cell_box((60, 20), 1, ABOVE_AND_BELOW, "own box")))
        + &table(&[&cell_box((100, 30), 7, NO_WRAP, "first")])
        + &line(&cell_box((70, 10), 2, SQUARE, "between"))
        + &table(&[
            &cell_box((150, 40), 20, ABOVE_AND_BELOW, "second"),
            &cell_box((160, 50), 3, SQUARE, "third"),
        ])
        + &line("");
    let document = parse(&story, "");
    let boxes = boxes(header(&document));
    assert_eq!(boxes.len(), 3);
    assert_states(boxes[0], (100.0, 30.0), 7.0, WrapMode::None);
    assert_states(boxes[1], (150.0, 40.0), 20.0, WrapMode::TopAndBottom);
    assert_states(boxes[2], (160.0, 50.0), 3.0, WrapMode::Square);
}

/// Word measures even a box at the page from its cell, so nothing of it is drawn at the
/// page itself.
#[test]
fn a_box_in_a_cell_is_drawn_with_its_table_only() {
    let text_box: String = placed_box(("page", "page"), (100, 30), 7, NO_WRAP, "box");
    let document = parse(&(table(&[&text_box]) + &line("")), "");
    let story = header(&document);
    assert_eq!(boxes(story).len(), 1);
    assert!(
        matches!(
            story.shapes.as_slice(),
            [shape] if matches!(shape.content, HeaderFooterShapeContent::Table(_))
        ),
        "{:?}",
        story.shapes
    );
}

/// What docx-rs drops from the paragraphs and runs of a cell is read for them, whatever
/// stands above their table.
#[test]
fn the_paragraphs_of_a_header_table_have_their_own_properties() {
    let paragraph = |text: &str, fill: &str, caps: &str| -> String {
        format!(
            r#"<w:p><w:pPr><w:shd w:val="clear" w:color="auto" w:fill="{fill}"/></w:pPr><w:r><w:rPr>{caps}</w:rPr><w:t>{text}</w:t></w:r></w:p>"#
        )
    };
    let cell: String =
        paragraph("one", "00FF00", "<w:smallCaps/>") + &paragraph("two", "0000FF", "");
    let story: String = paragraph("own", "FF0000", "")
        + &format!(
            r#"<w:tbl><w:tblPr><w:tblW w:w="3000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid><w:tr><w:tc>{cell}</w:tc></w:tr></w:tbl>"#
        )
        + &line("");
    let document = parse(&story, "");
    let HeaderFooterShapeContent::Table(table) = &header(&document).shapes[0].content else {
        panic!("a table");
    };
    let [Block::Paragraph(one), Block::Paragraph(two)] = table.rows[0].cells[0].content.as_slice()
    else {
        panic!("two paragraphs");
    };
    assert_eq!(one.style.background, Some(Color::new(0, 255, 0)));
    assert_eq!(two.style.background, Some(Color::new(0, 0, 255)));
    assert_eq!(one.runs[0].style.small_caps, Some(true));
    assert_ne!(two.runs[0].style.small_caps, Some(true));
}

/// A box that text wraps around makes its row higher and moves the body. Any other box
/// hangs over the body, as Word prints both.
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn the_body_starts_below_the_boxes_that_take_room() {
    // Four lines fill the header's margin, so that the table lowers the body.
    let head: String = line(&run("head")).repeat(4);
    let baselines = |text_box: &str| -> [f64; 2] {
        let story: String = head.clone() + &table(&[&(run("cell") + text_box)]) + &line("");
        let positions = positions(&parse(&story, ""), &["cell", "Body"]);
        [positions[0].1, positions[1].1]
    };
    let [cell, body] = baselines("");
    for (wrap, room) in [(NO_WRAP, 0.0), (ABOVE_AND_BELOW, 60.0), (SQUARE, 60.0)] {
        let [cell_below, body_below] = baselines(&cell_box((100, 60), 7, wrap, "box"));
        assert!(
            (body_below - body - room).abs() < 0.1,
            "{wrap}: {body} -> {body_below}"
        );
        // The text of the cell follows the box at once.
        if wrap == SQUARE {
            assert!(
                (cell_below - cell - room).abs() < 0.1,
                "{cell} -> {cell_below}"
            );
        }
    }
}
