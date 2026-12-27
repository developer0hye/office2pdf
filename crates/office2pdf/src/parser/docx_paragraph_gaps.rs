//! The space between two paragraphs in documents with
//! `w:doNotUseHTMLParagraphAutoSpacing`.
//!
//! Word usually separates two paragraphs by the larger of the space below the one and the
//! space above the other, and so does the renderer. With this setting it leaves both
//! spaces, in every story, cell, text box and list (measured in Word for Mac 16.118).

use crate::ir::{
    Block, FixedElementKind, HeaderFooterShapeContent, Page, Paragraph, ParagraphStyle, Table,
};

/// Add the space below each paragraph to the space above the next one, so that the larger
/// of the two is their sum.
pub(super) fn add_up_paragraph_gaps(pages: &mut [Page]) {
    for page in pages {
        let (Page::Flow(flow) | Page::FlowContinuous(flow)) = page else {
            continue;
        };
        add_up_in_blocks(&mut flow.content);
        for story in flow.stories_mut() {
            // The paragraphs on either side of a table are no neighbours.
            let tables: Vec<usize> = story
                .shapes
                .iter()
                .filter_map(|shape| shape.story_position)
                .collect();
            let mut space_above: f64 = 0.0;
            for (index, paragraph) in story.paragraphs.iter_mut().enumerate() {
                if tables.contains(&index) {
                    space_above = 0.0;
                }
                add_up(&mut paragraph.style, &mut space_above);
            }
            for shape in &mut story.shapes {
                match &mut shape.content {
                    HeaderFooterShapeContent::Table(table) => add_up_in_table(table),
                    HeaderFooterShapeContent::TextBox(text_box) => {
                        add_up_in_blocks(&mut text_box.content);
                    }
                    HeaderFooterShapeContent::Shape(_) | HeaderFooterShapeContent::Picture(_) => {}
                }
            }
        }
    }
}

fn add_up(style: &mut ParagraphStyle, space_above: &mut f64) {
    let space_after: f64 = style.space_after.unwrap_or(0.0);
    if *space_above > 0.0 {
        style.space_before = Some(style.space_before.unwrap_or(0.0) + *space_above);
    }
    *space_above = space_after;
}

fn add_up_in_blocks(blocks: &mut [Block]) {
    let mut space_above: f64 = 0.0;
    for block in blocks {
        match block {
            Block::Paragraph(paragraph) => add_up_in_paragraph(paragraph, &mut space_above),
            Block::Caption(caption) => {
                add_up_in_paragraph(&mut caption.paragraph, &mut space_above);
            }
            Block::List(list) => {
                for paragraph in list.items.iter_mut().flat_map(|item| &mut item.content) {
                    add_up_in_paragraph(paragraph, &mut space_above);
                }
            }
            // These stand beside the text.
            Block::FloatingTable(table) => add_up_in_table(&mut table.table),
            Block::FloatingTextBox(text_box) => add_up_in_blocks(&mut text_box.content),
            Block::TextFrame(frame) => add_up_in_blocks(&mut frame.content),
            Block::DrawingGroup(group) => {
                for element in &mut group.elements {
                    match &mut element.kind {
                        FixedElementKind::TextBox(text_box) => {
                            add_up_in_blocks(&mut text_box.content);
                        }
                        FixedElementKind::Table(table) => add_up_in_table(table),
                        FixedElementKind::Image(_)
                        | FixedElementKind::Shape(_)
                        | FixedElementKind::SmartArt(_)
                        | FixedElementKind::Chart(_) => {}
                    }
                }
            }
            Block::FloatingImage(_) | Block::FloatingShape(_) => {}
            Block::Table(table) => {
                add_up_in_table(table);
                space_above = 0.0;
            }
            Block::Image(_)
            | Block::InlineImages(_)
            | Block::MathEquation(_)
            | Block::Chart(_)
            | Block::TableOfContents(_)
            | Block::PageBreak
            | Block::ColumnBreak => space_above = 0.0,
        }
    }
}

fn add_up_in_table(table: &mut Table) {
    for cell in table.rows.iter_mut().flat_map(|row| &mut row.cells) {
        add_up_in_blocks(&mut cell.content);
    }
}

fn add_up_in_paragraph(paragraph: &mut Paragraph, space_above: &mut f64) {
    for run in &mut paragraph.runs {
        if let Some(inline_box) = &mut run.inline_box {
            add_up_in_blocks(&mut inline_box.content);
        }
    }
    add_up(&mut paragraph.style, space_above);
}

#[cfg(test)]
#[path = "docx_paragraph_gaps_tests.rs"]
mod tests;
