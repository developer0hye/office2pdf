//! Text in the automatic colour, which Word prints white on a dark shading (issue #3074).
//!
//! The rule was measured in Word 16.118 for Mac.

use crate::ir::{
    Block, Color, FixedElementKind, HFInline, HeaderFooterParagraph, HeaderFooterShapeContent,
    Page, Paragraph, Run, Table, TextStyle,
};

/// Word prints the text white on a shading that is darker than this. In a row of gray, red,
/// green, yellow and blue shades the lightest dark one had 74.55 and the next one 74.75.
const DARK_LUMA: f64 = 74.65;

fn is_dark(shading: Color) -> bool {
    let luma: f64 =
        0.299 * f64::from(shading.r) + 0.587 * f64::from(shading.g) + 0.114 * f64::from(shading.b);
    luma < DARK_LUMA
}

/// Make the text without a stated colour white where the nearest shading around it is dark.
/// All styles must have reached the runs already.
// TODO(the markup of an equation holds its colors): equations on a dark shading stay black.
pub(super) fn resolve_automatic_colors(pages: &mut [Page]) {
    for page in pages {
        let (Page::Flow(flow) | Page::FlowContinuous(flow)) = page else {
            continue;
        };
        resolve_automatic_colors_in(&mut flow.content, None);
        for story in flow.stories_mut() {
            for paragraph in &mut story.paragraphs {
                resolve_in_story_paragraph(paragraph, None);
            }
            // The text of an anchored box got its colors where the box was read, because its
            // fill is a shape of its own here.
            for shape in &mut story.shapes {
                if let HeaderFooterShapeContent::Table(table) = &mut shape.content {
                    resolve_in_table(table, None);
                }
            }
        }
    }
}

/// The same for a paragraph of a header or footer that stands on `shading`.
// TODO(paint the shading of a header paragraph): it does not count, because the page does
// not show it.
pub(super) fn resolve_in_story_paragraph(
    paragraph: &mut HeaderFooterParagraph,
    shading: Option<Color>,
) {
    for element in &mut paragraph.elements {
        match element {
            HFInline::Run(run) => resolve_in_run(run, shading),
            HFInline::PageNumber(style) | HFInline::TotalPages(style) => {
                resolve_color(style, shading);
            }
            HFInline::Image(_) | HFInline::PositionedTab(_) => {}
        }
    }
}

/// The same for the text of a box that is filled with `shading`.
pub(super) fn resolve_automatic_colors_in(blocks: &mut [Block], shading: Option<Color>) {
    let surroundings = Surroundings {
        shading,
        paints_paragraphs: true,
    };
    resolve_in_blocks(blocks, surroundings);
}

/// What lies behind a paragraph.
#[derive(Clone, Copy)]
struct Surroundings {
    shading: Option<Color>,
    /// Whether the renderer paints the shading of the paragraphs themselves. A shading
    /// that is not painted must not count, or the text is white on white.
    paints_paragraphs: bool,
}

fn resolve_in_blocks(blocks: &mut [Block], surroundings: Surroundings) {
    for block in blocks {
        match block {
            Block::Paragraph(paragraph) => resolve_in_paragraph(paragraph, surroundings),
            Block::Caption(caption) => resolve_in_paragraph(&mut caption.paragraph, surroundings),
            Block::List(list) => {
                for paragraph in list.items.iter_mut().flat_map(|item| &mut item.content) {
                    resolve_in_paragraph(paragraph, surroundings);
                }
            }
            Block::Table(table) => resolve_in_table(table, surroundings.shading),
            Block::FloatingTable(table) => resolve_in_table(&mut table.table, surroundings.shading),
            Block::TextFrame(frame) => resolve_in_blocks(&mut frame.content, surroundings),
            // A box does not show what lies behind it to its text.
            Block::FloatingTextBox(text_box) => {
                resolve_automatic_colors_in(&mut text_box.content, text_box.fill);
            }
            Block::DrawingGroup(group) => {
                for element in &mut group.elements {
                    match &mut element.kind {
                        FixedElementKind::TextBox(text_box) => {
                            resolve_automatic_colors_in(&mut text_box.content, text_box.fill);
                        }
                        FixedElementKind::Table(table) => resolve_in_table(table, None),
                        FixedElementKind::Image(_)
                        | FixedElementKind::Shape(_)
                        | FixedElementKind::SmartArt(_)
                        | FixedElementKind::Chart(_) => {}
                    }
                }
            }
            Block::FloatingImage(_)
            | Block::FloatingShape(_)
            | Block::Image(_)
            | Block::InlineImages(_)
            | Block::MathEquation(_)
            | Block::Chart(_)
            | Block::TableOfContents(_)
            | Block::PageBreak
            | Block::ColumnBreak => {}
        }
    }
}

// TODO(#3077): count the shading of a paragraph in a cell when it is painted.
fn resolve_in_table(table: &mut Table, shading: Option<Color>) {
    for cell in table.rows.iter_mut().flat_map(|row| &mut row.cells) {
        let surroundings = Surroundings {
            shading: cell.background.or(shading),
            paints_paragraphs: false,
        };
        resolve_in_blocks(&mut cell.content, surroundings);
    }
}

fn resolve_in_paragraph(paragraph: &mut Paragraph, surroundings: Surroundings) {
    let shading: Option<Color> = paragraph
        .style
        .background
        .filter(|_| surroundings.paints_paragraphs)
        .or(surroundings.shading);
    if let Some(label) = &mut paragraph.style.numbering_label_style {
        resolve_color(label, shading);
    }
    for run in &mut paragraph.runs {
        resolve_in_run(run, shading);
    }
}

fn resolve_in_run(run: &mut Run, shading: Option<Color>) {
    resolve_color(&mut run.style, shading);
    if let Some(inline_box) = &mut run.inline_box {
        resolve_automatic_colors_in(&mut inline_box.content, inline_box.fill);
    }
    // The text of a note stands at the end of the page, not on this shading.
    for note_run in run.footnote.iter_mut().flat_map(|note| &mut note.content) {
        resolve_in_run(note_run, None);
    }
}

/// A highlight does not count: Word leaves the text on a black one black.
fn resolve_color(style: &mut TextStyle, shading: Option<Color>) {
    if style.color.is_none() && style.shading.or(shading).is_some_and(is_dark) {
        style.color = Some(Color::white());
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn the_shadings_that_word_prints_white_text_on_are_dark() {
        for (shading, dark) in [
            (Color::new(74, 74, 74), true),
            (Color::new(75, 75, 75), false),
            (Color::new(0, 0x7F, 0), true),
            (Color::new(0, 0x80, 0), false),
            (Color::new(0xF9, 0, 0), true),
            (Color::new(0xFA, 0, 0), false),
            (Color::new(0x54, 0x54, 0), true),
            (Color::new(0x55, 0x55, 0), false),
            (Color::new(0x98, 0, 0xFF), true),
            (Color::new(0x99, 0, 0xFF), false),
            (Color::new(0, 0x4D, 0xFF), true),
            (Color::new(0, 0x4E, 0xFF), false),
        ] {
            assert_eq!(is_dark(shading), dark, "{shading:?}");
        }
    }
}
