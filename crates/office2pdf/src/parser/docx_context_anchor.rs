//! The place a `wp:anchor` states for its drawing, read the same way for the body, the
//! headers and the footers (issue #2313).

use crate::ir::{Block, FloatingImageVerticalAnchor, FrameAlign, FrameAnchor, WrapMode};

use super::picture::{AnchorAxisPlacement, AnchorPlacement};

/// The frame that the `relativeFrom` of a `wp:positionH` or a `wp:positionV` names.
pub(in super::super) fn frame_anchor(relative_from: &str) -> FrameAnchor {
    match relative_from {
        "page" => FrameAnchor::Page,
        "margin" => FrameAnchor::Margin,
        "leftMargin" | "topMargin" => FrameAnchor::LeadingMargin,
        "rightMargin" | "bottomMargin" => FrameAnchor::TrailingMargin,
        "insideMargin" => FrameAnchor::InsideMargin,
        "outsideMargin" => FrameAnchor::OutsideMargin,
        // `column` and `paragraph`.
        // TODO(position in the line): `character` counts from the anchor's place in its
        // line, which `place_drawing` adds, and `line` from the top of that line, which only
        // differs from the paragraph if text stands before the anchor (#3005).
        _ => FrameAnchor::Text,
    }
}

/// The edge of that frame a `wp:align` names.
pub(in super::super) fn frame_align(align: &str) -> Option<FrameAlign> {
    match align {
        "left" | "top" | "start" => Some(FrameAlign::Start),
        "center" => Some(FrameAlign::Center),
        "right" | "bottom" | "end" => Some(FrameAlign::End),
        "inside" => Some(FrameAlign::Inside),
        "outside" => Some(FrameAlign::Outside),
        _ => None,
    }
}

/// Where the run that anchors a drawing stands.
#[derive(Clone, Copy)]
pub(in super::super) struct AnchorRun {
    /// Whether it is in the flow of the page, and not in a table cell or a text box.
    pub(in super::super) is_in_page_flow: bool,
    /// Its distance from the left of the column, as far as that is known.
    pub(in super::super) line_x_pt: f64,
}

/// Gives the blocks of one body drawing the frames that its `wp:anchor` counts from. Their
/// offsets are read already. `group_size_pt` is the width and the height of a group, whose
/// members are blocks of their own.
///
/// Only a drawing in the flow of the page gets a place on the page. Everything in a table
/// cell counts from the cell (`layoutInCell`), and a drawing that text wraps beside floats at
/// the top of its page (#2353).
pub(in super::super) fn place_drawing(
    blocks: &mut [Block],
    anchor: Option<&AnchorPlacement>,
    group_size_pt: Option<(f64, f64)>,
    run: AnchorRun,
) {
    if !run.is_in_page_flow || blocks.iter().any(floats_beside_text) {
        blocks.iter_mut().for_each(keep_in_flow);
        return;
    }
    let Some(anchor) = anchor else {
        return;
    };
    let mut anchor: AnchorPlacement = *anchor;
    if anchor.horizontal.counts_from_character {
        place_at_character(
            blocks,
            anchor.horizontal.align,
            group_size_pt,
            run.line_x_pt,
        );
        anchor.horizontal.align = None;
    }
    if let Some(group_size_pt) = group_size_pt {
        place_group(blocks, &anchor, group_size_pt);
        return;
    }
    let AnchorPlacement {
        horizontal,
        vertical,
        ..
    } = anchor;
    for block in blocks {
        match block {
            Block::FloatingShape(shape) => {
                shape.horizontal_anchor = horizontal.frame();
                shape.horizontal_align = horizontal.align;
                shape.vertical_anchor = vertical.frame();
                shape.vertical_position_align = vertical.align;
            }
            Block::FloatingImage(picture) => {
                picture.horizontal_anchor = horizontal.frame();
                picture.horizontal_align = horizontal.align;
                // docx-rs spells it `outsizeMargin` and reads the margins instead.
                if vertical.frame() == FrameAnchor::OutsideMargin {
                    picture.vertical_anchor = FloatingImageVerticalAnchor::OutsideMargin;
                }
                picture.vertical_position_align = vertical.align;
            }
            Block::DrawingGroup(diagram) => {
                if let Some(anchor) = diagram.anchor.as_mut() {
                    anchor.horizontal_anchor = horizontal.frame();
                    anchor.horizontal_align = horizontal.align;
                    anchor.vertical_anchor = vertical.frame();
                    anchor.vertical_position_align = vertical.align;
                }
            }
            // A text box carries its frames already.
            _ => {}
        }
    }
}

/// Moves the blocks of a drawing from the start of the column to the anchor's place in its
/// line. That has no width, so an aligned drawing starts there, stands around it or ends there.
fn place_at_character(
    blocks: &mut [Block],
    align: Option<FrameAlign>,
    group_size_pt: Option<(f64, f64)>,
    line_x_pt: f64,
) {
    let share: f64 = match align.map(|align| align.on_page(true)) {
        Some(FrameAlign::Center) => 0.5,
        Some(FrameAlign::End) => 1.0,
        _ => 0.0,
    };
    let start = |width_pt: f64| {
        line_x_pt - share * group_size_pt.map_or(width_pt, |(group_width, _)| group_width)
    };
    for block in blocks {
        match block {
            Block::FloatingShape(shape) => shape.offset_x += start(shape.width),
            Block::FloatingTextBox(text_box) => {
                text_box.offset_x += start(text_box.width);
                text_box.horizontal_align = None;
            }
            Block::FloatingImage(picture) => {
                picture.offset_x += start(picture.image.width.unwrap_or(0.0));
            }
            Block::DrawingGroup(diagram) => {
                let width_pt: f64 = diagram.width;
                if let Some(anchor) = diagram.anchor.as_mut() {
                    anchor.offset_x += start(width_pt);
                }
            }
            _ => {}
        }
    }
}

/// Whether the renderer floats the block at the top of its page.
fn floats_beside_text(block: &Block) -> bool {
    match block {
        Block::FloatingTextBox(text_box) => {
            matches!(text_box.wrap_mode, WrapMode::Square | WrapMode::Tight)
        }
        Block::DrawingGroup(diagram) => diagram.anchor.as_ref().is_some_and(|anchor| {
            matches!(
                anchor.wrap_mode,
                WrapMode::Square | WrapMode::Tight | WrapMode::TopAndBottom
            )
        }),
        _ => false,
    }
}

/// Gives the members of a group the frames that the anchor of the group counts from.
///
/// An aligned member would put itself at the edge the group stands at, so its offset takes
/// up what it is smaller than the group.
///
/// TODO(facing pages): a group aligned to the inside or the outside stands on every page
/// as on one with an odd number.
fn place_group(members: &mut [Block], anchor: &AnchorPlacement, (width, height): (f64, f64)) {
    let [horizontal, vertical] =
        [&anchor.horizontal, &anchor.vertical].map(|axis| AnchorAxisPlacement {
            align: axis.align.map(|align| align.on_page(true)),
            ..*axis
        });
    let inset = |align: Option<FrameAlign>, group_pt: f64, member_pt: f64| match align {
        Some(FrameAlign::Center) => (member_pt - group_pt) / 2.0,
        Some(FrameAlign::End) => member_pt - group_pt,
        _ => 0.0,
    };
    for member in members {
        match member {
            Block::FloatingShape(shape) => {
                shape.horizontal_anchor = horizontal.frame();
                shape.horizontal_align = horizontal.align;
                shape.offset_x += inset(horizontal.align, width, shape.width);
                shape.vertical_anchor = vertical.frame();
                shape.vertical_position_align = vertical.align;
                shape.offset_y += inset(vertical.align, height, shape.height);
            }
            Block::FloatingTextBox(text_box) => {
                text_box.horizontal_anchor = horizontal.frame();
                text_box.horizontal_align = horizontal.align;
                text_box.offset_x += inset(horizontal.align, width, text_box.width);
                text_box.vertical_anchor = vertical.frame();
                text_box.vertical_position_align = vertical.align;
                text_box.offset_y += inset(vertical.align, height, text_box.height);
            }
            _ => {}
        }
    }
}

/// Takes the places on the page from a text box or a diagram that is not in the flow of the
/// page. The horizontal offset of a text box stays one from its place in the flow.
///
/// TODO(anchors in table cells, #2353): an aligned text box stands at an edge of the page's
/// margins instead of its cell's, and one placed vertically on the page counts from the page.
fn keep_in_flow(block: &mut Block) {
    let page_or_text = |anchor: FrameAnchor| match anchor {
        FrameAnchor::Page | FrameAnchor::Margin => anchor,
        _ => FrameAnchor::Text,
    };
    match block {
        Block::FloatingTextBox(text_box) => {
            for align in [
                &mut text_box.horizontal_align,
                &mut text_box.vertical_position_align,
            ] {
                *align = align
                    .filter(|align| !matches!(align, FrameAlign::Inside | FrameAlign::Outside));
            }
            text_box.horizontal_anchor =
                match (text_box.horizontal_align, text_box.horizontal_anchor) {
                    (None, _) => FrameAnchor::Text,
                    (Some(_), FrameAnchor::Page) => FrameAnchor::Page,
                    (Some(_), _) => FrameAnchor::Margin,
                };
            text_box.vertical_anchor = page_or_text(text_box.vertical_anchor);
        }
        Block::DrawingGroup(diagram) => {
            if let Some(anchor) = diagram.anchor.as_mut() {
                anchor.horizontal_anchor = page_or_text(anchor.horizontal_anchor);
                anchor.vertical_anchor = page_or_text(anchor.vertical_anchor);
            }
        }
        _ => {}
    }
}

#[cfg(test)]
#[path = "docx_context_anchor_tests.rs"]
mod tests;
