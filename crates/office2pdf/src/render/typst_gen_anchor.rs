//! Where an anchored drawing of a DOCX body stands on its page (issue #2313).
//!
//! `wp:positionH` and `wp:positionV` each name a frame, `relativeFrom`, and an offset from its
//! start or an alignment in it. Word for Mac 16.118 measures both the same way for text boxes,
//! shapes, groups and pictures:
//!
//! - `page`, `margin` and the single margins are areas of the page. A header or footer taller
//!   than its margin moves the edge of the body, and with it `margin`, `topMargin` and
//!   `bottomMargin`. A continuous section with other margins keeps those of the section that
//!   opened the page.
//! - `insideMargin` and `outsideMargin`, and the alignments `inside` and `outside`, change
//!   sides on a page with an even number. That is the number the page shows.
//! - `column` is the column of the text, and `paragraph` starts at the end of the gap after
//!   the paragraph before, above the space before its own.
//!
//! The generated `#place` starts from the place of the drawing in the flow, so a place on the
//! page is written as the distance from there, which only the layout knows.

use std::fmt::Write as _;

use super::{
    BodyTop, GenCtx, Margins, PageSize, aligned_offset, format_f64, section_first_page_expression,
};
use crate::ir::{
    DrawingGroup, FloatingImage, FloatingShape, FloatingTextBox, FrameAlign, FrameAnchor,
};

/// One axis of the place of a drawing: `offset_pt` from the start of `anchor`, or from the
/// edge of it that `align` names.
#[derive(Debug, Clone, Copy)]
struct AnchoredAxis {
    anchor: FrameAnchor,
    align: Option<FrameAlign>,
    offset_pt: f64,
    extent_pt: f64,
}

/// The place of a drawing.
#[derive(Debug, Clone, Copy)]
pub(super) struct AnchoredPlace {
    horizontal: AnchoredAxis,
    vertical: AnchoredAxis,
}

impl AnchoredPlace {
    /// A text box that is `offset_y_pt` below its paragraph when it counts from there.
    pub(super) fn of_text_box(text_box: &FloatingTextBox, offset_y_pt: f64) -> Self {
        Self {
            horizontal: AnchoredAxis {
                anchor: text_box.horizontal_anchor,
                align: text_box.horizontal_align,
                offset_pt: text_box.offset_x,
                extent_pt: text_box.width,
            },
            vertical: AnchoredAxis {
                anchor: text_box.vertical_anchor,
                align: text_box.vertical_position_align,
                offset_pt: if text_box.vertical_anchor == FrameAnchor::Text {
                    offset_y_pt
                } else {
                    text_box.offset_y
                },
                extent_pt: text_box.height,
            },
        }
    }

    pub(super) fn of_shape(shape: &FloatingShape) -> Self {
        Self {
            horizontal: AnchoredAxis {
                anchor: shape.horizontal_anchor,
                align: shape.horizontal_align,
                offset_pt: shape.offset_x,
                extent_pt: shape.width,
            },
            vertical: AnchoredAxis {
                anchor: shape.vertical_anchor,
                align: shape.vertical_position_align,
                offset_pt: shape.offset_y,
                extent_pt: shape.height,
            },
        }
    }

    /// A picture that is `offset_y_pt` below its paragraph when it counts from there.
    pub(super) fn of_picture(picture: &FloatingImage, offset_y_pt: f64) -> Self {
        let vertical_anchor: FrameAnchor = picture.vertical_anchor.frame_anchor();
        Self {
            horizontal: AnchoredAxis {
                anchor: picture.horizontal_anchor,
                align: picture.horizontal_align,
                offset_pt: picture.offset_x,
                extent_pt: picture.image.width.unwrap_or(0.0),
            },
            vertical: AnchoredAxis {
                anchor: vertical_anchor,
                align: picture.vertical_position_align,
                offset_pt: if vertical_anchor == FrameAnchor::Text {
                    offset_y_pt
                } else {
                    picture.offset_y
                },
                extent_pt: picture.image.height.unwrap_or(0.0),
            },
        }
    }

    /// `None` for a diagram in the line of its paragraph.
    pub(super) fn of_diagram(diagram: &DrawingGroup) -> Option<Self> {
        let anchor = diagram.anchor.as_ref()?;
        Some(Self {
            horizontal: AnchoredAxis {
                anchor: anchor.horizontal_anchor,
                align: anchor.horizontal_align,
                offset_pt: anchor.offset_x,
                extent_pt: diagram.width,
            },
            vertical: AnchoredAxis {
                anchor: anchor.vertical_anchor,
                align: anchor.vertical_position_align,
                offset_pt: anchor.offset_y,
                extent_pt: diagram.height,
            },
        })
    }

    /// Whether the drawing counts from its paragraph.
    pub(super) fn hangs_from_paragraph(&self) -> bool {
        self.vertical.anchor == FrameAnchor::Text
    }
}

/// Opens the `#place` of a drawing, which starts from its place in the flow. The returned
/// markup closes it after the drawing.
pub(super) fn open_place(
    out: &mut String,
    place: &AnchoredPlace,
    ctx: &GenCtx,
    floats: bool,
) -> &'static str {
    let (x, x_varies) = flow_offset_x(&place.horizontal, ctx);
    let page_x: Option<String> = page_x(&place.horizontal, ctx);
    let page_y: Option<String> = page_y(&place.vertical, ctx);
    let needs_context: bool = page_x.is_some() || page_y.is_some() || x_varies;
    if needs_context {
        out.push_str("#context [\n");
    }
    let dx: String = match page_x {
        Some(page_x) => {
            out.push_str("#let anchor_x = here().position().x\n");
            format!("{page_x} - anchor_x")
        }
        None => x,
    };
    let dy: String = match page_y {
        Some(page_y) => {
            out.push_str("#let anchor_y = here().position().y\n");
            format!("{page_y} - anchor_y")
        }
        // A paragraph has no height before it is laid out, and Word puts a drawing that is
        // aligned in one at its top.
        None => length(place.vertical.offset_pt),
    };
    let _ = write!(out, "#place(top + left, dx: {dx}, dy: {dy}");
    if floats {
        out.push_str(", float: true");
        // The text of a cell follows the drawing at once, so that the row is as high as the
        // two. Typst would keep 1.5em between them.
        if ctx.table_depth > 0 {
            out.push_str(", clearance: 0pt");
        }
    }
    out.push_str(")[");
    if needs_context { "]\n]\n" } else { "]\n" }
}

/// The horizontal offset from the start of the column, and whether it varies from page to
/// page.
fn flow_offset_x(axis: &AnchoredAxis, ctx: &GenCtx) -> (String, bool) {
    let offset = |is_odd: bool| {
        aligned_offset(
            axis.align.map(|align| align.on_page(is_odd)),
            ctx.available_measure_pt.unwrap_or(axis.extent_pt),
            Some(axis.extent_pt),
        ) + axis.offset_pt
    };
    let (odd, even): (f64, f64) = (offset(true), offset(false));
    (by_page_number(odd, even, ctx), odd != even)
}

/// The distance from the left edge of the page, or `None` for a drawing that counts from its
/// column.
///
/// TODO(mirrored margins, #3062): the body does not swap its margins on even pages yet, and a
/// drawing counts from the margins that the body has.
fn page_x(axis: &AnchoredAxis, ctx: &GenCtx) -> Option<String> {
    if axis.anchor == FrameAnchor::Text {
        return None;
    }
    let size: PageSize = ctx.active_page_size?;
    let margins: Margins = ctx.active_page_margins?;
    Some(axis.on_page(size.width, margins.left, margins.right, ctx))
}

/// The distance from the top edge of the page, or `None` for a drawing that counts from its
/// paragraph.
///
/// TODO(footer of the first page): a first page whose own footer is taller than the others
/// raises the bottom of its body alone, which this does not follow.
fn page_y(axis: &AnchoredAxis, ctx: &GenCtx) -> Option<String> {
    if axis.anchor == FrameAnchor::Text {
        return None;
    }
    let size: PageSize = ctx.active_page_size?;
    let margins: Margins = ctx.active_page_margins?;
    // TODO(anchors in table cells): there the section's own margins still count.
    let body_edges: Option<(BodyTop, f64)> = ctx
        .active_body_top
        .zip(ctx.active_body_bottom_pt)
        .filter(|_| ctx.table_depth == 0);
    let Some((body_top, body_bottom_pt)) = body_edges else {
        return Some(axis.on_page(size.height, margins.top, margins.bottom, ctx));
    };
    let below = |body_top_pt: f64| {
        axis.on_page(size.height, body_top_pt, size.height - body_bottom_pt, ctx)
    };
    let other_pages: String = below(body_top.margin_pt);
    Some(match body_top.first_page {
        Some((section_index, top_pt)) if below(top_pt) != other_pages => format!(
            "(if here().page() == {} {{ {} }} else {{ {other_pages} }})",
            section_first_page_expression(section_index),
            below(top_pt),
        ),
        _ => other_pages,
    })
}

impl AnchoredAxis {
    /// The distance from the edge of a page of `page_extent_pt` with these margins.
    fn on_page(
        &self,
        page_extent_pt: f64,
        leading_margin_pt: f64,
        trailing_margin_pt: f64,
        ctx: &GenCtx,
    ) -> String {
        let place = |is_odd: bool| {
            let (origin, available): (f64, f64) = self.anchor.on_page(is_odd).page_span(
                page_extent_pt,
                leading_margin_pt,
                trailing_margin_pt,
            );
            let align: Option<FrameAlign> = self.align.map(|align| align.on_page(is_odd));
            origin + aligned_offset(align, available, Some(self.extent_pt)) + self.offset_pt
        };
        by_page_number(place(true), place(false), ctx)
    }
}

/// Typst code for a length that is one on the pages with an odd number and another on those
/// with an even number. It needs a context if they differ.
fn by_page_number(odd_pt: f64, even_pt: f64, ctx: &GenCtx) -> String {
    if odd_pt == even_pt {
        return length(odd_pt);
    }
    format!(
        "(if calc.odd({}) {{ {} }} else {{ {} }})",
        ctx.page_fields.number_expression(),
        length(odd_pt),
        length(even_pt)
    )
}

fn length(points: f64) -> String {
    format!("{}pt", format_f64(points))
}

/// Draws a picture that takes no room in the text.
///
/// The outer `#place` has no vertical alignment, so it stands at its place in the flow, after
/// the gap Typst leaves between two paragraphs. That is the larger of the space after the one
/// and before the other, of which `space_after_gap_pt` is what the other one adds. Word counts
/// from above it.
///
/// TODO(paragraph on the next page): a picture whose paragraph moves on to the next page
/// stays at the end of the page before.
pub(super) fn open_unwrapped_picture(
    out: &mut String,
    picture: &FloatingImage,
    space_after_gap_pt: f64,
    ctx: &GenCtx,
) -> String {
    let place = AnchoredPlace::of_picture(picture, picture.offset_y);
    out.push_str("#place(left");
    if place.hangs_from_paragraph() && space_after_gap_pt > 0.0 {
        // No space stands above the paragraph at the top of a page.
        let limit: String = ctx
            .active_body_top
            .map_or_else(|| length(0.0), |top| top.limit_expression());
        let _ = write!(
            out,
            ")[#context place(top + left, dy: if here().position().y > {limit} {{ -{} }} else {{ 0pt }})[",
            length(space_after_gap_pt)
        );
        let close: &str = open_place(out, &place, ctx, false);
        return format!("{close}]]\n");
    }
    out.push_str(")[");
    let close: &str = open_place(out, &place, ctx, false);
    format!("{close}]\n")
}
