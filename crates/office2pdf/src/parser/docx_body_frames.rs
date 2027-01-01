//! Which body paragraphs and tables share a `w:framePr` frame, and what the flow keeps of
//! them. The rules for each kind of frame are in the parent module.
//!
//! A block-level content control (`w:sdt`) only marks its content up: Word for Mac 16.118
//! exports a document with frames in and beside controls, nested ones and one with a table
//! included, exactly like the same document without the controls (issue #2231).

use std::collections::HashMap;
use std::ops::Range;

use super::{
    FixedFrameGroup, TaggedElement, fixed_text_frame, is_empty_lifted_frame, join_fixed_text_frame,
    keep_line_in_top_margin_frame_box, leading_frame_property, lifted_text_frame,
};
use crate::ir::Block;

/// A paragraph or table of the body or a grouped text box. A top-level bookmark or
/// table of contents ends a run of body children that share a frame.
#[derive(Clone, Copy)]
pub(super) enum FlowChild<'a> {
    Paragraph(&'a docx_rs::Paragraph),
    Table(&'a docx_rs::Table),
    Other,
}

/// The body's flow children, each with the frame it would sit in, and the frames that the
/// conversion has opened so far. Frames are found and joined by flow index, the position in
/// `children`.
pub(super) struct BodyFrames<'a> {
    children: Vec<FlowChild<'a>>,
    /// Each flow child's [`leading_frame_property`].
    frames: Vec<Option<docx_rs::FrameProperty>>,
    /// The flow index at which each body child starts, then the number of flow children.
    body_starts: Vec<usize>,
    /// The flow index at which the frame of the last top-margin frame box opened starts, so
    /// that the frame's later lines join that box.
    open_box: Option<usize>,
    /// The last run of children that share a frame at a fixed place on its page, so that its
    /// later children join that frame.
    open_fixed: Option<FixedFrameGroup>,
    /// Whether the document lays out like Word 2013 and later, which keeps the box of an empty
    /// frame at the top margin ([`keep_line_in_top_margin_frame_box`]).
    keeps_top_margin_boxes: bool,
}

impl<'a> BodyFrames<'a> {
    pub(super) fn new(
        body: &'a [docx_rs::DocumentChild],
        style_frames: &HashMap<String, docx_rs::FrameProperty>,
        default_style_id: Option<&str>,
        keeps_top_margin_boxes: bool,
    ) -> Self {
        let mut children: Vec<FlowChild<'a>> = Vec::with_capacity(body.len());
        let mut body_starts: Vec<usize> = Vec::with_capacity(body.len() + 1);
        for child in body {
            body_starts.push(children.len());
            visit_flow_children(child, |item| children.push(item));
        }
        body_starts.push(children.len());
        let frames: Vec<Option<docx_rs::FrameProperty>> = children
            .iter()
            .map(|child| leading_frame_property(*child, style_frames, default_style_id))
            .collect();
        Self {
            children,
            frames,
            body_starts,
            open_box: None,
            open_fixed: None,
            keeps_top_margin_boxes,
        }
    }

    /// The flow indices of the body child at `body_index`: several for a content control.
    pub(super) fn flow_range(&self, body_index: usize) -> Range<usize> {
        self.body_starts[body_index]..self.body_starts[body_index + 1]
    }

    pub(super) fn child(&self, index: usize) -> FlowChild<'a> {
        self.children[index]
    }

    pub(super) fn is_framed(&self, index: usize) -> bool {
        self.frames[index].is_some()
    }

    /// What the flow keeps of `para`, the flow child at `index`, converted to `converted`: the
    /// paragraph, its frame, or nothing when it joins a frame already open or its empty frame
    /// leaves no line.
    pub(super) fn place_paragraph(
        &mut self,
        elements: &mut Vec<TaggedElement>,
        para: &docx_rs::Paragraph,
        converted: Vec<TaggedElement>,
        index: usize,
    ) -> Vec<TaggedElement> {
        if let Some(frame) = self.frames[index].as_ref().and_then(fixed_text_frame) {
            return join_fixed_text_frame(
                elements,
                &mut self.open_fixed,
                frame,
                converted,
                &self.children,
                &self.frames,
                index,
            );
        }
        if is_empty_lifted_frame(&converted, &self.children, &self.frames, index) {
            tracing::debug!(
                format = "DOCX",
                flow_index = index,
                "Empty framed paragraph leaves no body line"
            );
            if !self.keeps_top_margin_boxes {
                return Vec::new();
            }
            return keep_line_in_top_margin_frame_box(
                elements,
                &mut self.open_box,
                para,
                converted,
                &self.frames,
                index,
            );
        }
        if let Some(frame) = lifted_text_frame(&converted, &self.frames, index) {
            tracing::debug!(
                format = "DOCX",
                flow_index = index,
                x_pt = frame.x,
                y_pt = frame.y,
                width_pt = frame.width,
                height_pt = frame.height,
                "Framed paragraph lifted out of the body flow"
            );
            return vec![TaggedElement::Plain(vec![Block::TextFrame(Box::new(
                frame,
            ))])];
        }
        converted
    }

    /// What the flow keeps of the table at flow index `index`, converted to `converted`: the
    /// table, its frame, or nothing when it joins a frame.
    pub(super) fn place_table(
        &mut self,
        elements: &mut Vec<TaggedElement>,
        converted: Vec<TaggedElement>,
        index: usize,
    ) -> Vec<TaggedElement> {
        match self.frames[index].as_ref().and_then(fixed_text_frame) {
            Some(frame) => join_fixed_text_frame(
                elements,
                &mut self.open_fixed,
                frame,
                converted,
                &self.children,
                &self.frames,
                index,
            ),
            None => converted,
        }
    }
}

/// Block controls expose their stored paragraphs and tables in document order.
/// The paragraph scans count each paragraph in a grouped text box, including
/// paragraphs inside its table cells (#3178).
pub(super) fn visit_flow_children<'a>(
    child: &'a docx_rs::DocumentChild,
    mut visit: impl FnMut(FlowChild<'a>),
) {
    match child {
        docx_rs::DocumentChild::Paragraph(para) => visit(FlowChild::Paragraph(para)),
        docx_rs::DocumentChild::Table(table) => visit(FlowChild::Table(table)),
        docx_rs::DocumentChild::StructuredDataTag(control) => {
            visit_control_children(control, &mut visit);
        }
        _ => visit(FlowChild::Other),
    }
}

fn visit_control_children<'a>(
    control: &'a docx_rs::StructuredDataTag,
    visit: &mut impl FnMut(FlowChild<'a>),
) {
    for child in &control.children {
        match child {
            docx_rs::StructuredDataTagChild::Paragraph(para) => {
                visit(FlowChild::Paragraph(para));
            }
            docx_rs::StructuredDataTagChild::Table(table) => {
                visit(FlowChild::Table(table));
            }
            docx_rs::StructuredDataTagChild::StructuredDataTag(nested) => {
                visit_control_children(nested, visit);
            }
            _ => {}
        }
    }
}
