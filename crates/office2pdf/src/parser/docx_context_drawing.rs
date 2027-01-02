use std::cell::Cell;

use crate::ir::{
    BorderSide, Color, FrameAlign, FrameAnchor, Insets, Margins, PageSize, TextBoxVerticalAlign,
};
use crate::parser::pptx::ThemeLineStyle;
use crate::parser::xml_util::OOXML_XML_VERSION;
use quick_xml::events::BytesStart;

use super::anchor::{frame_align, frame_anchor};
use super::docx_context_shape::{ShapeBuilder, ShapeScanState, ShapeTheme, linked_text_box_ids};
use super::paragraph_cursor::hides_its_drawings;
use super::relative_size::{RelativeBoxSize, scan_relative_sizes};

#[derive(Debug, Clone, Default)]
pub(in super::super) struct DrawingTextBoxInfo {
    relative_size: RelativeBoxSize,
    pub(in super::super) width_pt: Option<f64>,
    pub(in super::super) height_pt: Option<f64>,
    /// Outline from the shape's `a:ln` or the `a:lnRef` of its style, `None` when it
    /// paints none.
    pub(in super::super) stroke: Option<BorderSide>,
    /// The frame holds one colour from the direct fill or style. A pattern
    /// contributes its background and a gradient contributes its first stop.
    pub(in super::super) fill: Option<Color>,
    /// Distance from the box's edges to its text, from `wps:bodyPr` and `a:ln`.
    pub(in super::super) padding: Insets,
    pub(in super::super) vertical_align: TextBoxVerticalAlign,
    pub(in super::super) clip_text: bool,
    pub(in super::super) horizontal_anchor: FrameAnchor,
    pub(in super::super) horizontal_align: Option<FrameAlign>,
    pub(in super::super) vertical_anchor: FrameAnchor,
    pub(in super::super) vertical_position_align: Option<FrameAlign>,
}

pub(in super::super) struct DrawingTextBoxContext {
    text_boxes: Vec<DrawingTextBoxInfo>,
    cursor: Cell<usize>,
    pub(in super::super) page_setup: Option<(PageSize, Margins)>,
}

impl DrawingTextBoxContext {
    pub(in super::super) fn from_xml(xml: Option<&str>) -> Self {
        Self::from_xml_with_theme(xml, None)
    }

    pub(in super::super) fn from_xml_with_theme(
        xml: Option<&str>,
        theme_xml: Option<&str>,
    ) -> Self {
        Self {
            // Pictures also carry sizeRel. Only a txbx element can give a
            // body shape a text box ID, so skip both scans without one.
            text_boxes: xml
                .filter(|xml| xml.contains("txbx"))
                .map(|xml| scan_drawing_text_boxes(xml, &ShapeTheme::from_xml(theme_xml)))
                .unwrap_or_default(),
            cursor: Cell::new(0),
            page_setup: None,
        }
    }

    pub(in super::super) fn needs_page_setup(&self) -> bool {
        self.text_boxes
            .iter()
            .any(|info| info.relative_size.is_set())
    }

    pub(in super::super) fn consume_next(&self) -> DrawingTextBoxInfo {
        let index = self.cursor.get();
        self.cursor.set(index + 1);
        let mut info = self.text_boxes.get(index).cloned().unwrap_or_default();
        if let Some(setup) = self.page_setup {
            let (width, height) = info.relative_size.resolve(setup, info.clip_text);
            info.width_pt = width.or(info.width_pt);
            info.height_pt = height.or(info.height_pt);
        }
        info
    }
}

/// Collect eligible top-level `wps:wsp` body text boxes in document order.
/// Keep their stored and relative dimensions, frame styles and placement
/// together until the owning section supplies the page setup.
///
/// The shared [`ShapeScanState`] reads the extent, outline, fills and body
/// properties. This scan preserves the alignment and reference frame of
/// `wp:positionH` and `wp:positionV`.
fn scan_drawing_text_boxes(xml: &str, theme: &ShapeTheme) -> Vec<DrawingTextBoxInfo> {
    let links = linked_text_box_ids(xml);
    let sizes = scan_relative_sizes(xml);
    let mut relative_size = RelativeBoxSize::default();
    let mut reader = quick_xml::Reader::from_str(xml);
    let mut buffer: Vec<u8> = Vec::new();
    let mut result: Vec<DrawingTextBoxInfo> = Vec::new();
    let mut in_body: bool = false;
    let mut drawing_depth: usize = 0;
    let mut horizontal_anchor: FrameAnchor = FrameAnchor::Text;
    let mut horizontal_align: Option<FrameAlign> = None;
    let mut vertical_anchor: FrameAnchor = FrameAnchor::Text;
    let mut vertical_position_align: Option<FrameAlign> = None;
    let mut in_position_h: bool = false;
    let mut in_horizontal_align: bool = false;
    let mut in_position_v: bool = false;
    let mut in_vertical_align: bool = false;
    let mut state: ShapeScanState = ShapeScanState::default();
    let mut builder: Option<ShapeBuilder> = None;

    // docx-rs reduces `<wp:align>` to a zero offset; keep its text and
    // reference frame alongside the drawing metadata it already omits.
    loop {
        let start = reader.buffer_position() as usize;
        match reader.read_event_into(&mut buffer) {
            Ok(quick_xml::events::Event::Start(ref element)) if hides_its_drawings(element) => {
                if reader
                    .read_to_end_into(element.name(), &mut Vec::new())
                    .is_err()
                {
                    break;
                }
            }
            Ok(quick_xml::events::Event::Start(ref element)) => {
                match element.local_name().as_ref() {
                    b"body" => in_body = true,
                    b"drawing" if in_body => {
                        if drawing_depth == 0 {
                            builder = Some(ShapeBuilder::default());
                            relative_size = RelativeBoxSize::default();
                            state.reset();
                            horizontal_anchor = FrameAnchor::Text;
                            horizontal_align = None;
                            vertical_anchor = FrameAnchor::Text;
                            vertical_position_align = None;
                            in_position_h = false;
                            in_horizontal_align = false;
                            in_position_v = false;
                            in_vertical_align = false;
                        }
                        drawing_depth += 1;
                    }
                    b"anchor" if drawing_depth == 1 => {
                        if let Some(size) = sizes.get(&start) {
                            relative_size = *size;
                        }
                    }
                    b"positionH" if drawing_depth == 1 => {
                        horizontal_anchor = drawing_position_anchor(element);
                        horizontal_align = None;
                        in_position_h = true;
                    }
                    b"align" if drawing_depth == 1 && in_position_h => {
                        in_horizontal_align = true;
                    }
                    b"positionV" if drawing_depth == 1 => {
                        vertical_anchor = drawing_position_anchor(element);
                        vertical_position_align = None;
                        in_position_v = true;
                    }
                    b"align" if drawing_depth == 1 && in_position_v => {
                        in_vertical_align = true;
                    }
                    // Only the box's own `wps:wsp` describes the box. A nested
                    // `w:drawing` inside `w:txbxContent` — a picture in one of
                    // the box's paragraphs — carries its own `wp:extent`,
                    // `a:ln` and `a:solidFill`, and would otherwise overwrite
                    // the box's size and frame with the picture's.
                    _ if drawing_depth == 1 => {
                        state.start(builder.as_mut(), element, &mut reader, theme);
                    }
                    _ => {}
                }
            }
            Ok(quick_xml::events::Event::Empty(ref element)) => {
                if drawing_depth == 1 {
                    if element.local_name().as_ref() == b"positionH" {
                        horizontal_anchor = drawing_position_anchor(element);
                        horizontal_align = None;
                    } else if element.local_name().as_ref() == b"positionV" {
                        vertical_anchor = drawing_position_anchor(element);
                        vertical_position_align = None;
                    } else {
                        state.empty(builder.as_mut(), element, theme);
                    }
                }
            }
            Ok(quick_xml::events::Event::Text(ref text)) if in_horizontal_align => {
                if let Ok(value) = text.xml_content(OOXML_XML_VERSION) {
                    horizontal_align = frame_align(value.trim());
                }
            }
            Ok(quick_xml::events::Event::Text(ref text)) if in_vertical_align => {
                if let Ok(value) = text.xml_content(OOXML_XML_VERSION) {
                    vertical_position_align = frame_align(value.trim());
                }
            }
            Ok(quick_xml::events::Event::End(ref element)) => match element.local_name().as_ref() {
                b"body" => in_body = false,
                b"align" if in_horizontal_align => in_horizontal_align = false,
                b"align" if in_vertical_align => in_vertical_align = false,
                b"positionH" if in_position_h => {
                    in_position_h = false;
                    in_horizontal_align = false;
                }
                b"positionV" if in_position_v => {
                    in_position_v = false;
                    in_vertical_align = false;
                }
                b"drawing" if drawing_depth > 0 => {
                    drawing_depth -= 1;
                    if drawing_depth == 0
                        && let Some(mut builder) = builder.take()
                        && builder.is_text_box()
                    {
                        builder.preserve_linked_story(&links);
                        result.push(text_box_info(
                            &builder,
                            relative_size,
                            horizontal_anchor,
                            horizontal_align,
                            vertical_anchor,
                            vertical_position_align,
                            &theme.line_styles,
                        ));
                    }
                }
                other if drawing_depth == 1 => state.end(other),
                _ => {}
            },
            Ok(quick_xml::events::Event::Eof) => break,
            Err(_) => break,
            _ => {}
        }
        buffer.clear();
    }

    result
}

fn drawing_position_anchor(element: &BytesStart<'_>) -> FrameAnchor {
    element
        .attributes()
        .flatten()
        .find(|attribute| attribute.key.local_name().as_ref() == b"relativeFrom")
        .and_then(|attribute| {
            let value = std::str::from_utf8(attribute.value.as_ref()).ok()?;
            Some(frame_anchor(value))
        })
        .unwrap_or_default()
}

fn text_box_info(
    builder: &ShapeBuilder,
    relative_size: RelativeBoxSize,
    horizontal_anchor: FrameAnchor,
    horizontal_align: Option<FrameAlign>,
    vertical_anchor: FrameAnchor,
    vertical_position_align: Option<FrameAlign>,
    theme_line_styles: &[ThemeLineStyle],
) -> DrawingTextBoxInfo {
    let (width_pt, height_pt) = builder.box_size_pt();
    let (stroke, fill) = builder.text_box_frame(theme_line_styles);
    DrawingTextBoxInfo {
        relative_size,
        width_pt,
        height_pt,
        stroke,
        fill,
        padding: builder.text_box_insets(theme_line_styles),
        vertical_align: builder.text_box_vertical_align(),
        clip_text: builder.clip_text,
        horizontal_anchor,
        horizontal_align,
        vertical_anchor,
        vertical_position_align,
    }
}
