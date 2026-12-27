use std::cell::Cell;

use crate::ir::{BorderSide, Color, FrameAlign, FrameAnchor, Insets, TextBoxVerticalAlign};
use crate::parser::pptx::ThemeLineStyle;
use crate::parser::xml_util::OOXML_XML_VERSION;
use quick_xml::events::BytesStart;

use super::docx_context_shape::{ShapeBuilder, ShapeScanState, ShapeTheme};
use super::paragraph_cursor::hides_its_drawings;

#[derive(Debug, Clone, Default)]
pub(in super::super) struct DrawingTextBoxInfo {
    pub(in super::super) width_pt: Option<f64>,
    pub(in super::super) height_pt: Option<f64>,
    /// Outline from the shape's `a:ln` or the `a:lnRef` of its style, `None` when it
    /// paints none.
    pub(in super::super) stroke: Option<BorderSide>,
    /// Background from the shape's `a:solidFill` or the `a:fillRef` of its style.
    pub(in super::super) fill: Option<Color>,
    /// Distance from the box's edges to its text, from `wps:bodyPr` and `a:ln`.
    pub(in super::super) padding: Insets,
    pub(in super::super) vertical_align: TextBoxVerticalAlign,
    pub(in super::super) horizontal_anchor: FrameAnchor,
    pub(in super::super) horizontal_align: Option<FrameAlign>,
    pub(in super::super) vertical_anchor: FrameAnchor,
    pub(in super::super) vertical_position_align: Option<FrameAlign>,
}

pub(in super::super) struct DrawingTextBoxContext {
    text_boxes: Vec<DrawingTextBoxInfo>,
    cursor: Cell<usize>,
}

impl DrawingTextBoxContext {
    pub(in super::super) fn from_xml(xml: Option<&str>) -> Self {
        Self::from_xml_with_theme(xml, None)
    }

    pub(in super::super) fn from_xml_with_theme(
        xml: Option<&str>,
        theme_xml: Option<&str>,
    ) -> Self {
        let theme = ShapeTheme::from_xml(theme_xml);
        Self {
            text_boxes: xml
                .map(|xml| scan_drawing_text_boxes(xml, &theme))
                .unwrap_or_default(),
            cursor: Cell::new(0),
        }
    }

    pub(in super::super) fn consume_next(&self) -> DrawingTextBoxInfo {
        let index = self.cursor.get();
        self.cursor.set(index + 1);
        self.text_boxes.get(index).cloned().unwrap_or_default()
    }
}

/// Scan `word/document.xml` for every `wps:wsp` text box drawing, in document
/// order, retaining its extent, frame styles, and horizontal/vertical position metadata.
///
/// The shared [`ShapeScanState`] reads `wp:extent`, `a:ln`, `a:solidFill` and
/// `wps:bodyPr`; this scan also preserves `wp:positionH` and `wp:positionV`
/// alignment/reference metadata.
fn scan_drawing_text_boxes(xml: &str, theme: &ShapeTheme) -> Vec<DrawingTextBoxInfo> {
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
                    horizontal_align = drawing_alignment(&value);
                }
            }
            Ok(quick_xml::events::Event::Text(ref text)) if in_vertical_align => {
                if let Ok(value) = text.xml_content(OOXML_XML_VERSION) {
                    vertical_position_align = drawing_vertical_alignment(&value);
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
                        && let Some(builder) = builder.take()
                        && builder.is_text_box()
                    {
                        result.push(text_box_info(
                            &builder,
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

fn drawing_alignment(value: &str) -> Option<FrameAlign> {
    match value.trim() {
        "left" | "start" => Some(FrameAlign::Start),
        "center" => Some(FrameAlign::Center),
        "right" | "end" => Some(FrameAlign::End),
        _ => None,
    }
}

fn drawing_vertical_alignment(value: &str) -> Option<FrameAlign> {
    match value.trim() {
        "top" | "start" => Some(FrameAlign::Start),
        "center" => Some(FrameAlign::Center),
        "bottom" | "end" => Some(FrameAlign::End),
        _ => None,
    }
}

fn drawing_position_anchor(element: &BytesStart<'_>) -> FrameAnchor {
    element
        .attributes()
        .flatten()
        .find(|attribute| attribute.key.local_name().as_ref() == b"relativeFrom")
        .map(|attribute| match attribute.value.as_ref() {
            b"page" => FrameAnchor::Page,
            b"margin" => FrameAnchor::Margin,
            _ => FrameAnchor::Text,
        })
        .unwrap_or(FrameAnchor::Text)
}

fn text_box_info(
    builder: &ShapeBuilder,
    horizontal_anchor: FrameAnchor,
    horizontal_align: Option<FrameAlign>,
    vertical_anchor: FrameAnchor,
    vertical_position_align: Option<FrameAlign>,
    theme_line_styles: &[ThemeLineStyle],
) -> DrawingTextBoxInfo {
    let (width_pt, height_pt) = builder.box_size_pt();
    let (stroke, fill) = builder.text_box_frame(theme_line_styles);
    DrawingTextBoxInfo {
        width_pt,
        height_pt,
        stroke,
        fill,
        padding: builder.text_box_insets(theme_line_styles),
        vertical_align: builder.text_box_vertical_align(),
        horizontal_anchor,
        horizontal_align,
        vertical_anchor,
        vertical_position_align,
    }
}
