//! Raw-XML side-channel for floating DrawingML shapes and grouped drawings.
//!
//! docx-rs (the upstream DOCX parser) only models `<w:drawing>` data as either a
//! picture (`Pic`) or a text box (`TextBox`). A DrawingML word-processing shape
//! that carries geometry but no text box — e.g. a `<a:prstGeom prst="rect">`
//! rectangle or a `prst="line"` connector/arrow authored by LibreOffice — parses
//! into a `Drawing` with `data == None`, so its geometry, fill and stroke are
//! lost entirely (issue #176).
//!
//! This module scans the raw `word/document.xml` in document order for those
//! geometry-only shapes, WordprocessingGroup (`wpg`) shape and picture children,
//! and canvas picture offsets. Cursors keep that metadata aligned with the main
//! docx-rs drawing walk.

use crate::parser::xml_util::OOXML_XML_VERSION;
use std::cell::{Cell, RefCell};
use std::collections::{HashMap, HashSet};

use docx_rs::FromXML;
use quick_xml::events::{BytesStart, Event};

use crate::ir::{
    ArrowHead, BorderLineStyle, BorderSide, Color, DrawingDescription, FloatingShape, FrameAnchor,
    GradientFill, ImageCrop, Insets, LineCap, LineJoin, PatternFill, Shape, ShapeKind, Subpath,
    TextBoxVerticalAlign, WrapMode,
};
use crate::parser::drawing_description::read_property;
use crate::parser::drawingml::{
    ParsedColor, SchemeColors, empty_pattern_fill, is_color_element, line_cap, mirror_outline,
    mirrored_angle, parse_color_from_empty, parse_color_from_start, parse_pattern_fill,
    parse_theme_color_scheme,
};
use crate::parser::pptx::custom_geometry::parse_custom_geometry;
use crate::parser::pptx::geometry_guides::ShapeExtent;
use crate::parser::pptx::{self, ThemeLineStyle, drawingml_line_join};
use crate::parser::units::emu_to_pt;

use super::super::inline_picture::lies_on_its_side;
use super::super::parse_docx_shape_gradient;
use super::paragraph_cursor::hides_its_drawings;
use super::picture::source_rectangle;

#[derive(Debug, Clone)]
pub(in super::super) struct WpgShapeInfo {
    pub(in super::super) shape: Option<FloatingShape>,
    pub(in super::super) picture: Option<WpgPicture>,
    pub(in super::super) content: Vec<docx_rs::DocumentChild>,
    pub(in super::super) width: f64,
    pub(in super::super) height: f64,
    pub(in super::super) rotation_deg: Option<f64>,
    pub(in super::super) padding: Insets,
    pub(in super::super) vertical_align: TextBoxVerticalAlign,
    pub(in super::super) clip_text: bool,
    pub(in super::super) text_color: Option<Color>,
    pub(in super::super) offset_x: f64,
    pub(in super::super) offset_y: f64,
    pub(in super::super) wrap_mode: WrapMode,
}

/// The `pic:pic` of a group.
#[derive(Debug, Clone, Default)]
pub(in super::super) struct WpgPicture {
    /// The relationship of its `a:blip`.
    pub(in super::super) image_id: String,
    pub(in super::super) crop: Option<ImageCrop>,
    pub(in super::super) flip_h: bool,
    pub(in super::super) flip_v: bool,
    /// From its own `pic:cNvPr`, the one place for it in a group.
    pub(in super::super) description: DrawingDescription,
}

/// The size that a `wp:inline` states for its group, in points.
#[derive(Debug, Clone, Copy, Default, PartialEq)]
pub(in super::super) struct InlineGroupExtent {
    pub(in super::super) width: f64,
    pub(in super::super) height: f64,
    pub(in super::super) effect: Insets,
}

#[derive(Debug, Clone, Default)]
pub(in super::super) struct WpgDrawingInfo {
    /// Width and height in points from `wp:extent`, or zeros when absent.
    /// Anchored header and footer groups get their size from the story frame,
    /// which keeps the anchor outside this scan.
    pub(in super::super) size_pt: (f64, f64),
    pub(in super::super) children: Vec<WpgShapeInfo>,
    /// `None` for a group in a `wp:anchor`.
    pub(in super::super) inline_extent: Option<InlineGroupExtent>,
}

/// Default stroke width (pt) when a shape's `<a:ln w="0">` requests the
/// renderer's hairline default. Word/LibreOffice treat `w="0"` as "thin but
/// visible"; 0 pt would make the outline disappear.
const DEFAULT_STROKE_WIDTH_PT: f64 = 0.75;

/// EMU per point (914400 EMU/inch ÷ 72 pt/inch).
const EMU_PER_POINT: f64 = 12700.0;

/// `wps:bodyPr` content insets OOXML applies to every side the element leaves
/// out: `lIns`/`rIns` 91440 EMU and `tIns`/`bIns` 45720 EMU. A box with no
/// `wps:bodyPr` at all still seats its text by these.
const DEFAULT_TEXT_BOX_INSET_HORIZONTAL_PT: f64 = 91440.0 / EMU_PER_POINT;
const DEFAULT_TEXT_BOX_INSET_VERTICAL_PT: f64 = 45720.0 / EMU_PER_POINT;

/// What the shapes of a document can refer to in its theme.
#[derive(Default)]
pub(super) struct ShapeTheme {
    colors: HashMap<String, Color>,
    /// Empty: `w:clrSchemeMapping` of `word/settings.xml` is not read, so `bg1` and `tx1`
    /// take their usual slots.
    aliases: HashMap<String, String>,
    pub(super) line_styles: Vec<ThemeLineStyle>,
}

impl ShapeTheme {
    pub(super) fn from_xml(theme_xml: Option<&str>) -> Self {
        theme_xml.map_or_else(Self::default, |xml| Self {
            colors: parse_theme_color_scheme(xml),
            aliases: HashMap::new(),
            line_styles: pptx::parse_theme_line_styles(xml),
        })
    }

    fn scheme(&self) -> SchemeColors<'_> {
        SchemeColors {
            colors: &self.colors,
            aliases: &self.aliases,
        }
    }
}

/// Raw drawing metadata scanned from `word/document.xml`, consumed in document
/// order alongside the docx-rs element walk.
#[derive(Debug, Clone)]
pub(in super::super) struct DrawingShapeContext {
    /// One entry per `w:drawing`, empty for one that is no geometry-only shape or paints
    /// nothing.
    shapes: Vec<Option<FloatingShape>>,
    cursor: Cell<usize>,
    // Each group is consumed once. Move its text boxes without copying their
    // paragraphs, tables and nested content controls.
    wpg_drawings: RefCell<std::vec::IntoIter<Option<WpgDrawingInfo>>>,
    canvas_image_offsets: Vec<Option<(f64, f64)>>,
    canvas_cursor: Cell<usize>,
}

impl DrawingShapeContext {
    pub(in super::super) fn from_xml(xml: Option<&str>) -> Self {
        Self::from_xml_with_theme(xml, None)
    }

    pub(in super::super) fn from_xml_with_theme(
        xml: Option<&str>,
        theme_xml: Option<&str>,
    ) -> Self {
        let theme = ShapeTheme::from_xml(theme_xml);
        Self {
            shapes: xml
                .map(|xml| scan_drawing_shapes_with_theme(xml, &theme))
                .unwrap_or_default(),
            cursor: Cell::new(0),
            wpg_drawings: xml
                .map(|xml| scan_wpg_drawings_with_theme(xml, theme_xml, &theme.line_styles))
                .unwrap_or_default()
                .into_iter()
                .into(),
            canvas_image_offsets: xml.map(scan_canvas_image_offsets).unwrap_or_default(),
            canvas_cursor: Cell::new(0),
        }
    }

    /// Advance once for every docx-rs `Drawing`, returning its shape when it is a
    /// geometry-only one.
    pub(in super::super) fn consume_next(&self) -> Option<FloatingShape> {
        let index: usize = self.cursor.get();
        self.cursor.set(index + 1);
        self.shapes.get(index).cloned().flatten()
    }

    /// Advance once for every docx-rs `Drawing`, returning WPG children only
    /// when the matching raw drawing is a WordprocessingGroup.
    pub(in super::super) fn consume_wpg_drawing(&self) -> Option<WpgDrawingInfo> {
        self.wpg_drawings.borrow_mut().next().flatten()
    }

    /// Return the selected picture's offset inside a WordprocessingCanvas.
    /// The cursor advances for every docx-rs drawing. The scan passes over what never becomes
    /// one, such as the copy in an AlternateContent fallback.
    pub(in super::super) fn consume_canvas_image_offset(&self) -> Option<(f64, f64)> {
        let index: usize = self.canvas_cursor.get();
        self.canvas_cursor.set(index + 1);
        self.canvas_image_offsets.get(index).copied().flatten()
    }
}

/// Which `<wp:positionH>` / `<wp:positionV>` axis the current `<wp:posOffset>`
/// text belongs to.
#[derive(Clone, Copy, PartialEq, Eq)]
enum PositionAxis {
    None,
    Horizontal,
    Vertical,
}

/// Mutable accumulator for a single `<w:drawing>` while scanning.
#[derive(Default)]
pub(super) struct ShapeBuilder {
    /// From the `wp:docPr` of the drawing.
    description: DrawingDescription,
    has_wsp: bool,
    has_wpg: bool,
    text_box_id: Option<u16>,
    preset: Option<String>,
    box_width_pt: Option<f64>,
    box_height_pt: Option<f64>,
    offset_x_pt: f64,
    offset_y_pt: f64,
    flip_h: bool,
    flip_v: bool,
    rotation_deg: Option<f64>,
    fill_color: Option<Color>,
    fill_opacity: Option<f64>,
    fill_none: bool,
    line_color: Option<Color>,
    line_opacity: Option<f64>,
    line_width_pt: Option<f64>,
    line_none: bool,
    /// The shape has a paint for its outline, or a line style of the theme. An `a:ln` that
    /// states neither draws nothing in Word.
    has_line: bool,
    line_cap: Option<LineCap>,
    line_join: Option<LineJoin>,
    line_reference_index: Option<usize>,
    head_arrow: bool,
    tail_arrow: bool,
    custom_subpaths: Vec<Subpath>,
    gradient_fill: Option<GradientFill>,
    pattern_fill: Option<PatternFill>,
    body_inset_left_pt: Option<f64>,
    body_inset_top_pt: Option<f64>,
    body_inset_right_pt: Option<f64>,
    body_inset_bottom_pt: Option<f64>,
    body_anchor: TextBoxVerticalAlign,
    pub(super) clip_text: bool,
}

impl ShapeBuilder {
    fn set_pattern(&mut self, pattern: Option<PatternFill>) {
        // A direct pattern supersedes the solid colour on the style reference,
        // even if its preset could not be decoded.
        self.fill_none = pattern.is_none();
        self.pattern_fill = pattern;
    }

    /// Build a [`FloatingShape`] from the accumulated geometry, or `None` when
    /// this drawing is not a geometry-only shape (it is a picture or a text box,
    /// both handled by docx-rs).
    fn finish(self, theme_line_styles: &[ThemeLineStyle]) -> Option<FloatingShape> {
        self.finish_with_text_box(false, theme_line_styles)
    }

    fn finish_wpg(self, theme_line_styles: &[ThemeLineStyle]) -> Option<FloatingShape> {
        self.finish_with_text_box(true, theme_line_styles)
    }

    fn finish_with_text_box(
        self,
        allow_text_box: bool,
        theme_line_styles: &[ThemeLineStyle],
    ) -> Option<FloatingShape> {
        if !self.has_wsp || self.has_wpg || (self.text_box_id.is_some() && !allow_text_box) {
            return None;
        }

        let width: f64 = self.box_width_pt.unwrap_or(0.0);
        let height: f64 = self.box_height_pt.unwrap_or(0.0);
        let mut kind: ShapeKind = self.resolve_kind(width, height);
        mirror_outline(&mut kind, self.flip_h, self.flip_v);
        let stroke: Option<BorderSide> = self.resolve_stroke(theme_line_styles);

        let mut gradient_fill: Option<GradientFill> = self.gradient_fill;
        if let Some(gradient) = gradient_fill.as_mut() {
            gradient.angle = mirrored_angle(gradient.angle, self.flip_h, self.flip_v);
        }

        let fill: Option<Color> = if self.fill_none || self.pattern_fill.is_some() {
            None
        } else {
            gradient_fill
                .as_ref()
                .and_then(|gradient| gradient.stops.first().map(|stop| stop.color))
                .or(self.fill_color)
        };
        // A shape with neither fill, stroke nor a line geometry would render as
        // nothing — skip it so we stay in sync with the renderer.
        let is_line: bool = matches!(kind, ShapeKind::Line { .. });
        if fill.is_none()
            && gradient_fill.is_none()
            && self.pattern_fill.is_none()
            && stroke.is_none()
            && !is_line
        {
            return None;
        }

        Some(FloatingShape {
            shape: Shape {
                kind,
                fill,
                gradient_fill,
                pattern_fill: self.pattern_fill,
                stroke,
                rotation_deg: self.rotation_deg,
                opacity: self.fill_opacity,
                stroke_opacity: self.line_opacity,
                shadow: None,
                top_bevel: None,
                description: self.description,
            },
            width,
            height,
            horizontal_anchor: FrameAnchor::Text,
            horizontal_align: None,
            vertical_anchor: FrameAnchor::Text,
            vertical_position_align: None,
            offset_x: self.offset_x_pt,
            offset_y: self.offset_y_pt,
            wrap_mode: WrapMode::None,
        })
    }

    fn resolve_kind(&self, width: f64, height: f64) -> ShapeKind {
        if !self.custom_subpaths.is_empty() {
            return ShapeKind::Path {
                subpaths: self.custom_subpaths.clone(),
            };
        }

        match self.preset.as_deref() {
            Some("line") | Some("straightConnector1") => {
                // Endpoints run corner-to-corner of the bounding box; flips swap
                // the diagonal direction (no-op for axis-aligned lines).
                let (x1, x2) = if self.flip_h {
                    (width, 0.0)
                } else {
                    (0.0, width)
                };
                let (y1, y2) = if self.flip_v {
                    (height, 0.0)
                } else {
                    (0.0, height)
                };
                ShapeKind::Line {
                    x1,
                    y1,
                    x2,
                    y2,
                    head_end: arrow(self.head_arrow),
                    tail_end: arrow(self.tail_arrow),
                }
            }
            Some("ellipse") | Some("oval") => ShapeKind::Ellipse,
            Some("roundRect") => ShapeKind::RoundedRectangle {
                radius_fraction: 0.1,
            },
            Some("triangle") => ShapeKind::Polygon {
                vertices: vec![(0.5, 0.0), (1.0, 1.0), (0.0, 1.0)],
            },
            Some("diamond") => ShapeKind::Polygon {
                vertices: vec![(0.5, 0.0), (1.0, 0.5), (0.5, 1.0), (0.0, 0.5)],
            },
            // "rect" and any unsupported preset fall back to a rectangle so the
            // shape's area, fill and outline are still conveyed.
            _ => ShapeKind::Rectangle,
        }
    }

    /// Whether this drawing is a `wps:wsp` text box rather than a picture,
    /// a group, or a geometry-only shape.
    pub(super) fn is_text_box(&self) -> bool {
        self.has_wsp && self.text_box_id.is_some() && !self.has_wpg
    }

    pub(super) fn preserve_linked_story(&mut self, links: &HashSet<u16>) {
        if self.text_box_id.is_some_and(|id| links.contains(&id)) {
            self.clip_text = false;
        }
    }

    pub(super) fn box_size_pt(&self) -> (Option<f64>, Option<f64>) {
        (self.box_width_pt, self.box_height_pt)
    }

    /// Standalone floating and inline boxes paint their own frame (#1690).
    /// Reuse the shape's outline and resolve the fill to a single colour.
    pub(super) fn text_box_frame(
        &self,
        theme_line_styles: &[ThemeLineStyle],
    ) -> (Option<BorderSide>, Option<Color>) {
        let fill: Option<Color> = if self.fill_none {
            None
        } else {
            // TODO(complex text box paints): this frame stores only a solid
            // colour. Use the pattern field or the first gradient stop.
            self.gradient_fill
                .as_ref()
                .and_then(|gradient| gradient.stops.first())
                .map(|stop| stop.color)
                .or_else(|| self.pattern_fill.as_ref().map(|pattern| pattern.background))
                .or(self.fill_color)
        };
        (self.resolve_stroke(theme_line_styles), fill)
    }

    /// Where the box's text stands when it does not fill the box.
    pub(super) fn text_box_vertical_align(&self) -> TextBoxVerticalAlign {
        self.body_anchor
    }

    /// The distance from the box's edges to its text: the insets of `wps:bodyPr` and
    /// the half of the outline that is drawn inside the box (issue #2314).
    pub(super) fn text_box_insets(&self, theme_line_styles: &[ThemeLineStyle]) -> Insets {
        let outline_pt: f64 = self
            .resolve_stroke(theme_line_styles)
            .map_or(0.0, |stroke| stroke.width / 2.0);
        let horizontal = |inset_pt: Option<f64>| {
            inset_pt.unwrap_or(DEFAULT_TEXT_BOX_INSET_HORIZONTAL_PT) + outline_pt
        };
        let vertical = |inset_pt: Option<f64>| {
            inset_pt.unwrap_or(DEFAULT_TEXT_BOX_INSET_VERTICAL_PT) + outline_pt
        };
        Insets {
            top: vertical(self.body_inset_top_pt),
            right: horizontal(self.body_inset_right_pt),
            bottom: vertical(self.body_inset_bottom_pt),
            left: horizontal(self.body_inset_left_pt),
        }
    }

    /// Read `wps:bodyPr`.
    fn read_body_properties(&mut self, element: &BytesStart<'_>) {
        self.body_inset_left_pt = emu_attr_to_pt(element, b"lIns");
        self.body_inset_top_pt = emu_attr_to_pt(element, b"tIns");
        self.body_inset_right_pt = emu_attr_to_pt(element, b"rIns");
        self.body_inset_bottom_pt = emu_attr_to_pt(element, b"bIns");
        self.body_anchor = match attribute_value(element, b"anchor").as_deref() {
            Some("ctr") => TextBoxVerticalAlign::Center,
            Some("b") => TextBoxVerticalAlign::Bottom,
            _ => TextBoxVerticalAlign::Top,
        };
    }

    fn read_text_body(&mut self, element: &BytesStart<'_>, reader: &mut quick_xml::Reader<&[u8]>) {
        self.read_body_properties(element);
        self.clip_text = read_fixed_text_box(reader);
    }

    /// Give the outline a colour. The first one wins: that of the shape comes before that of
    /// its style.
    fn paint_line(&mut self, color: Color, alpha: Option<f64>) {
        self.has_line = true;
        if self.line_color.is_none() {
            self.line_color = Some(color);
            self.line_opacity = alpha;
        }
    }

    fn resolve_stroke(&self, theme_line_styles: &[ThemeLineStyle]) -> Option<BorderSide> {
        if self.line_none || !self.has_line {
            return None;
        }
        let theme_style: Option<&ThemeLineStyle> = self.line_reference_index.and_then(|index| {
            index
                .checked_sub(1)
                .and_then(|index| theme_line_styles.get(index))
        });
        let width: f64 = self
            .line_width_pt
            .or_else(|| theme_style.map(|style| emu_to_pt(style.width_emu)))
            .filter(|width| *width > 0.0)
            .unwrap_or(DEFAULT_STROKE_WIDTH_PT);
        Some(BorderSide {
            width,
            color: self.line_color.unwrap_or(Color { r: 0, g: 0, b: 0 }),
            style: BorderLineStyle::Solid,
            join: self
                .line_join
                .or_else(|| theme_style.and_then(|style| style.join))
                .unwrap_or(LineJoin::Round),
            cap: self
                .line_cap
                .or_else(|| theme_style.and_then(|style| style.cap))
                .unwrap_or(LineCap::Flat),
        })
    }
}

fn arrow(present: bool) -> ArrowHead {
    if present {
        ArrowHead::Triangle
    } else {
        ArrowHead::None
    }
}

fn attribute_value(element: &BytesStart<'_>, name: &[u8]) -> Option<String> {
    element.attributes().flatten().find_map(|attribute| {
        (attribute.key.local_name().as_ref() == name)
            .then(|| String::from_utf8_lossy(attribute.value.as_ref()).into_owned())
    })
}

fn emu_attr_to_pt(element: &BytesStart<'_>, name: &[u8]) -> Option<f64> {
    attribute_value(element, name)
        .and_then(|value| value.parse::<i64>().ok())
        .map(emu_to_pt)
}

fn bool_attr(element: &BytesStart<'_>, name: &[u8]) -> bool {
    matches!(
        attribute_value(element, name).as_deref(),
        Some("1") | Some("true")
    )
}

fn rotation_attr_degrees(element: &BytesStart<'_>) -> Option<f64> {
    attribute_value(element, b"rot")
        .and_then(|value| value.parse::<f64>().ok())
        .map(|raw| (raw / 60_000.0).rem_euclid(360.0))
        .filter(|degrees| degrees.abs() > f64::EPSILON)
}

/// The shapes of [`scan_drawing_shapes_with_theme`] without a theme.
#[cfg(test)]
fn scan_drawing_shapes(xml: &str) -> Vec<FloatingShape> {
    scan_drawing_shapes_with_theme(xml, &ShapeTheme::default())
        .into_iter()
        .flatten()
        .collect()
}

/// One open `w:drawing` of [`scan_drawing_shapes_with_theme`].
struct OpenDrawing {
    /// Its place among the drawings of the document.
    index: usize,
    builder: ShapeBuilder,
    state: ShapeScanState,
    axis: PositionAxis,
    in_position_offset: bool,
}

/// Whether an element holds the offset in points of a position in percent, which stands in
/// `mc:AlternateContent` before the content of a drawing.
fn is_position_fallback(element: &BytesStart<'_>, is_before_content: bool) -> bool {
    is_before_content && element.local_name().as_ref() == b"Fallback"
}

/// Scan `word/document.xml` for geometry-only `wps:wsp` drawings, with one entry per
/// `w:drawing` in document order, also for the pictures, charts and text boxes.
fn scan_drawing_shapes_with_theme(xml: &str, theme: &ShapeTheme) -> Vec<Option<FloatingShape>> {
    let mut reader = quick_xml::Reader::from_str(xml);
    let mut buffer: Vec<u8> = Vec::new();
    let mut result: Vec<Option<FloatingShape>> = Vec::new();
    // A text box can hold drawings of its own.
    let mut drawings: Vec<OpenDrawing> = Vec::new();

    loop {
        let event = reader.read_event_into(&mut buffer);
        if let Ok(Event::Start(element) | Event::Empty(element)) = &event
            && matches!(element.local_name().as_ref(), b"docPr" | b"decorative")
            && let Some(drawing) = drawings.last_mut()
        {
            read_property(&mut drawing.builder.description, element);
        }
        match event {
            Ok(Event::Start(ref element))
                if is_position_fallback(
                    element,
                    drawings
                        .last()
                        .is_some_and(|drawing| !drawing.builder.has_wsp),
                ) => {}
            Ok(Event::Start(ref element)) if hides_its_drawings(element) => {
                if reader
                    .read_to_end_into(element.name(), &mut Vec::new())
                    .is_err()
                {
                    break;
                }
            }
            Ok(Event::Start(ref element)) if element.local_name().as_ref() == b"drawing" => {
                drawings.push(OpenDrawing {
                    index: result.len(),
                    builder: ShapeBuilder::default(),
                    state: ShapeScanState::default(),
                    axis: PositionAxis::None,
                    in_position_offset: false,
                });
                result.push(None);
            }
            Ok(Event::Start(ref element)) => {
                if let Some(drawing) = drawings.last_mut() {
                    match element.local_name().as_ref() {
                        b"positionH" => drawing.axis = PositionAxis::Horizontal,
                        b"positionV" => drawing.axis = PositionAxis::Vertical,
                        b"posOffset" => drawing.in_position_offset = true,
                        _ => drawing.state.start(
                            Some(&mut drawing.builder),
                            element,
                            &mut reader,
                            theme,
                        ),
                    }
                }
            }
            Ok(Event::Empty(ref element)) => {
                if let Some(drawing) = drawings.last_mut() {
                    drawing
                        .state
                        .empty(Some(&mut drawing.builder), element, theme);
                }
            }
            Ok(Event::Text(ref text)) => {
                if let Some(drawing) = drawings.last_mut()
                    && drawing.in_position_offset
                    && let Ok(raw) = text.xml_content(OOXML_XML_VERSION)
                    && let Ok(emu) = raw.trim().parse::<i64>()
                {
                    let pt: f64 = (emu as f64) / EMU_PER_POINT;
                    match drawing.axis {
                        PositionAxis::Horizontal => drawing.builder.offset_x_pt = pt,
                        PositionAxis::Vertical => drawing.builder.offset_y_pt = pt,
                        PositionAxis::None => {}
                    }
                }
            }
            Ok(Event::End(ref element)) if element.local_name().as_ref() == b"drawing" => {
                if let Some(drawing) = drawings.pop() {
                    result[drawing.index] = drawing.builder.finish(&theme.line_styles);
                }
            }
            Ok(Event::End(ref element)) => {
                if let Some(drawing) = drawings.last_mut() {
                    match element.local_name().as_ref() {
                        b"posOffset" => drawing.in_position_offset = false,
                        b"positionH" | b"positionV" => drawing.axis = PositionAxis::None,
                        other => drawing.state.end(other),
                    }
                }
            }
            Ok(Event::Eof) | Err(_) => break,
            _ => {}
        }
        buffer.clear();
    }

    result
}

/// The `<a:ln>` / `<wps:spPr>` nesting a `wps:wsp` scan has to track to tell a
/// line colour from a fill colour.
///
/// Two scanners walk `word/document.xml` for `wps:wsp` drawings: this module's
/// geometry-only one and the text box one in `docx_context_drawing.rs`. Sharing
/// the state and the dispatch keeps one reading of the OOXML rather than letting
/// the two drift apart (issue #1690).
#[derive(Default)]
pub(super) struct ShapeScanState {
    sppr_depth: usize,
    line_depth: usize,
    /// The `a:lnRef` or `a:fillRef` of the shape's `wps:style` that is open.
    reference: Option<StyleReference>,
}

/// What a reference to the styles of the theme gives a shape.
#[derive(Clone, Copy, PartialEq, Eq)]
enum StyleReference {
    Line,
    Fill,
}

impl ShapeScanState {
    /// Feed a start element to the builder, tracking `spPr`/`ln` nesting. A colour, a
    /// gradient, pattern or custom geometry is read from `reader` up to its end.
    pub(super) fn start(
        &mut self,
        builder: Option<&mut ShapeBuilder>,
        element: &BytesStart<'_>,
        reader: &mut quick_xml::Reader<&[u8]>,
        theme: &ShapeTheme,
    ) {
        match element.local_name().as_ref() {
            name if is_color_element(name) && self.takes_colors() => {
                let parsed: ParsedColor = parse_color_from_start(reader, element, &theme.scheme());
                self.paint(builder, parsed);
            }
            b"gradFill" if self.sppr_depth > 0 && self.line_depth == 0 => {
                let gradient = parse_docx_shape_gradient(reader, &theme.colors);
                if let Some(builder) = builder {
                    builder.gradient_fill = gradient;
                }
            }
            b"pattFill" if self.sppr_depth > 0 && self.line_depth == 0 => {
                let pattern = parse_pattern_fill(reader, element, &theme.scheme());
                if let Some(builder) = builder {
                    builder.set_pattern(pattern);
                }
            }
            b"custGeom" if self.sppr_depth > 0 => {
                let (width, height) = builder
                    .as_ref()
                    .map(|builder| builder.box_size_pt())
                    .unwrap_or_default();
                let extent =
                    ShapeExtent::new(width.unwrap_or_default(), height.unwrap_or_default());
                let subpaths: Vec<Subpath> = parse_custom_geometry(reader, extent);
                if let Some(builder) = builder {
                    builder.custom_subpaths = subpaths;
                }
            }
            // The colours in here are those of shadows and bevels, and of paints that are
            // turned off.
            b"effectLst" | b"effectDag" | b"scene3d" | b"sp3d" | b"extLst"
                if self.sppr_depth > 0 =>
            {
                let _ = reader.read_to_end(element.name());
            }
            b"fillRef" if builder.is_some() => {
                self.reference = style_index(element).map(|_| StyleReference::Fill);
            }
            b"spPr" if builder.is_some() => self.sppr_depth += 1,
            b"bodyPr" => {
                if let Some(builder) = builder {
                    builder.read_text_body(element, reader);
                }
            }
            b"ln" if builder.is_some() => {
                self.line_depth += 1;
                if let Some(builder) = builder {
                    builder.line_width_pt = emu_attr_to_pt(element, b"w").or(builder.line_width_pt);
                    builder.line_cap = line_cap(element).or(builder.line_cap);
                }
            }
            b"lnRef" if builder.is_some() => {
                if let Some(index) = style_index(element)
                    && let Some(builder) = builder
                {
                    self.reference = Some(StyleReference::Line);
                    builder.line_reference_index = Some(index);
                }
            }
            other => {
                handle_geometry_element(builder, other, element, self.sppr_depth, self.line_depth)
            }
        }
    }

    /// Whether a colour that starts here paints the shape.
    fn takes_colors(&self) -> bool {
        self.sppr_depth > 0 || self.reference.is_some()
    }

    /// Give the shape a colour. Its own paints come before those of its style, and win.
    ///
    /// TODO(fill styles of the theme): a reference to one that is a gradient paints the plain
    /// colour.
    ///
    /// A reference to a line style draws an outline only with a colour that is known.
    fn paint(&self, builder: Option<&mut ShapeBuilder>, parsed: ParsedColor) {
        let (Some(builder), Some(color)) = (builder, parsed.color) else {
            return;
        };
        if self.line_depth > 0 || self.reference == Some(StyleReference::Line) {
            builder.paint_line(color, parsed.alpha);
        } else if builder.fill_color.is_none() && builder.pattern_fill.is_none() {
            builder.fill_color = Some(color);
            builder.fill_opacity = parsed.alpha;
        }
    }

    /// Feed an empty element to the builder.
    pub(super) fn empty(
        &mut self,
        builder: Option<&mut ShapeBuilder>,
        element: &BytesStart<'_>,
        theme: &ShapeTheme,
    ) {
        if is_color_element(element.local_name().as_ref()) {
            if self.takes_colors() {
                self.paint(builder, parse_color_from_empty(element, &theme.scheme()));
            }
            return;
        }
        if element.local_name().as_ref() == b"ln" {
            if let Some(builder) = builder {
                builder.line_width_pt = emu_attr_to_pt(element, b"w").or(builder.line_width_pt);
                builder.line_cap = line_cap(element).or(builder.line_cap);
            }
            return;
        }
        if element.local_name().as_ref() == b"lnRef" {
            if let Some(index) = style_index(element)
                && let Some(builder) = builder
            {
                builder.line_reference_index = Some(index);
            }
            return;
        }
        handle_geometry_element(
            builder,
            element.local_name().as_ref(),
            element,
            self.sppr_depth,
            self.line_depth,
        );
    }

    /// Close the `spPr`/`ln` nesting for an end element.
    pub(super) fn end(&mut self, local_name: &[u8]) {
        match local_name {
            b"spPr" if self.sppr_depth > 0 => self.sppr_depth -= 1,
            b"ln" if self.line_depth > 0 => self.line_depth -= 1,
            b"lnRef" | b"fillRef" => self.reference = None,
            _ => {}
        }
    }

    /// Reset at the start of a new top-level `<w:drawing>`.
    pub(super) fn reset(&mut self) {
        *self = Self::default();
    }
}

/// The story ID of `wps:txbx` defaults to zero (MS-ODRAWXML CT_TextboxInfo).
pub(in super::super) fn text_box_id(element: &BytesStart<'_>) -> u16 {
    attribute_value(element, b"id")
        .and_then(|id| id.parse().ok())
        .unwrap_or_default()
}

/// The first shape of a linked story holds even the text of later boxes.
/// TODO(#2970): flow the story between its boxes before clipping its last one.
pub(in super::super) fn linked_text_box_ids(xml: &str) -> HashSet<u16> {
    let mut ids = HashSet::new();
    if !xml.contains("linkedTxbx") {
        return ids;
    }
    let mut reader = quick_xml::Reader::from_str(xml);
    loop {
        match reader.read_event() {
            Ok(Event::Start(element)) if hides_its_drawings(&element) => {
                if reader.read_to_end(element.name()).is_err() {
                    break;
                }
            }
            Ok(Event::Start(element) | Event::Empty(element))
                if element.local_name().as_ref() == b"linkedTxbx" =>
            {
                ids.insert(text_box_id(&element));
            }
            Ok(Event::Eof) | Err(_) => break,
            _ => {}
        }
    }
    ids
}

/// Consume an open `wps:bodyPr`. Only a direct `a:noAutofit` makes this
/// box explicitly fixed. An extension can carry its own fitting settings.
pub(in super::super) fn read_fixed_text_box(reader: &mut quick_xml::Reader<&[u8]>) -> bool {
    let mut fixed = false;
    loop {
        match reader.read_event() {
            Ok(Event::Empty(child)) => fixed |= child.local_name().as_ref() == b"noAutofit",
            Ok(Event::Start(child)) => {
                fixed |= child.local_name().as_ref() == b"noAutofit";
                if reader.read_to_end(child.name()).is_err() {
                    return false;
                }
            }
            Ok(Event::End(_)) => return fixed,
            Ok(Event::Eof) | Err(_) => return false,
            _ => {}
        }
    }
}

/// The `idx` of an `a:lnRef` or `a:fillRef`. Zero names no style.
fn style_index(element: &BytesStart<'_>) -> Option<usize> {
    attribute_value(element, b"idx")
        .and_then(|value| value.parse::<usize>().ok())
        .filter(|index| *index > 0)
}

/// Apply a geometry/fill/stroke element (`wsp`, `txbx`, `extent`, `prstGeom`,
/// `xfrm`, `noFill`, `blipFill`, `tailEnd`, `headEnd`) to the current builder.
pub(super) fn handle_geometry_element(
    builder: Option<&mut ShapeBuilder>,
    local_name: &[u8],
    element: &BytesStart<'_>,
    sppr_depth: usize,
    line_depth: usize,
) {
    let Some(builder) = builder else {
        return;
    };

    match local_name {
        b"wsp" => builder.has_wsp = true,
        b"wgp" => builder.has_wpg = true,
        b"txbx" => builder.text_box_id = Some(text_box_id(element)),
        // The anchor extent gives the on-page bounding box.
        b"extent" => {
            if let Some(width) = emu_attr_to_pt(element, b"cx") {
                builder.box_width_pt = Some(width);
            }
            if let Some(height) = emu_attr_to_pt(element, b"cy") {
                builder.box_height_pt = Some(height);
            }
        }
        b"prstGeom" => {
            if let Some(preset) = attribute_value(element, b"prst") {
                builder.preset = Some(preset);
            }
        }
        b"xfrm" => {
            builder.flip_h = bool_attr(element, b"flipH");
            builder.flip_v = bool_attr(element, b"flipV");
            builder.rotation_deg = rotation_attr_degrees(element);
        }
        b"noFill" if sppr_depth > 0 => {
            if line_depth > 0 {
                builder.line_none = true;
            } else {
                builder.fill_none = true;
            }
        }
        // TODO(picture fills and fills of the group): they are not painted. They still keep the
        // fill of the style out.
        b"blipFill" | b"grpFill" if sppr_depth > 0 && line_depth == 0 => builder.fill_none = true,
        b"pattFill" if sppr_depth > 0 && line_depth == 0 => {
            builder.set_pattern(empty_pattern_fill(element));
        }
        // A geometry-only shape has no text to inset, but the same `wps:wsp`
        // element states where a text box's paragraphs start (#1690).
        b"bodyPr" => builder.read_body_properties(element),
        b"solidFill" | b"gradFill" | b"pattFill" if line_depth > 0 => builder.has_line = true,
        b"tailEnd" if line_depth > 0 => builder.tail_arrow = arrow_type_present(element),
        b"headEnd" if line_depth > 0 => builder.head_arrow = arrow_type_present(element),
        name if line_depth > 0 => {
            builder.line_join = drawingml_line_join(name).or(builder.line_join);
        }
        _ => {}
    }
}

/// Whether an `a:headEnd` or `a:tailEnd` draws an arrow. Without a type it is a plain end
/// (ECMA-376, `ST_LineEndType`).
fn arrow_type_present(element: &BytesStart<'_>) -> bool {
    attribute_value(element, b"type").is_some_and(|kind| kind != "none")
}

#[derive(Default)]
struct CanvasDrawingBuilder {
    record_index: usize,
    is_canvas: bool,
    picture_depth: usize,
    shape_properties_depth: usize,
    transform_depth: usize,
    offset: Option<(f64, f64)>,
}

fn scan_canvas_image_offsets(xml: &str) -> Vec<Option<(f64, f64)>> {
    let mut reader = quick_xml::Reader::from_str(xml);
    let mut buffer: Vec<u8> = Vec::new();
    let mut records: Vec<Option<(f64, f64)>> = Vec::new();
    let mut drawings: Vec<CanvasDrawingBuilder> = Vec::new();

    loop {
        match reader.read_event_into(&mut buffer) {
            Ok(Event::Start(ref element)) if hides_its_drawings(element) => {
                if reader
                    .read_to_end_into(element.name(), &mut Vec::new())
                    .is_err()
                {
                    break;
                }
            }
            Ok(Event::Start(ref element)) if element.local_name().as_ref() == b"drawing" => {
                let record_index: usize = records.len();
                records.push(None);
                drawings.push(CanvasDrawingBuilder {
                    record_index,
                    ..CanvasDrawingBuilder::default()
                });
            }
            Ok(Event::Start(ref element)) => {
                if let Some(drawing) = drawings.last_mut() {
                    handle_canvas_start(drawing, element);
                }
            }
            Ok(Event::Empty(ref element)) => {
                if let Some(drawing) = drawings.last_mut() {
                    handle_canvas_element(drawing, element);
                }
            }
            Ok(Event::End(ref element)) if element.local_name().as_ref() == b"drawing" => {
                if let Some(drawing) = drawings.pop() {
                    records[drawing.record_index] = drawing.offset;
                }
            }
            Ok(Event::End(ref element)) => {
                if let Some(drawing) = drawings.last_mut() {
                    handle_canvas_end(drawing, element.local_name().as_ref());
                }
            }
            Ok(Event::Eof) => break,
            Err(_) => break,
            _ => {}
        }
        buffer.clear();
    }

    records
}

fn handle_canvas_start(drawing: &mut CanvasDrawingBuilder, element: &BytesStart<'_>) {
    match element.local_name().as_ref() {
        b"graphicData"
            if attribute_value(element, b"uri")
                .is_some_and(|uri| uri.ends_with("/wordprocessingCanvas")) =>
        {
            drawing.is_canvas = true;
        }
        b"pic" if drawing.is_canvas => drawing.picture_depth += 1,
        b"spPr" if drawing.picture_depth > 0 => drawing.shape_properties_depth += 1,
        b"xfrm" if drawing.shape_properties_depth > 0 => drawing.transform_depth += 1,
        _ => handle_canvas_element(drawing, element),
    }
}

fn handle_canvas_element(drawing: &mut CanvasDrawingBuilder, element: &BytesStart<'_>) {
    if drawing.transform_depth == 0 || element.local_name().as_ref() != b"off" {
        return;
    }
    let Some(x) = numeric_attr(element, b"x") else {
        return;
    };
    let Some(y) = numeric_attr(element, b"y") else {
        return;
    };
    drawing.offset = Some((x / EMU_PER_POINT, y / EMU_PER_POINT));
}

fn handle_canvas_end(drawing: &mut CanvasDrawingBuilder, local_name: &[u8]) {
    match local_name {
        b"xfrm" if drawing.transform_depth > 0 => drawing.transform_depth -= 1,
        b"spPr" if drawing.shape_properties_depth > 0 => drawing.shape_properties_depth -= 1,
        b"pic" if drawing.picture_depth > 0 => drawing.picture_depth -= 1,
        _ => {}
    }
}

#[derive(Debug, Clone, Copy)]
struct AffineTransform {
    scale_x: f64,
    scale_y: f64,
    translate_x: f64,
    translate_y: f64,
}

impl Default for AffineTransform {
    fn default() -> Self {
        Self {
            scale_x: 1.0,
            scale_y: 1.0,
            translate_x: 0.0,
            translate_y: 0.0,
        }
    }
}

impl AffineTransform {
    fn compose(self, child: Self) -> Self {
        Self {
            scale_x: self.scale_x * child.scale_x,
            scale_y: self.scale_y * child.scale_y,
            translate_x: self.translate_x + child.translate_x * self.scale_x,
            translate_y: self.translate_y + child.translate_y * self.scale_y,
        }
    }

    fn point(self, x: f64, y: f64) -> (f64, f64) {
        (
            self.translate_x + x * self.scale_x,
            self.translate_y + y * self.scale_y,
        )
    }
}

#[derive(Default)]
struct GroupTransformBuilder {
    offset_x: f64,
    offset_y: f64,
    extent_x: f64,
    extent_y: f64,
    child_offset_x: f64,
    child_offset_y: f64,
    child_extent_x: f64,
    child_extent_y: f64,
}

impl GroupTransformBuilder {
    fn finish(&self) -> AffineTransform {
        let scale_x: f64 = if self.child_extent_x.abs() > f64::EPSILON {
            self.extent_x / self.child_extent_x
        } else {
            1.0
        };
        let scale_y: f64 = if self.child_extent_y.abs() > f64::EPSILON {
            self.extent_y / self.child_extent_y
        } else {
            1.0
        };
        AffineTransform {
            scale_x,
            scale_y,
            translate_x: self.offset_x - self.child_offset_x * scale_x,
            translate_y: self.offset_y - self.child_offset_y * scale_y,
        }
    }
}

#[derive(Default)]
struct WpgChildBuilder {
    shape: ShapeBuilder,
    picture: Option<WpgPicture>,
    parent_transform: AffineTransform,
    offset_x: f64,
    offset_y: f64,
    extent_x: f64,
    extent_y: f64,
    content: Vec<docx_rs::DocumentChild>,
    text_color: Option<Color>,
    shape_properties_depth: usize,
    shape_transform_depth: usize,
    line_depth: usize,
    fill_reference_depth: usize,
    line_reference_depth: usize,
    font_reference_depth: usize,
}

struct WpgDrawingBuilder {
    record_index: usize,
    is_wpg: bool,
    size_pt: (f64, f64),
    anchor_offset_x: f64,
    anchor_offset_y: f64,
    position_axis: PositionAxis,
    in_position_offset: bool,
    wrap_mode: WrapMode,
    group_transforms: Vec<AffineTransform>,
    group_transform_builder: Option<GroupTransformBuilder>,
    group_properties_depth: usize,
    group_transform_depth: usize,
    child: Option<WpgChildBuilder>,
    children: Vec<WpgShapeInfo>,
    inline_extent: Option<InlineGroupExtent>,
}

impl WpgDrawingBuilder {
    fn new(record_index: usize) -> Self {
        Self {
            record_index,
            is_wpg: false,
            size_pt: (0.0, 0.0),
            anchor_offset_x: 0.0,
            anchor_offset_y: 0.0,
            position_axis: PositionAxis::None,
            in_position_offset: false,
            wrap_mode: WrapMode::None,
            group_transforms: Vec::new(),
            group_transform_builder: None,
            group_properties_depth: 0,
            group_transform_depth: 0,
            child: None,
            children: Vec::new(),
            inline_extent: None,
        }
    }

    fn start_child(&mut self, child: WpgChildBuilder, theme_line_styles: &[ThemeLineStyle]) {
        self.finish_child(theme_line_styles);
        self.child = Some(WpgChildBuilder {
            parent_transform: self.group_transforms.last().copied().unwrap_or_default(),
            ..child
        });
    }

    /// Keep a picture at its place in the group. Word maps the picture's centre as every
    /// other point, but stretches a picture that lies on its side along its own turned
    /// sides (measured in Word for Mac 16.118, issue #3037). It draws no picture that has
    /// no size of its own.
    ///
    /// TODO(turned and mirrored groups): `a:xfrm/@rot`, `@flipH` and `@flipV` of the group
    /// itself reach neither its pictures nor its shapes.
    fn finish_picture(&mut self, child: WpgChildBuilder, picture: WpgPicture) {
        if child.extent_x <= 0.0 || child.extent_y <= 0.0 {
            return;
        }
        let rotation_deg: Option<f64> = child.shape.rotation_deg;
        let transform: AffineTransform = child.parent_transform;
        let (mut scale_x, mut scale_y) = (transform.scale_x.abs(), transform.scale_y.abs());
        if rotation_deg.is_some_and(lies_on_its_side) {
            std::mem::swap(&mut scale_x, &mut scale_y);
        }
        let width: f64 = child.extent_x * scale_x / EMU_PER_POINT;
        let height: f64 = child.extent_y * scale_y / EMU_PER_POINT;
        let (centre_x, centre_y) = transform.point(
            child.offset_x + child.extent_x / 2.0,
            child.offset_y + child.extent_y / 2.0,
        );
        self.children.push(WpgShapeInfo {
            shape: None,
            picture: Some(WpgPicture {
                flip_h: child.shape.flip_h,
                flip_v: child.shape.flip_v,
                ..picture
            }),
            content: Vec::new(),
            width,
            height,
            rotation_deg,
            padding: Insets::default(),
            vertical_align: TextBoxVerticalAlign::Top,
            clip_text: false,
            text_color: None,
            offset_x: self.anchor_offset_x + centre_x / EMU_PER_POINT - width / 2.0,
            offset_y: self.anchor_offset_y + centre_y / EMU_PER_POINT - height / 2.0,
            wrap_mode: WrapMode::None,
        });
    }

    fn finish_child(&mut self, theme_line_styles: &[ThemeLineStyle]) {
        let Some(mut child) = self.child.take() else {
            return;
        };
        if let Some(picture) = child.picture.take() {
            self.finish_picture(child, picture);
            return;
        }
        let rotation_deg: Option<f64> = child.shape.rotation_deg;
        let (local_x, local_y) = child.parent_transform.point(child.offset_x, child.offset_y);
        let width_emu: f64 = child.extent_x * child.parent_transform.scale_x.abs();
        let height_emu: f64 = child.extent_y * child.parent_transform.scale_y.abs();
        let width: f64 = width_emu / EMU_PER_POINT;
        let height: f64 = height_emu / EMU_PER_POINT;
        let offset_x: f64 = self.anchor_offset_x + local_x / EMU_PER_POINT;
        let offset_y: f64 = self.anchor_offset_y + local_y / EMU_PER_POINT;

        child.shape.box_width_pt = Some(width);
        child.shape.box_height_pt = Some(height);
        child.shape.offset_x_pt = offset_x;
        child.shape.offset_y_pt = offset_y;
        let insets: Insets = child.shape.text_box_insets(theme_line_styles);
        let vertical_align: TextBoxVerticalAlign = child.shape.text_box_vertical_align();
        let clip_text = child.shape.clip_text;
        let shape: Option<FloatingShape> = child.shape.finish_wpg(theme_line_styles);
        let padding: Insets = shape.as_ref().map_or(insets, |shape| {
            shape_text_padding(&shape.shape.kind, width, height, insets)
        });

        if shape.is_some() || !child.content.is_empty() {
            self.children.push(WpgShapeInfo {
                shape,
                picture: None,
                content: child.content,
                width,
                height,
                rotation_deg,
                padding,
                vertical_align,
                clip_text,
                text_color: child.text_color,
                offset_x,
                offset_y,
                wrap_mode: self.wrap_mode,
            });
        }
    }
}

fn shape_text_padding(kind: &ShapeKind, width: f64, height: f64, body: Insets) -> Insets {
    let (horizontal_fraction, top_fraction, bottom_fraction): (f64, f64, f64) = match kind {
        ShapeKind::Ellipse => {
            let circle_inset: f64 = (1.0 - std::f64::consts::FRAC_1_SQRT_2) / 2.0;
            (circle_inset, circle_inset, circle_inset)
        }
        ShapeKind::Polygon { vertices }
            if vertices.as_slice() == [(0.5, 0.0), (1.0, 1.0), (0.0, 1.0)] =>
        {
            (0.25, 0.5, 0.0)
        }
        ShapeKind::Polygon { vertices }
            if vertices.as_slice() == [(0.5, 0.0), (1.0, 0.5), (0.5, 1.0), (0.0, 0.5)] =>
        {
            (0.25, 0.25, 0.25)
        }
        _ => (0.0, 0.0, 0.0),
    };

    Insets {
        left: body.left + width * horizontal_fraction,
        right: body.right + width * horizontal_fraction,
        top: body.top + height * top_fraction,
        bottom: body.bottom + height * bottom_fraction,
    }
}

fn numeric_attr(element: &BytesStart<'_>, name: &[u8]) -> Option<f64> {
    attribute_value(element, name).and_then(|value| value.parse::<f64>().ok())
}

#[cfg(test)]
fn scan_wpg_drawings(xml: &str, theme_xml: Option<&str>) -> Vec<Option<WpgDrawingInfo>> {
    scan_wpg_drawings_with_theme(xml, theme_xml, &[])
}

fn scan_wpg_drawings_with_theme(
    xml: &str,
    theme_xml: Option<&str>,
    theme_line_styles: &[ThemeLineStyle],
) -> Vec<Option<WpgDrawingInfo>> {
    let mut text_box_contents = scan_wpg_text_box_contents(xml).into_iter();
    let links = linked_text_box_ids(xml);
    let theme_colors: HashMap<String, Color> =
        parse_theme_color_scheme(theme_xml.unwrap_or_default());
    let theme_aliases: HashMap<String, String> = HashMap::new();
    let scheme = SchemeColors {
        colors: &theme_colors,
        aliases: &theme_aliases,
    };
    let mut reader = quick_xml::Reader::from_str(xml);
    let mut buffer: Vec<u8> = Vec::new();
    let mut records: Vec<Option<WpgDrawingInfo>> = Vec::new();
    let mut drawings: Vec<WpgDrawingBuilder> = Vec::new();

    loop {
        match reader.read_event_into(&mut buffer) {
            Ok(Event::Start(ref element))
                if is_position_fallback(
                    element,
                    drawings.last().is_some_and(|drawing| !drawing.is_wpg),
                ) => {}
            Ok(Event::Start(ref element)) if hides_its_drawings(element) => {
                if reader
                    .read_to_end_into(element.name(), &mut Vec::new())
                    .is_err()
                {
                    break;
                }
            }
            Ok(Event::Start(ref element)) if element.local_name().as_ref() == b"drawing" => {
                let record_index: usize = records.len();
                records.push(None);
                drawings.push(WpgDrawingBuilder::new(record_index));
            }
            Ok(Event::Start(ref element)) => {
                if let Some(drawing) = drawings.last_mut() {
                    let consumed = match element.local_name().as_ref() {
                        // The colours of a shadow or a bevel are not the fill.
                        // Nor are those of a line or a fill that is turned off.
                        b"effectLst" | b"effectDag" | b"scene3d" | b"sp3d" | b"extLst" => {
                            reader.read_to_end(element.name()).is_ok()
                        }
                        b"custGeom" => consume_wpg_custom_geometry(drawing, &mut reader),
                        b"bodyPr" => {
                            if let Some(child) = drawing.child.as_mut() {
                                child.shape.read_text_body(element, &mut reader);
                                child.shape.preserve_linked_story(&links);
                            }
                            true
                        }
                        b"gradFill" | b"pattFill" => {
                            consume_wpg_fill(drawing, &mut reader, element, &scheme)
                        }
                        name if is_color_element(name) => {
                            consume_wpg_color(drawing, &mut reader, element, &scheme)
                        }
                        _ => false,
                    };
                    if !consumed {
                        handle_wpg_start(
                            drawing,
                            element,
                            &mut text_box_contents,
                            theme_line_styles,
                        );
                    }
                }
            }
            Ok(Event::Empty(ref element)) => {
                if let Some(drawing) = drawings.last_mut() {
                    if is_color_element(element.local_name().as_ref()) && wpg_color_context(drawing)
                    {
                        apply_wpg_color(drawing, parse_color_from_empty(element, &scheme));
                    } else {
                        handle_wpg_empty(drawing, element);
                    }
                }
            }
            Ok(Event::Text(ref text)) => {
                if let Some(drawing) = drawings.last_mut()
                    && drawing.in_position_offset
                    && let Ok(raw) = text.xml_content(OOXML_XML_VERSION)
                    && let Ok(emu) = raw.trim().parse::<f64>()
                {
                    match drawing.position_axis {
                        PositionAxis::Horizontal => drawing.anchor_offset_x = emu / EMU_PER_POINT,
                        PositionAxis::Vertical => drawing.anchor_offset_y = emu / EMU_PER_POINT,
                        PositionAxis::None => {}
                    }
                }
            }
            Ok(Event::End(ref element)) if element.local_name().as_ref() == b"drawing" => {
                if let Some(mut drawing) = drawings.pop() {
                    drawing.finish_child(theme_line_styles);
                    if drawing.is_wpg {
                        records[drawing.record_index] = Some(WpgDrawingInfo {
                            size_pt: drawing.size_pt,
                            children: drawing.children,
                            inline_extent: drawing.inline_extent,
                        });
                    }
                }
            }
            Ok(Event::End(ref element)) => {
                if let Some(drawing) = drawings.last_mut() {
                    handle_wpg_end(drawing, element.local_name().as_ref(), theme_line_styles);
                }
            }
            Ok(Event::Eof) => break,
            Err(_) => break,
            _ => {}
        }
        buffer.clear();
    }

    records
}

fn consume_wpg_custom_geometry(
    drawing: &mut WpgDrawingBuilder,
    reader: &mut quick_xml::Reader<&[u8]>,
) -> bool {
    let Some(child) = drawing.child.as_mut() else {
        return false;
    };
    if child.shape_properties_depth == 0 {
        return false;
    }

    let extent = ShapeExtent::new(child.extent_x, child.extent_y);
    let subpaths = parse_custom_geometry(reader, extent);
    if !subpaths.is_empty() {
        child.shape.custom_subpaths = subpaths;
    }
    true
}

fn consume_wpg_fill(
    drawing: &mut WpgDrawingBuilder,
    reader: &mut quick_xml::Reader<&[u8]>,
    element: &BytesStart<'_>,
    scheme: &SchemeColors<'_>,
) -> bool {
    let Some(child) = drawing.child.as_mut() else {
        return false;
    };
    if child.shape_properties_depth == 0 || child.line_depth > 0 {
        return false;
    }

    if element.local_name().as_ref() == b"pattFill" {
        child
            .shape
            .set_pattern(parse_pattern_fill(reader, element, scheme));
    } else {
        child.shape.gradient_fill = parse_docx_shape_gradient(reader, scheme.colors);
    }
    true
}

fn consume_wpg_color(
    drawing: &mut WpgDrawingBuilder,
    reader: &mut quick_xml::Reader<&[u8]>,
    element: &BytesStart<'_>,
    scheme: &SchemeColors<'_>,
) -> bool {
    if !wpg_color_context(drawing) {
        return false;
    }
    let parsed = parse_color_from_start(reader, element, scheme);
    apply_wpg_color(drawing, parsed);
    true
}

fn wpg_color_context(drawing: &WpgDrawingBuilder) -> bool {
    drawing.child.as_ref().is_some_and(|child| {
        child.font_reference_depth > 0
            || child.line_reference_depth > 0
            || child.line_depth > 0
            || child.fill_reference_depth > 0
            || child.shape_properties_depth > 0
    })
}

fn apply_wpg_color(drawing: &mut WpgDrawingBuilder, parsed: ParsedColor) {
    let Some(child) = drawing.child.as_mut() else {
        return;
    };
    let Some(color) = parsed.color else {
        return;
    };

    if child.font_reference_depth > 0 {
        child.text_color = Some(color);
    } else if child.line_reference_depth > 0 || child.line_depth > 0 {
        child.shape.paint_line(color, parsed.alpha);
    } else if (child.fill_reference_depth > 0 || child.shape_properties_depth > 0)
        && child.shape.fill_color.is_none()
        && child.shape.pattern_fill.is_none()
    {
        child.shape.fill_color = Some(color);
        child.shape.fill_opacity = parsed.alpha;
    }
}

fn handle_wpg_start(
    drawing: &mut WpgDrawingBuilder,
    element: &BytesStart<'_>,
    text_box_contents: &mut impl Iterator<Item = Vec<docx_rs::DocumentChild>>,
    theme_line_styles: &[ThemeLineStyle],
) {
    match element.local_name().as_ref() {
        b"inline" => drawing.inline_extent = Some(InlineGroupExtent::default()),
        b"positionH" => drawing.position_axis = PositionAxis::Horizontal,
        b"positionV" => drawing.position_axis = PositionAxis::Vertical,
        b"posOffset" => drawing.in_position_offset = true,
        b"wrapSquare" => drawing.wrap_mode = WrapMode::Square,
        b"wrapTight" => drawing.wrap_mode = WrapMode::Tight,
        b"wrapTopAndBottom" => drawing.wrap_mode = WrapMode::TopAndBottom,
        b"wgp" => {
            drawing.is_wpg = true;
            drawing.group_transforms.push(AffineTransform::default());
        }
        b"grpSp" if drawing.is_wpg => {
            let inherited: AffineTransform =
                drawing.group_transforms.last().copied().unwrap_or_default();
            drawing.group_transforms.push(inherited);
        }
        b"grpSpPr" if drawing.is_wpg => {
            drawing.group_properties_depth += 1;
            drawing.group_transform_builder = Some(GroupTransformBuilder::default());
        }
        b"wsp" if drawing.is_wpg => {
            let mut child = WpgChildBuilder::default();
            child.shape.has_wsp = true;
            drawing.start_child(child, theme_line_styles);
        }
        b"pic" if drawing.is_wpg => {
            let child = WpgChildBuilder {
                picture: Some(WpgPicture::default()),
                ..WpgChildBuilder::default()
            };
            drawing.start_child(child, theme_line_styles);
        }
        b"spPr" if drawing.child.is_some() => {
            if let Some(child) = drawing.child.as_mut() {
                child.shape_properties_depth += 1;
            }
        }
        b"xfrm" if drawing.child.is_some() => {
            if let Some(child) = drawing.child.as_mut()
                && child.shape_properties_depth > 0
            {
                child.shape_transform_depth += 1;
                child.shape.flip_h = bool_attr(element, b"flipH");
                child.shape.flip_v = bool_attr(element, b"flipV");
                child.shape.rotation_deg = rotation_attr_degrees(element);
            }
        }
        b"xfrm" if drawing.group_properties_depth > 0 => {
            drawing.group_transform_depth += 1;
        }
        b"ln" if drawing.child.is_some() => {
            if let Some(child) = drawing.child.as_mut() {
                child.line_depth += 1;
                child.shape.line_width_pt =
                    emu_attr_to_pt(element, b"w").or(child.shape.line_width_pt);
                child.shape.line_cap = line_cap(element).or(child.shape.line_cap);
            }
        }
        b"fillRef" if drawing.child.is_some() => {
            if let Some(child) = drawing.child.as_mut()
                && style_index(element).is_some()
            {
                child.fill_reference_depth += 1;
            }
        }
        b"lnRef" if drawing.child.is_some() => {
            if let Some(child) = drawing.child.as_mut()
                && let Some(index) = style_index(element)
            {
                child.line_reference_depth += 1;
                child.shape.has_line = true;
                child.shape.line_reference_index = Some(index);
            }
        }
        b"fontRef" if drawing.child.is_some() => {
            if let Some(child) = drawing.child.as_mut() {
                child.font_reference_depth += 1;
            }
        }
        b"txbx" if drawing.child.is_some() => {
            if let Some(child) = drawing.child.as_mut() {
                child.shape.text_box_id = Some(text_box_id(element));
                child.content = text_box_contents.next().unwrap_or_default();
            }
        }
        _ => handle_wpg_geometry_element(drawing, element),
    }
}

fn handle_wpg_empty(drawing: &mut WpgDrawingBuilder, element: &BytesStart<'_>) {
    match element.local_name().as_ref() {
        b"bodyPr" => {
            if let Some(child) = drawing.child.as_mut() {
                child.shape.read_body_properties(element);
            }
            return;
        }
        b"ln" => {
            if let Some(child) = drawing.child.as_mut() {
                child.shape.line_width_pt =
                    emu_attr_to_pt(element, b"w").or(child.shape.line_width_pt);
                child.shape.line_cap = line_cap(element).or(child.shape.line_cap);
            }
            return;
        }
        b"lnRef" => {
            if let Some(child) = drawing.child.as_mut()
                && let Some(index) = style_index(element)
            {
                child.shape.has_line = true;
                child.shape.line_reference_index = Some(index);
            }
            return;
        }
        _ => {}
    }
    handle_wpg_geometry_element(drawing, element);
}

fn handle_wpg_geometry_element(drawing: &mut WpgDrawingBuilder, element: &BytesStart<'_>) {
    let element_name = element.local_name();
    let local_name: &[u8] = element_name.as_ref();
    if local_name == b"extent" {
        drawing.size_pt = (
            emu_attr_to_pt(element, b"cx").unwrap_or_default(),
            emu_attr_to_pt(element, b"cy").unwrap_or_default(),
        );
    }
    if let Some(inline) = drawing.inline_extent.as_mut() {
        let length = |name: &[u8]| numeric_attr(element, name).unwrap_or_default() / EMU_PER_POINT;
        match local_name {
            b"extent" => (inline.width, inline.height) = (length(b"cx"), length(b"cy")),
            b"effectExtent" => {
                inline.effect = Insets {
                    left: length(b"l").max(0.0),
                    top: length(b"t").max(0.0),
                    right: length(b"r").max(0.0),
                    bottom: length(b"b").max(0.0),
                };
            }
            _ => {}
        }
    }
    if drawing.group_transform_depth > 0 {
        if let Some(group) = drawing.group_transform_builder.as_mut() {
            match local_name {
                b"off" => {
                    group.offset_x = numeric_attr(element, b"x").unwrap_or_default();
                    group.offset_y = numeric_attr(element, b"y").unwrap_or_default();
                }
                b"ext" => {
                    group.extent_x = numeric_attr(element, b"cx").unwrap_or_default();
                    group.extent_y = numeric_attr(element, b"cy").unwrap_or_default();
                }
                b"chOff" => {
                    group.child_offset_x = numeric_attr(element, b"x").unwrap_or_default();
                    group.child_offset_y = numeric_attr(element, b"y").unwrap_or_default();
                }
                b"chExt" => {
                    group.child_extent_x = numeric_attr(element, b"cx").unwrap_or_default();
                    group.child_extent_y = numeric_attr(element, b"cy").unwrap_or_default();
                }
                _ => {}
            }
        }
        return;
    }

    let Some(child) = drawing.child.as_mut() else {
        return;
    };
    if child.shape_properties_depth == 0
        && let Some(picture) = child.picture.as_mut()
    {
        match local_name {
            b"blip" => picture.image_id = attribute_value(element, b"embed").unwrap_or_default(),
            b"srcRect" => picture.crop = source_rectangle(element),
            _ => read_property(&mut picture.description, element),
        }
        return;
    }
    if child.shape_transform_depth > 0 {
        match local_name {
            b"off" => {
                child.offset_x = numeric_attr(element, b"x").unwrap_or_default();
                child.offset_y = numeric_attr(element, b"y").unwrap_or_default();
            }
            b"ext" => {
                child.extent_x = numeric_attr(element, b"cx").unwrap_or_default();
                child.extent_y = numeric_attr(element, b"cy").unwrap_or_default();
            }
            _ => {}
        }
    }

    handle_geometry_element(
        Some(&mut child.shape),
        local_name,
        element,
        child.shape_properties_depth,
        child.line_depth,
    );
}

fn handle_wpg_end(
    drawing: &mut WpgDrawingBuilder,
    local_name: &[u8],
    theme_line_styles: &[ThemeLineStyle],
) {
    match local_name {
        b"posOffset" => drawing.in_position_offset = false,
        b"positionH" | b"positionV" => drawing.position_axis = PositionAxis::None,
        b"xfrm"
            if drawing
                .child
                .as_ref()
                .is_some_and(|child| child.shape_transform_depth > 0) =>
        {
            if let Some(child) = drawing.child.as_mut() {
                child.shape_transform_depth -= 1;
            }
        }
        b"xfrm" if drawing.group_transform_depth > 0 => {
            drawing.group_transform_depth -= 1;
            if drawing.group_transform_depth == 0
                && let Some(group) = drawing.group_transform_builder.take()
            {
                let parent: AffineTransform = if drawing.group_transforms.len() > 1 {
                    drawing.group_transforms[drawing.group_transforms.len() - 2]
                } else {
                    AffineTransform::default()
                };
                if let Some(current) = drawing.group_transforms.last_mut() {
                    *current = parent.compose(group.finish());
                }
            }
        }
        b"spPr" => {
            if let Some(child) = drawing.child.as_mut()
                && child.shape_properties_depth > 0
            {
                child.shape_properties_depth -= 1;
            }
        }
        b"ln" => {
            if let Some(child) = drawing.child.as_mut()
                && child.line_depth > 0
            {
                child.line_depth -= 1;
            }
        }
        b"fillRef" => {
            if let Some(child) = drawing.child.as_mut()
                && child.fill_reference_depth > 0
            {
                child.fill_reference_depth -= 1;
            }
        }
        b"lnRef" => {
            if let Some(child) = drawing.child.as_mut()
                && child.line_reference_depth > 0
            {
                child.line_reference_depth -= 1;
            }
        }
        b"fontRef" => {
            if let Some(child) = drawing.child.as_mut()
                && child.font_reference_depth > 0
            {
                child.font_reference_depth -= 1;
            }
        }
        b"wsp" | b"pic" => drawing.finish_child(theme_line_styles),
        b"grpSpPr" if drawing.group_properties_depth > 0 => {
            drawing.group_properties_depth -= 1;
        }
        b"grpSp" | b"wgp" if drawing.is_wpg => {
            drawing.group_transforms.pop();
        }
        _ => {}
    }
}

fn scan_wpg_text_box_contents(xml: &str) -> Vec<Vec<docx_rs::DocumentChild>> {
    let mut reader = quick_xml::Reader::from_str(xml);
    let mut buffer: Vec<u8> = Vec::new();
    let mut result: Vec<Vec<docx_rs::DocumentChild>> = Vec::new();
    let mut wpg_depth: usize = 0;
    let mut capture: Option<(quick_xml::Writer<Vec<u8>>, usize)> = None;

    while let Ok(event) = reader.read_event_into(&mut buffer) {
        if let Some((writer, depth)) = capture.as_mut() {
            match &event {
                Event::Start(element) => {
                    *depth += usize::from(element.local_name().as_ref() == b"txbxContent");
                    let _ = writer.write_event(event);
                }
                Event::End(element)
                    if element.local_name().as_ref() == b"txbxContent" && *depth == 1 =>
                {
                    let (writer, _) = capture.take().expect("capture should exist");
                    result.push(parse_wpg_text_box_document(writer.into_inner()));
                }
                Event::End(element) => {
                    if element.local_name().as_ref() == b"txbxContent" {
                        *depth -= 1;
                    }
                    let _ = writer.write_event(event);
                }
                Event::Eof => break,
                _ => {
                    let _ = writer.write_event(event);
                }
            }
            buffer.clear();
            continue;
        }

        match &event {
            Event::Start(element) if hides_its_drawings(element) => {
                if reader
                    .read_to_end_into(element.name(), &mut Vec::new())
                    .is_err()
                {
                    break;
                }
            }
            Event::Start(element) if element.local_name().as_ref() == b"wgp" => wpg_depth += 1,
            Event::End(element) if element.local_name().as_ref() == b"wgp" && wpg_depth > 0 => {
                wpg_depth -= 1;
            }
            Event::Start(element)
                if element.local_name().as_ref() == b"txbxContent" && wpg_depth > 0 =>
            {
                capture = Some((quick_xml::Writer::new(Vec::new()), 1));
            }
            Event::Eof => break,
            _ => {}
        }
        buffer.clear();
    }

    result
}

fn parse_wpg_text_box_document(inner_xml: Vec<u8>) -> Vec<docx_rs::DocumentChild> {
    let Ok(inner) = String::from_utf8(inner_xml) else {
        return Vec::new();
    };
    let xml = format!(
        r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><w:body>{inner}</w:body></w:document>"#
    );
    docx_rs::Document::from_xml(xml.as_bytes())
        .map(|document| document.children)
        .unwrap_or_default()
}

#[cfg(test)]
#[path = "docx_context_shape_tests.rs"]
mod tests;
