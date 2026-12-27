use super::*;
use crate::parser::drawingml::{mirror_outline, mirrored_angle};
use crate::parser::pptx::slides::GroupScale;

/// Map an `a:prstDash` preset to `BorderLineStyle`, one variant per preset.
///
/// The mapping is injective on purpose. It used to bucket presets by rough
/// appearance, which merged rhythms that differ by more than a factor of two
/// (`lgDash` 8w on against `sysDash` 3w on) and put `lgDashDot` — a
/// long-dash-dot — into the dot bucket, so it rendered as dots (issue #758).
pub(super) fn pptx_dash_to_border_style(val: &str) -> BorderLineStyle {
    match val {
        "dot" => BorderLineStyle::Dotted,
        "sysDot" => BorderLineStyle::SystemDot,
        "dash" => BorderLineStyle::Dashed,
        "sysDash" => BorderLineStyle::SystemDash,
        "lgDash" => BorderLineStyle::LargeDash,
        "dashDot" => BorderLineStyle::DashDot,
        "sysDashDot" => BorderLineStyle::SystemDashDot,
        "lgDashDot" => BorderLineStyle::LargeDashDot,
        "sysDashDotDot" => BorderLineStyle::SystemDashDotDot,
        "lgDashDotDot" => BorderLineStyle::LargeDashDotDot,
        "solid" => BorderLineStyle::Solid,
        _ => BorderLineStyle::Solid,
    }
}

/// Group shape coordinate transform.
///
/// Maps child coordinates from the group's internal coordinate space
/// to the parent (slide or outer group) coordinate space.
#[derive(Debug, Default)]
struct GroupTransform {
    /// Group position on parent, in EMU.
    off_x: i64,
    off_y: i64,
    /// Group extent (size) on parent, in EMU.
    ext_cx: i64,
    ext_cy: i64,
    /// Child coordinate space origin, in EMU.
    ch_off_x: i64,
    ch_off_y: i64,
    /// Child coordinate space extent, in EMU.
    ch_ext_cx: i64,
    ch_ext_cy: i64,
    /// Group rotation in degrees (clockwise), from the group xfrm `rot`.
    rot_deg: f64,
    /// Mirrors of the whole group about its centre, before its rotation (issue #2982).
    flip_h: bool,
    flip_v: bool,
}

impl GroupTransform {
    fn transform_line_point(
        &self,
        element: &FixedElement,
        point: (f64, f64),
        child_rotation_radians: f64,
        scale_x: f64,
        scale_y: f64,
    ) -> (f64, f64) {
        let element_center_x: f64 = element.x + element.width / 2.0;
        let element_center_y: f64 = element.y + element.height / 2.0;
        let local_x: f64 = point.0 - element.width / 2.0;
        let local_y: f64 = point.1 - element.height / 2.0;
        let (child_sin, child_cos): (f64, f64) = child_rotation_radians.sin_cos();
        let child_x: f64 = element_center_x + local_x * child_cos - local_y * child_sin;
        let child_y: f64 = element_center_y + local_x * child_sin + local_y * child_cos;

        let offset_x_pt: f64 = emu_to_pt(self.off_x);
        let offset_y_pt: f64 = emu_to_pt(self.off_y);
        let child_offset_x_pt: f64 = emu_to_pt(self.ch_off_x);
        let child_offset_y_pt: f64 = emu_to_pt(self.ch_off_y);
        let (mut parent_x, mut parent_y): (f64, f64) = self.mirrored(
            offset_x_pt + (child_x - child_offset_x_pt) * scale_x,
            offset_y_pt + (child_y - child_offset_y_pt) * scale_y,
        );

        if self.rot_deg != 0.0 {
            let group_center_x: f64 = offset_x_pt + emu_to_pt(self.ext_cx) / 2.0;
            let group_center_y: f64 = offset_y_pt + emu_to_pt(self.ext_cy) / 2.0;
            let dx: f64 = parent_x - group_center_x;
            let dy: f64 = parent_y - group_center_y;
            let (group_sin, group_cos): (f64, f64) = self.rot_deg.to_radians().sin_cos();
            parent_x = group_center_x + dx * group_cos - dy * group_sin;
            parent_y = group_center_y + dx * group_sin + dy * group_cos;
        }

        (parent_x, parent_y)
    }

    /// Where the flips of the group move a point of its parent.
    fn mirrored(&self, x: f64, y: f64) -> (f64, f64) {
        let across = |offset: i64, extent: i64, place: f64| {
            2.0 * emu_to_pt(offset) + emu_to_pt(extent) - place
        };
        (
            if self.flip_h {
                across(self.off_x, self.ext_cx, x)
            } else {
                x
            },
            if self.flip_v {
                across(self.off_y, self.ext_cy, y)
            } else {
                y
            },
        )
    }

    /// Mirror a child that already has its place and size in the parent.
    fn mirror(&self, element: &mut FixedElement) {
        let (center_x, center_y) = self.mirrored(
            element.x + element.width / 2.0,
            element.y + element.height / 2.0,
        );
        element.x = center_x - element.width / 2.0;
        element.y = center_y - element.height / 2.0;
        // One mirror turns the angle of a child around; two are half a turn, which does not.
        let is_reversed: bool = self.flip_h != self.flip_v;
        let mirrored_rotation =
            |angle: Option<f64>| angle.map(|angle| if is_reversed { -angle } else { angle });
        match &mut element.kind {
            FixedElementKind::Shape(shape) => {
                shape.rotation_deg = mirrored_rotation(shape.rotation_deg);
                mirror_outline(&mut shape.kind, self.flip_h, self.flip_v);
                let mirror_point = |x: &mut f64, y: &mut f64| {
                    if self.flip_h {
                        *x = element.width - *x;
                    }
                    if self.flip_v {
                        *y = element.height - *y;
                    }
                };
                match &mut shape.kind {
                    ShapeKind::Line { x1, y1, x2, y2, .. } => {
                        mirror_point(x1, y1);
                        mirror_point(x2, y2);
                    }
                    ShapeKind::Polyline { points, .. } => {
                        for (x, y) in points {
                            mirror_point(x, y);
                        }
                    }
                    _ => {}
                }
                if let Some(gradient) = &mut shape.gradient_fill {
                    gradient.angle = mirrored_angle(gradient.angle, self.flip_h, self.flip_v);
                }
            }
            FixedElementKind::TextBox(text_box) => {
                text_box.shape_rotation_deg = mirrored_rotation(text_box.shape_rotation_deg);
            }
            FixedElementKind::Image(image) => {
                image.rotation_deg = mirrored_rotation(image.rotation_deg);
                image.flip_h ^= self.flip_h;
                image.flip_v ^= self.flip_v;
            }
            _ => {}
        }
    }

    fn scale(&self) -> GroupScale {
        let share = |extent: i64, child_extent: i64| {
            if child_extent != 0 {
                extent as f64 / child_extent as f64
            } else {
                1.0
            }
        };
        GroupScale {
            x: share(self.ext_cx, self.ch_ext_cx),
            y: share(self.ext_cy, self.ch_ext_cy),
        }
    }

    /// Apply the transform to a `FixedElement` whose coordinates are already in points.
    fn apply(&self, elem: &mut FixedElement) {
        let GroupScale {
            x: scale_x,
            y: scale_y,
        } = self.scale();

        // A child rotation and non-uniform group scaling do not commute. Bake
        // the transformed endpoints into parent coordinates so rotated
        // connectors keep the group's true vertical and horizontal scale.
        let transformed_line_points: Option<[(f64, f64); 2]> = if (scale_x - scale_y).abs() > 1e-9 {
            match &elem.kind {
                FixedElementKind::Shape(shape)
                    if shape
                        .rotation_deg
                        .is_some_and(|rotation| rotation.rem_euclid(360.0).abs() > 1e-9) =>
                {
                    match &shape.kind {
                        ShapeKind::Line { x1, y1, x2, y2, .. } => {
                            let rotation_radians: f64 =
                                shape.rotation_deg.unwrap_or_default().to_radians();
                            Some([
                                self.transform_line_point(
                                    elem,
                                    (*x1, *y1),
                                    rotation_radians,
                                    scale_x,
                                    scale_y,
                                ),
                                self.transform_line_point(
                                    elem,
                                    (*x2, *y2),
                                    rotation_radians,
                                    scale_x,
                                    scale_y,
                                ),
                            ])
                        }
                        _ => None,
                    }
                }
                _ => None,
            }
        } else {
            None
        };

        if let Some(points) = transformed_line_points {
            let min_x: f64 = points[0].0.min(points[1].0);
            let min_y: f64 = points[0].1.min(points[1].1);
            let max_x: f64 = points[0].0.max(points[1].0);
            let max_y: f64 = points[0].1.max(points[1].1);
            elem.x = min_x;
            elem.y = min_y;
            elem.width = max_x - min_x;
            elem.height = max_y - min_y;

            if let FixedElementKind::Shape(shape) = &mut elem.kind {
                if let ShapeKind::Line { x1, y1, x2, y2, .. } = &mut shape.kind {
                    *x1 = points[0].0 - min_x;
                    *y1 = points[0].1 - min_y;
                    *x2 = points[1].0 - min_x;
                    *y2 = points[1].1 - min_y;
                }
                shape.rotation_deg = None;
            }
            return;
        }

        let off_x_pt = emu_to_pt(self.off_x);
        let off_y_pt = emu_to_pt(self.off_y);
        let ch_off_x_pt = emu_to_pt(self.ch_off_x);
        let ch_off_y_pt = emu_to_pt(self.ch_off_y);

        elem.x = off_x_pt + (elem.x - ch_off_x_pt) * scale_x;
        elem.y = off_y_pt + (elem.y - ch_off_y_pt) * scale_y;
        elem.width *= scale_x;
        elem.height *= scale_y;

        // Scale inner ImageData dimensions so the rendered image matches
        // the group-transformed size, not the raw child-space size.
        if let FixedElementKind::Image(ref mut img) = elem.kind {
            if let Some(ref mut w) = img.width {
                *w *= scale_x;
            }
            if let Some(ref mut h) = img.height {
                *h *= scale_y;
            }
            if let Some(ref mut stroke) = img.stroke {
                stroke.width *= (scale_x + scale_y) / 2.0;
            }
        }

        // Line and polyline geometry is baked in child-space points; scale
        // them with the group, or hairline axes collapse to sub-pixel stubs.
        if let FixedElementKind::Shape(ref mut shape) = elem.kind {
            match &mut shape.kind {
                ShapeKind::Line { x1, y1, x2, y2, .. } => {
                    *x1 *= scale_x;
                    *x2 *= scale_x;
                    *y1 *= scale_y;
                    *y2 *= scale_y;
                }
                ShapeKind::Polyline { points, .. } => {
                    for (x, y) in points.iter_mut() {
                        *x *= scale_x;
                        *y *= scale_y;
                    }
                }
                _ => {}
            }
        }

        if self.flip_h || self.flip_v {
            self.mirror(elem);
        }

        // Compose the group's own rotation: orbit the child's center around
        // the group center and add the angle to the child's own rotation:
        // a group turns what is inside it, not just where it sits.
        if self.rot_deg != 0.0 {
            let group_center_x = off_x_pt + emu_to_pt(self.ext_cx) / 2.0;
            let group_center_y = off_y_pt + emu_to_pt(self.ext_cy) / 2.0;
            let element_center_x = elem.x + elem.width / 2.0;
            let element_center_y = elem.y + elem.height / 2.0;
            let radians = self.rot_deg.to_radians();
            let (sin, cos) = radians.sin_cos();
            let dx = element_center_x - group_center_x;
            let dy = element_center_y - group_center_y;
            let rotated_x = group_center_x + dx * cos - dy * sin;
            let rotated_y = group_center_y + dx * sin + dy * cos;
            elem.x = rotated_x - elem.width / 2.0;
            elem.y = rotated_y - elem.height / 2.0;
            match elem.kind {
                FixedElementKind::Shape(ref mut shape) => {
                    shape.rotation_deg = Some(shape.rotation_deg.unwrap_or(0.0) + self.rot_deg);
                }
                FixedElementKind::TextBox(ref mut text_box) => {
                    text_box.shape_rotation_deg =
                        Some(text_box.shape_rotation_deg.unwrap_or(0.0) + self.rot_deg);
                }
                FixedElementKind::Image(ref mut image) => {
                    image.rotation_deg = Some(image.rotation_deg.unwrap_or(0.0) + self.rot_deg);
                }
                _ => {}
            }
        }
    }
}

/// Parse a `<p:grpSp>` group shape from the reader.
///
/// Called right after the `<p:grpSp>` start tag has been consumed.
/// Reads through the group's header sections (`nvGrpSpPr`, `grpSpPr`),
/// extracts the coordinate transform, then slices the original XML to
/// get the child shapes, and recursively parses their already-selected XML.
pub(super) fn parse_group_shape<'a>(
    reader: &mut Reader<&[u8]>,
    xml: &str,
    ctx: &SlideParseContext<'a>,
) -> Result<(Vec<FixedElement>, Vec<ConvertWarning>), ConvertError> {
    let mut transform = GroupTransform::default();
    let mut in_xfrm = false;
    let mut header_depth: usize = 0;
    let mut children_start = reader.buffer_position() as usize;

    // Phase 1: Read nvGrpSpPr and grpSpPr sections, extracting the transform.
    loop {
        match reader.read_event() {
            Ok(Event::Start(ref e)) => match e.local_name().as_ref() {
                b"nvGrpSpPr" if header_depth == 0 => header_depth = 1,
                b"grpSpPr" if header_depth == 0 => header_depth = 1,
                b"xfrm" if header_depth == 1 => {
                    in_xfrm = true;
                    if let Some(rot) = get_attr_i64(e, b"rot") {
                        transform.rot_deg = rot as f64 / 60_000.0;
                    }
                    let is_set = |key: &[u8]| {
                        get_attr_str(e, key).is_some_and(|value| value == "1" || value == "true")
                    };
                    transform.flip_h = is_set(b"flipH");
                    transform.flip_v = is_set(b"flipV");
                }
                _ if header_depth > 0 => header_depth += 1,
                _ => break,
            },
            Ok(Event::Empty(ref e)) => match e.local_name().as_ref() {
                b"grpSpPr" if header_depth == 0 => {
                    children_start = reader.buffer_position() as usize;
                    break;
                }
                b"off" if in_xfrm => {
                    transform.off_x = get_attr_i64(e, b"x").unwrap_or(0);
                    transform.off_y = get_attr_i64(e, b"y").unwrap_or(0);
                }
                b"ext" if in_xfrm => {
                    transform.ext_cx = get_attr_i64(e, b"cx").unwrap_or(0);
                    transform.ext_cy = get_attr_i64(e, b"cy").unwrap_or(0);
                }
                b"chOff" if in_xfrm => {
                    transform.ch_off_x = get_attr_i64(e, b"x").unwrap_or(0);
                    transform.ch_off_y = get_attr_i64(e, b"y").unwrap_or(0);
                }
                b"chExt" if in_xfrm => {
                    transform.ch_ext_cx = get_attr_i64(e, b"cx").unwrap_or(0);
                    transform.ch_ext_cy = get_attr_i64(e, b"cy").unwrap_or(0);
                }
                _ => {}
            },
            Ok(Event::End(ref e)) => match e.local_name().as_ref() {
                b"xfrm" if in_xfrm => in_xfrm = false,
                b"grpSpPr" if header_depth == 1 => {
                    children_start = reader.buffer_position() as usize;
                    break;
                }
                b"nvGrpSpPr" if header_depth == 1 => header_depth = 0,
                _ if header_depth > 1 => header_depth -= 1,
                b"grpSp" => return Ok((Vec::new(), Vec::new())),
                _ => {}
            },
            Ok(Event::Eof) => return Ok((Vec::new(), Vec::new())),
            Err(error) => {
                return Err(crate::parser::parse_err(format!(
                    "XML error in group shape: {error}"
                )));
            }
            _ => {}
        }
    }

    // Phase 2: Skip to </p:grpSp>, recording where the children end.
    let mut group_depth: usize = 1;
    loop {
        let position = reader.buffer_position() as usize;
        match reader.read_event() {
            Ok(Event::Start(ref e)) if e.local_name().as_ref() == b"grpSp" => {
                group_depth += 1;
            }
            Ok(Event::End(ref e)) if e.local_name().as_ref() == b"grpSp" => {
                group_depth -= 1;
                if group_depth == 0 {
                    let children_xml = &xml[children_start..position];
                    if children_xml.trim().is_empty() {
                        return Ok((Vec::new(), Vec::new()));
                    }

                    let wrapped = format!(
                        r#"<r xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">{children_xml}</r>"#
                    );

                    // TODO(#2482): the children's own click actions are dropped here;
                    // carry their link areas out through the group transform.
                    let scale: GroupScale = transform.scale();
                    let ctx = SlideParseContext {
                        group_scale: GroupScale {
                            x: ctx.group_scale.x * scale.x,
                            y: ctx.group_scale.y * scale.y,
                        },
                        ..*ctx
                    };
                    let parsed = super::slides::parse_slide_xml_inner(&wrapped, &ctx, false, None)?;
                    let mut child_elements = parsed.elements;
                    for element in &mut child_elements {
                        transform.apply(element);
                    }
                    return Ok((child_elements, parsed.warnings));
                }
            }
            Ok(Event::Eof) => return Ok((Vec::new(), Vec::new())),
            Err(error) => {
                return Err(crate::parser::parse_err(format!(
                    "XML error in group shape: {error}"
                )));
            }
            _ => {}
        }
    }
}

fn parse_crop_fraction(e: &quick_xml::events::BytesStart, key: &[u8]) -> f64 {
    get_attr_i64(e, key)
        .map(|value| (value as f64 / 100_000.0).clamp(0.0, 1.0))
        .unwrap_or(0.0)
}

pub(super) fn parse_src_rect(e: &quick_xml::events::BytesStart) -> Option<ImageCrop> {
    let crop = ImageCrop {
        left: parse_crop_fraction(e, b"l"),
        top: parse_crop_fraction(e, b"t"),
        right: parse_crop_fraction(e, b"r"),
        bottom: parse_crop_fraction(e, b"b"),
    };
    (!crop.is_empty()).then_some(crop)
}

/// Map a PPTX preset geometry name to an IR ShapeKind.
///
/// `flip_h`/`flip_v` from `<a:xfrm>` reverse the line endpoint direction,
/// which matters for connectors drawn right-to-left or bottom-to-top.
#[allow(clippy::too_many_arguments)]
pub(super) fn prst_to_shape_kind(
    prst: &str,
    width: f64,
    height: f64,
    flip_h: bool,
    flip_v: bool,
    head_end: ArrowHead,
    tail_end: ArrowHead,
    adj_values: &[f64],
) -> ShapeKind {
    match prst {
        "ellipse" => ShapeKind::Ellipse,
        "line" | "straightConnector1" => {
            let (x1, y1, x2, y2) = line_endpoints(width, height, flip_h, flip_v);
            ShapeKind::Line {
                x1,
                y1,
                x2,
                y2,
                head_end,
                tail_end,
            }
        }
        // roundRect: the corner radius is the adj value as a fraction of the
        // short side (100k units, OOXML default 16667); it was hardcoded to
        // 0.1, over-rounding nearly-square cards (issue #361).
        "roundRect" => ShapeKind::RoundedRectangle {
            radius_fraction: adj_values.first().copied().unwrap_or(16_667.0) / 100_000.0,
        },
        _ => ShapeKind::Rectangle,
    }
}

// ── Connector geometry helpers ──────────────────────────────────────

/// Compute line start/end points within the bounding box, accounting for flips.
///
/// Without flip: (0,0) → (w,h).  With flipH: (w,0) → (0,h).
/// With flipV: (0,h) → (w,0).  Both: (w,h) → (0,0).
fn line_endpoints(width: f64, height: f64, flip_h: bool, flip_v: bool) -> (f64, f64, f64, f64) {
    let (x1, x2): (f64, f64) = if flip_h { (width, 0.0) } else { (0.0, width) };
    let (y1, y2): (f64, f64) = if flip_v { (height, 0.0) } else { (0.0, height) };
    (x1, y1, x2, y2)
}

/// Parse OOXML arrowhead type attribute to IR ArrowHead.
pub(super) fn parse_arrow_head(type_val: Option<&str>) -> ArrowHead {
    match type_val {
        Some("triangle" | "stealth" | "arrow" | "diamond" | "oval") => ArrowHead::Triangle,
        _ => ArrowHead::None,
    }
}
