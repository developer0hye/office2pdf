//! What the properties of a drawing say to a reader who cannot see it.
//!
//! `wp:docPr` in a document and `cNvPr` in a slide, a worksheet drawing or a diagram have
//! the same content: the name, the alternative text, and among their extensions the mark
//! of a decorative drawing (issue #3017).

use quick_xml::events::{BytesStart, Event};

use super::xml_util::get_attr_str;
use crate::ir::{
    BorderLineStyle, BorderSide, Color, DrawingDescription, FixedElement, FixedElementKind,
    LineCap, LineJoin, Shape, ShapeKind,
};

/// Take what `element` says about the drawing it stands in into `description`. A scan calls
/// it with every element between the start of the drawing and its end.
pub(super) fn read_property(description: &mut DrawingDescription, element: &BytesStart<'_>) {
    match element.local_name().as_ref() {
        b"docPr" | b"cNvPr" => {
            // Word and Excel once had a title beside the description. What was typed
            // there alone is still the only text there is.
            description.alt_text = stated(element, b"descr").or_else(|| stated(element, b"title"));
            description.name = stated(element, b"name");
        }
        b"decorative" => {
            description.is_decorative =
                get_attr_str(element, b"val").is_some_and(|value| value == "1" || value == "true");
        }
        _ => {}
    }
}

/// The value of an attribute, unless it is blank.
pub(super) fn stated(element: &BytesStart<'_>, attribute: &[u8]) -> Option<String> {
    let value: String = get_attr_str(element, attribute)?;
    let value: &str = value.trim();
    (!value.is_empty()).then(|| value.to_string())
}

/// The drawings of a slide that are open while its elements are read, each with what it
/// says about itself and the number of elements before its own.
#[derive(Default)]
pub(super) struct DrawingDescriptions(Vec<(usize, DrawingDescription)>);

impl DrawingDescriptions {
    pub(super) fn open(&mut self, elements: &[FixedElement]) {
        self.0.push((elements.len(), DrawingDescription::default()));
    }

    pub(super) fn read(&mut self, element: &BytesStart<'_>) {
        if let Some((_, description)) = self.0.last_mut() {
            read_property(description, element);
        }
    }

    /// End the innermost open drawing, whose elements are the last of `elements`.
    pub(super) fn close(&mut self, elements: &mut [FixedElement]) {
        let Some((start, stated)) = self.0.pop() else {
            return;
        };
        let start: usize = start.min(elements.len());
        let elements: &mut [FixedElement] = &mut elements[start..];
        let holds_text: bool = elements
            .iter()
            .any(|element| matches!(element.kind, FixedElementKind::TextBox(_)));
        let mut parts = elements.iter_mut().filter_map(description_mut);
        if let Some(part) = parts.next() {
            // The frame of an embedded object ends after the picture in it, whose own
            // properties are mostly blank.
            part.alt_text = stated.alt_text.or(part.alt_text.take());
            part.name = stated.name.or(part.name.take());
            // A picture behind text is the fill of the shape around it.
            part.is_decorative |= stated.is_decorative || (holds_text && part.alt_text.is_none());
        }
        // The rest, such as the fill of a pair of braces, belongs to the same drawing.
        for part in parts {
            part.is_decorative = true;
        }
    }
}

/// The description of the drawing in an anchor of a worksheet.
pub(super) struct AnchoredDescription {
    /// The element with the properties of the drawing, such as `nvPicPr`.
    properties: &'static [&'static [u8]],
    own: DrawingDescription,
    /// The properties of the groups around it.
    group: DrawingDescription,
    /// Whether the properties being read are those of a group.
    open: Option<bool>,
}

impl AnchoredDescription {
    /// The description of a drawing whose properties are in one of the elements `properties`.
    pub(super) fn of(properties: &'static [&'static [u8]]) -> Self {
        Self {
            properties,
            own: DrawingDescription::default(),
            group: DrawingDescription::default(),
            open: None,
        }
    }

    /// Follow a scan of the drawing part, which calls it with every event.
    pub(super) fn observe(&mut self, event: &Event<'_>) {
        if let Event::Start(element) = event {
            match element.local_name().as_ref() {
                b"twoCellAnchor" | b"oneCellAnchor" | b"absoluteAnchor" => {
                    *self = Self::of(self.properties);
                }
                b"nvGrpSpPr" => self.open = Some(true),
                name if self.properties.contains(&name) => {
                    self.own = DrawingDescription::default();
                    self.open = Some(false);
                }
                _ => {}
            }
        }
        match event {
            Event::Start(element) | Event::Empty(element) => match self.open {
                Some(true) => read_property(&mut self.group, element),
                Some(false) => read_property(&mut self.own, element),
                None => {}
            },
            Event::End(element) => {
                let name = element.local_name();
                if name.as_ref() == b"nvGrpSpPr" || self.properties.contains(&name.as_ref()) {
                    self.open = None;
                }
            }
            _ => {}
        }
    }

    /// What the drawing says about itself, or else what its group says.
    pub(super) fn get(&self) -> DrawingDescription {
        if self.own.alt_text.is_some() || self.own.is_decorative {
            return self.own.clone();
        }
        DrawingDescription {
            name: self.own.name.clone(),
            ..self.group.clone()
        }
    }
}

/// Give the elements from `start` on the description of the one drawing that they are the
/// parts of. Those with something of their own keep it.
///
/// The first gets the text, and a reader passes over the others: the text stands for all
/// of them. Text in the drawing stays readable beside it.
pub(super) fn describe_parts(
    elements: &mut Vec<FixedElement>,
    start: usize,
    whole: &DrawingDescription,
) {
    let parts = elements[start..].iter_mut().filter_map(description_mut);
    if let Some(whole) = share_out(whole, parts) {
        // All parts hold text, as those of a diagram do, or have descriptions of their own.
        elements.extend(unpainted_area(&elements[start..], whole));
    }
}

/// Give `parts` the description of the `whole` as [`describe_parts`] does. What none of
/// them took comes back.
pub(super) fn share_out<'a>(
    whole: &DrawingDescription,
    parts: impl Iterator<Item = &'a mut DrawingDescription>,
) -> Option<DrawingDescription> {
    let mut whole: DrawingDescription = whole.clone();
    for part in parts {
        if part.alt_text.is_some() || part.is_decorative {
            continue;
        }
        if whole.is_decorative {
            part.is_decorative = true;
        } else if let Some(text) = whole.alt_text.take() {
            part.alt_text = Some(text);
            whole.is_decorative = true;
        }
    }
    (whole.alt_text.is_some() && !whole.is_decorative).then_some(whole)
}

/// A rectangle over `parts` that paints nothing and has their description.
fn unpainted_area(parts: &[FixedElement], description: DrawingDescription) -> Option<FixedElement> {
    let lowest = |edge: fn(&FixedElement) -> f64| parts.iter().map(edge).reduce(f64::min);
    let highest = |edge: fn(&FixedElement) -> f64| parts.iter().map(edge).reduce(f64::max);
    let (x, y) = (lowest(|part| part.x)?, lowest(|part| part.y)?);
    Some(FixedElement {
        x,
        y,
        width: highest(|part| part.x + part.width)? - x,
        height: highest(|part| part.y + part.height)? - y,
        kind: FixedElementKind::Shape(Shape {
            kind: ShapeKind::Rectangle,
            fill: None,
            gradient_fill: None,
            pattern_fill: None,
            // Without this Typst draws a rectangle that has no fill in black.
            stroke: Some(BorderSide {
                width: 0.0,
                color: Color::black(),
                style: BorderLineStyle::None,
                join: LineJoin::default(),
                cap: LineCap::default(),
            }),
            rotation_deg: None,
            opacity: None,
            stroke_opacity: None,
            shadow: None,
            top_bevel: None,
            description,
        }),
    })
}

/// Where `element` keeps its description. A text box and a table are read as they are.
fn description_mut(element: &mut FixedElement) -> Option<&mut DrawingDescription> {
    match &mut element.kind {
        FixedElementKind::Image(image) => Some(&mut image.description),
        FixedElementKind::Shape(shape) => Some(&mut shape.description),
        FixedElementKind::Chart(chart) => Some(&mut chart.description),
        FixedElementKind::SmartArt(smartart) => Some(&mut smartart.description),
        FixedElementKind::TextBox(_) | FixedElementKind::Table(_) => None,
    }
}

#[cfg(test)]
#[path = "drawing_description_tests.rs"]
mod tests;
