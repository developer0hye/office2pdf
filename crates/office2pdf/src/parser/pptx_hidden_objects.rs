//! Leave out the objects that the selection pane hides.
//!
//! `hidden` on the `p:cNvPr` of a shape, picture, connector, group or graphic frame keeps
//! it from the page, on a slide, a layout or a master alike, and a hidden group takes its
//! children along. A hidden placeholder of a layout or a master still gives its place to
//! the slide's one. Measured in PowerPoint for Mac 16.118 (issue #2979).

use std::borrow::Cow;
use std::ops::Range;

use quick_xml::Reader;
use quick_xml::events::Event;

use super::get_attr_str;

/// The part of a deck that the objects stand in.
#[derive(Clone, Copy, PartialEq)]
pub(super) enum Layer {
    Slide,
    /// A layout or a master, whose placeholders a slide inherits from.
    Template,
}

struct OpenObject {
    start: usize,
    is_frame: bool,
    is_hidden: bool,
}

/// `xml` without its hidden objects. XML that is not well-formed stays as it is, for the
/// slide parser to report.
pub(super) fn without_hidden_objects(xml: &str, layer: Layer) -> Cow<'_, str> {
    if !xml.contains("hidden") {
        return Cow::Borrowed(xml);
    }
    // The reader does not count a byte order mark in its positions.
    let mark: usize = xml.len() - xml.trim_start_matches('\u{FEFF}').len();
    let hidden: Vec<Range<usize>> = hidden_objects(&xml[mark..], layer).unwrap_or_default();
    if hidden.is_empty() {
        return Cow::Borrowed(xml);
    }
    tracing::debug!(objects = hidden.len(), "left out hidden PPTX objects");
    let mut shown = String::with_capacity(xml.len());
    let mut copied: usize = 0;
    for object in hidden {
        shown.push_str(&xml[copied..mark + object.start]);
        copied = mark + object.end;
    }
    shown.push_str(&xml[copied..]);
    Cow::Owned(shown)
}

/// Where the hidden objects stand in `xml`, in order and none within another.
fn hidden_objects(xml: &str, layer: Layer) -> Option<Vec<Range<usize>>> {
    let mut reader = Reader::from_str(xml);
    let mut open: Vec<OpenObject> = Vec::new();
    let mut hidden: Vec<Range<usize>> = Vec::new();
    loop {
        let start: usize = reader.buffer_position() as usize;
        match reader.read_event().ok()? {
            Event::Start(element) if is_object(element.local_name().as_ref()) => {
                open.push(OpenObject {
                    start,
                    is_frame: element.local_name().as_ref() == b"graphicFrame",
                    is_hidden: false,
                });
            }
            Event::Start(element) | Event::Empty(element) => {
                // The preview picture in the frame of an embedded object is no object of
                // its own.
                let Some((object, around)) = open.split_last_mut() else {
                    continue;
                };
                match element.local_name().as_ref() {
                    b"cNvPr" if !around.iter().any(|object| object.is_frame) => {
                        object.is_hidden = get_attr_str(&element, b"hidden")
                            .is_some_and(|hidden| hidden == "1" || hidden == "true");
                    }
                    b"ph" if layer == Layer::Template => object.is_hidden = false,
                    _ => {}
                }
            }
            Event::End(element) if is_object(element.local_name().as_ref()) => {
                let object: OpenObject = open.pop()?;
                if object.is_hidden {
                    hidden.retain(|child| child.start < object.start);
                    hidden.push(object.start..reader.buffer_position() as usize);
                }
            }
            Event::Eof => return Some(hidden),
            _ => {}
        }
    }
}

fn is_object(local_name: &[u8]) -> bool {
    matches!(
        local_name,
        b"sp" | b"pic" | b"cxnSp" | b"graphicFrame" | b"grpSp" | b"contentPart"
    )
}

#[cfg(test)]
#[path = "pptx_hidden_objects_tests.rs"]
mod tests;
