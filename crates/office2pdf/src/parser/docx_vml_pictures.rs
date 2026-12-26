//! Give docx-rs the pictures of VML rectangles and ovals.
//!
//! An old picture, or that of an embedded object, is a `v:imagedata` in the VML element
//! that has its size. docx-rs reads it only in a `v:shape`, but some programs write a
//! `v:rect` (issue #2962). [`with_shapes`] puts a `v:shape` with the picture in front of
//! such an element before docx-rs reads the part. The element itself stays: docx-rs
//! reads the text of its text box as text of the run, and the scans for horizontal rules
//! look for it.
//!
//! TODO(docx-rs keeps nothing of a VML element but its style and its picture): Word cuts
//! the picture to the rounded corners of a `v:roundrect` and to a `v:oval`. This draws
//! the whole picture.

use quick_xml::Reader;
use quick_xml::events::Event;

/// The local names of the VML elements beside `shape` whose pictures are handed to docx-rs.
const FRAMES: [&[u8]; 3] = [b"rect", b"roundrect", b"oval"];

/// The local names of the elements in which no `v:shape` is added.
///
/// `mc:Fallback` holds the same picture again, and docx-rs discards it in a run only. A
/// `v:shape` with a text box ends for docx-rs at the first end tag of any other inside it.
///
/// TODO(sizes in a group): an element in a `v:group` has its size in the units of the
/// group, which would be read as points.
const UNCHANGED: [&[u8]; 3] = [b"Fallback", b"shape", b"group"];

/// An open element of the [`FRAMES`].
struct Frame<'a> {
    start: usize,
    /// The prefix of its name, with the colon.
    prefix: &'a str,
    /// What follows its name in the start tag.
    attributes: &'a str,
}

/// `xml` with a `v:shape` in front of every one of the [`FRAMES`] that directly holds a
/// picture and is in none of the [`UNCHANGED`], or `None` when there is none or `xml` is
/// not well-formed, which is left for docx-rs to report.
pub(super) fn with_shapes(xml: &str) -> Option<String> {
    if !xml.contains("imagedata") {
        return None;
    }
    // The reader does not count a byte order mark in its positions.
    let (byte_order_mark, xml) = xml.split_at(xml.len() - xml.trim_start_matches('\u{FEFF}').len());
    let mut reader = Reader::from_str(xml);
    // For each open element, the frame that it is as long as no picture was in it.
    let mut open: Vec<Option<Frame<'_>>> = Vec::new();
    let mut shapes: Vec<(usize, String)> = Vec::new();
    loop {
        let start: usize = reader.buffer_position() as usize;
        let event: Event<'_> = reader.read_event().ok()?;
        let (element, is_empty) = match &event {
            Event::Start(element) => (element, false),
            Event::Empty(element) => (element, true),
            Event::End(_) => {
                open.pop()?;
                continue;
            }
            Event::Eof => break,
            _ => continue,
        };
        let end: usize = reader.buffer_position() as usize;
        let name = element.name();
        let local_name = element.local_name();
        let is_picture: bool = local_name.as_ref() == b"imagedata";
        if !is_empty && (is_picture || UNCHANGED.contains(&local_name.as_ref())) {
            reader.read_to_end(name).ok()?;
        } else if !is_empty {
            let name_end: usize = start + 1 + name.as_ref().len();
            open.push(FRAMES.contains(&local_name.as_ref()).then(|| Frame {
                start,
                prefix: &xml[start + 1..name_end - local_name.as_ref().len()],
                attributes: &xml[name_end..end - 1],
            }));
        }
        if is_picture && let Some(frame) = open.last_mut().and_then(Option::take) {
            let Frame {
                prefix, attributes, ..
            } = frame;
            let picture: &str = &xml[start..reader.buffer_position() as usize];
            shapes.push((
                frame.start,
                format!("<{prefix}shape{attributes}>{picture}</{prefix}shape>"),
            ));
        }
    }
    if shapes.is_empty() {
        return None;
    }
    // The picture of a frame can stand behind its text box, which can hold another frame.
    shapes.sort_by_key(|(at, _)| *at);
    let mut written = String::from(byte_order_mark);
    let mut copied: usize = 0;
    for (at, shape) in &shapes {
        written.push_str(&xml[copied..*at]);
        written.push_str(shape);
        copied = *at;
    }
    written.push_str(&xml[copied..]);
    Some(written)
}
