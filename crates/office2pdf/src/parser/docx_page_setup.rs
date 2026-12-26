//! State the page size and the margins that a section leaves to Word.
//!
//! Every attribute of `w:pgSz` and `w:pgMar` is optional, and so are the elements
//! and the section itself. docx-rs fills in A4 paper and Japanese margins, and its
//! types do not tell what was stated. [`with_word_defaults`] therefore writes the
//! values that Word takes into the document before docx-rs reads it (issue #2960).
//!
//! They were measured in Word 16.118.1 for Mac, except for what depends on the region
//! of the system. On one set to Korea, Word for Mac takes a top margin of 3cm, and A4
//! paper for a document without any section. The top margin of an inch written here,
//! and the Letter paper for a document without a section, are those of public
//! documents with a PDF made by Word for Windows.

use std::ops::Range;

use quick_xml::Reader;
use quick_xml::events::{BytesStart, Event};

/// An element of a section and the attributes that Word fills in, in twips.
type Setting = (&'static str, &'static [(&'static str, u32)]);

const SETTINGS: [Setting; 2] = [
    ("pgSz", &[("w", 12_240), ("h", 15_840)]),
    (
        "pgMar",
        &[
            ("top", 1_440),
            ("right", 1_440),
            ("bottom", 1_440),
            ("left", 1_440),
            ("header", 720),
            ("footer", 720),
        ],
    ),
];

/// An open `w:sectPr`.
struct OpenSection {
    /// How many elements are open around its children.
    depth: usize,
    /// Where its content starts.
    content: usize,
    /// Which of the [`SETTINGS`] it has.
    has: [bool; SETTINGS.len()],
}

/// The document part `xml` with a page size and margins stated by every section, or
/// `None` when they all are or the part is not well-formed, which is left for docx-rs
/// to report.
pub(super) fn with_word_defaults(xml: &str) -> Option<String> {
    // The reader does not count a byte order mark in its positions.
    let (byte_order_mark, xml) = xml.split_at(xml.len() - xml.trim_start_matches('\u{FEFF}').len());
    let mut reader = Reader::from_str(xml);
    let mut edits: Vec<(Range<usize>, String)> = Vec::new();
    let mut depth: usize = 0;
    let mut section: Option<OpenSection> = None;
    let mut body_has_section: bool = false;
    loop {
        let start: usize = reader.buffer_position() as usize;
        let event: Event<'_> = reader.read_event().ok()?;
        let end: usize = reader.buffer_position() as usize;
        let (element, is_empty) = match &event {
            Event::Start(element) => (element, false),
            Event::Empty(element) => (element, true),
            Event::End(element) => {
                depth = depth.checked_sub(1)?;
                let name = element.name();
                let prefix: &str = prefix_of(name.as_ref())?;
                if name.local_name().as_ref() == b"body" && !body_has_section {
                    let settings: String = missing_settings(prefix, [false; SETTINGS.len()]);
                    edits.push((
                        start..start,
                        format!("<{prefix}sectPr>{settings}</{prefix}sectPr>"),
                    ));
                }
                if let Some(open) = section.take_if(|open| depth < open.depth) {
                    let at: usize = open.content;
                    edits.push((at..at, missing_settings(prefix, open.has)));
                }
                continue;
            }
            Event::Eof => break,
            _ => continue,
        };
        let name = element.name();
        match (&mut section, name.local_name().as_ref()) {
            // A section in this one is what a tracked change replaced.
            (Some(open), local) if depth == open.depth => {
                let setting = SETTINGS
                    .iter()
                    .position(|(setting, _)| setting.as_bytes() == local);
                if let Some(index) = setting {
                    open.has[index] = true;
                    let at: usize = start + 1 + name.as_ref().len();
                    let missing: String =
                        missing_attributes(prefix_of(name.as_ref())?, SETTINGS[index].1, element);
                    edits.push((at..at, missing));
                }
            }
            (None, b"sectPr") => {
                // Below the document and its body; that of a paragraph is deeper.
                body_has_section |= depth == 2;
                if is_empty {
                    let prefix: &str = prefix_of(name.as_ref())?;
                    let tag: &str = xml[start..end].trim_end_matches("/>");
                    let settings: String = missing_settings(prefix, [false; SETTINGS.len()]);
                    edits.push((start..end, format!("{tag}>{settings}</{prefix}sectPr>")));
                } else {
                    section = Some(OpenSection {
                        depth: depth + 1,
                        content: end,
                        has: [false; SETTINGS.len()],
                    });
                }
            }
            _ => {}
        }
        if !is_empty {
            depth += 1;
        }
    }
    edits.retain(|(_, text)| !text.is_empty());
    if edits.is_empty() {
        return None;
    }
    edits.sort_by_key(|(range, _)| range.start);
    let mut written = String::from(byte_order_mark);
    let mut copied: usize = 0;
    for (range, text) in &edits {
        written.push_str(&xml[copied..range.start]);
        written.push_str(text);
        copied = range.end;
    }
    written.push_str(&xml[copied..]);
    Some(written)
}

/// The prefix of an element's `name`, with its colon.
fn prefix_of(name: &[u8]) -> Option<&str> {
    let name: &str = std::str::from_utf8(name).ok()?;
    Some(&name[..name.find(':').map_or(0, |colon| colon + 1)])
}

/// The [`SETTINGS`] that a section does not have.
fn missing_settings(prefix: &str, has: [bool; SETTINGS.len()]) -> String {
    SETTINGS
        .iter()
        .zip(has)
        .filter(|(_, has)| !has)
        .map(|((name, attributes), _)| {
            let attributes: String = attributes
                .iter()
                .map(|(attribute, twips)| format!(r#" {prefix}{attribute}="{twips}""#))
                .collect();
            format!("<{prefix}{name}{attributes}/>")
        })
        .collect()
}

/// The `attributes` that `element` does not state.
fn missing_attributes(
    prefix: &str,
    attributes: &[(&str, u32)],
    element: &BytesStart<'_>,
) -> String {
    attributes
        .iter()
        .filter(|(name, _)| {
            !element
                .attributes()
                .flatten()
                .any(|stated| stated.key.local_name().as_ref() == name.as_bytes())
        })
        .map(|(name, twips)| format!(r#" {prefix}{name}="{twips}""#))
        .collect()
}

#[cfg(test)]
#[path = "docx_page_setup_tests.rs"]
mod tests;
