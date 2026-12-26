//! Leave the link style out of the entries of a table of contents.
//!
//! Word makes each entry a link to its heading and gives its text the character style
//! `Hyperlink`. On paper it ignores that style, and `FollowedHyperlink`, in every link
//! inside the result of a `TOC` field, so an entry looks like its `TOC n` style says.
//! Direct formatting stays, and so do other character styles, also those based on
//! `Hyperlink`. Measured in Word for Mac 16.118 (issue #2983).

use std::ops::Range;

use quick_xml::Reader;
use quick_xml::events::Event;

use super::xml_util::{OOXML_XML_VERSION, decode_general_ref, get_attr_str};

/// The built-in styles of links, by the name that a localized Word keeps too.
const LINK_STYLE_NAMES: [&str; 2] = ["Hyperlink", "FollowedHyperlink"];

#[derive(Clone, Copy, PartialEq)]
enum FieldKind {
    Contents,
    Link,
    Other,
}

struct OpenField {
    instruction: String,
    /// What the field is, once its result has begun.
    result_of: Option<FieldKind>,
}

/// The IDs of the link styles in `styles_xml`.
pub(super) fn link_style_ids(styles_xml: &str) -> Vec<String> {
    let mut reader = Reader::from_str(styles_xml);
    let mut ids: Vec<String> = Vec::new();
    let mut style_id: Option<String> = None;
    loop {
        match reader.read_event() {
            Ok(Event::Start(element) | Event::Empty(element)) => {
                match element.local_name().as_ref() {
                    b"style" => style_id = get_attr_str(&element, b"styleId"),
                    b"name"
                        if get_attr_str(&element, b"val").is_some_and(|name| {
                            LINK_STYLE_NAMES
                                .iter()
                                .any(|link| name.eq_ignore_ascii_case(link))
                        }) =>
                    {
                        ids.extend(style_id.take());
                    }
                    _ => {}
                }
            }
            Ok(Event::Eof) | Err(_) => return ids,
            _ => {}
        }
    }
}

/// `xml` without the styles `link_styles` on the links inside contents fields, or `None`
/// when it has none or is not well-formed, which is left for docx-rs to report.
pub(super) fn without_link_styles(xml: &str, link_styles: &[String]) -> Option<String> {
    if link_styles.is_empty() || !xml.contains("TOC") || !xml.contains("rStyle") {
        return None;
    }
    // The reader does not count a byte order mark in its positions.
    let (byte_order_mark, xml) = xml.split_at(xml.len() - xml.trim_start_matches('\u{FEFF}').len());
    let mut reader = Reader::from_str(xml);
    let mut written = String::new();
    let mut copied: usize = 0;
    let mut fields: Vec<OpenField> = Vec::new();
    let mut open_links: usize = 0;
    let mut in_instruction = false;
    loop {
        let start: usize = reader.buffer_position() as usize;
        match reader.read_event().ok()? {
            Event::Start(element) => match element.local_name().as_ref() {
                b"hyperlink" => open_links += 1,
                b"instrText" => in_instruction = true,
                b"fldChar" => read_field_character(&mut fields, &element),
                _ => {}
            },
            Event::Empty(element) => match element.local_name().as_ref() {
                b"fldChar" => read_field_character(&mut fields, &element),
                b"rStyle"
                    if is_link_in_contents(&fields, open_links)
                        && get_attr_str(&element, b"val")
                            .is_some_and(|style| link_styles.contains(&style)) =>
                {
                    let range: Range<usize> = start..reader.buffer_position() as usize;
                    written.push_str(xml.get(copied..range.start)?);
                    copied = range.end;
                }
                _ => {}
            },
            Event::End(element) => match element.local_name().as_ref() {
                b"hyperlink" => open_links = open_links.saturating_sub(1),
                b"instrText" => in_instruction = false,
                _ => {}
            },
            Event::Text(text) if in_instruction => {
                if let (Some(field), Ok(text)) =
                    (fields.last_mut(), text.xml_content(OOXML_XML_VERSION))
                {
                    field.instruction.push_str(&text);
                }
            }
            Event::GeneralRef(reference) if in_instruction => {
                if let (Some(field), Some(text)) =
                    (fields.last_mut(), decode_general_ref(&reference))
                {
                    field.instruction.push_str(&text);
                }
            }
            Event::Eof => break,
            _ => {}
        }
    }
    if copied == 0 {
        return None;
    }
    written.push_str(xml.get(copied..)?);
    Some(format!("{byte_order_mark}{written}"))
}

fn read_field_character(fields: &mut Vec<OpenField>, element: &quick_xml::events::BytesStart<'_>) {
    match get_attr_str(element, b"fldCharType").as_deref() {
        Some("begin") => fields.push(OpenField {
            instruction: String::new(),
            result_of: None,
        }),
        Some("separate") => {
            if let Some(field) = fields.last_mut() {
                let keyword: &str = field.instruction.split_whitespace().next().unwrap_or("");
                field.result_of = Some(if keyword.eq_ignore_ascii_case("TOC") {
                    FieldKind::Contents
                } else if keyword.eq_ignore_ascii_case("HYPERLINK") {
                    FieldKind::Link
                } else {
                    FieldKind::Other
                });
            }
        }
        Some("end") => {
            fields.pop();
        }
        _ => {}
    }
}

fn is_link_in_contents(fields: &[OpenField], open_links: usize) -> bool {
    let is_in = |kind: FieldKind| fields.iter().any(|field| field.result_of == Some(kind));
    is_in(FieldKind::Contents) && (open_links > 0 || is_in(FieldKind::Link))
}

#[cfg(test)]
#[path = "docx_contents_links_tests.rs"]
mod tests;
