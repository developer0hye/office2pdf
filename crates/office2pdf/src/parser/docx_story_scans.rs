//! The XML scanned for the tables, groups and text boxes of a header or footer.
//!
//! docx-rs drops many properties, so the converter takes them from scans of the raw XML
//! (`DocxConversionContext`): one entry for each paragraph, run, table or drawing, handed
//! out in the order in which these are converted. Most of the scans read what is in a
//! `w:body`, and a header or footer has none. Only the picture scan reads the whole
//! part. The other scans get bodies containing just the tables, groups or text boxes
//! that will consume their entries.

use std::ops::Range;

use quick_xml::events::Event;
use quick_xml::name::{Namespace, PrefixDeclaration};
use quick_xml::reader::NsReader;

/// Each table of the story in a body of its own, for the story's paragraphs stand between
/// them.
pub(super) fn story_tables(story_xml: &str) -> String {
    let story_xml: &str = without_byte_order_mark(story_xml);
    let mut reader = NsReader::from_str(story_xml);
    let mut bodies = String::new();
    loop {
        let start: usize = reader.buffer_position() as usize;
        let element = match reader.read_event() {
            Ok(Event::Start(element)) => element,
            Ok(Event::Eof) | Err(_) => return bodies,
            Ok(_) => continue,
        };
        let is_table: bool = element.local_name().as_ref() == b"tbl";
        // The tables in a paragraph are those of its text boxes.
        if !is_table && element.local_name().as_ref() != b"p" {
            continue;
        }
        let opening: String = body_start_tag(&reader);
        if reader.read_to_end(element.name()).is_err() {
            return bodies;
        }
        if is_table {
            bodies.push_str(&opening);
            bodies.push_str(&story_xml[start..reader.buffer_position() as usize]);
            bodies.push_str("</w:body>");
        }
    }
}

/// The part of a story at `content`, which is what a `w:txbxContent` holds, in a body.
pub(super) fn text_box_content(story_xml: &str, content: Range<usize>) -> String {
    let story_xml = without_byte_order_mark(story_xml);
    let opening = body_start_at(&mut NsReader::from_str(story_xml), content.start);
    let content = story_xml.get(content).unwrap_or_default();
    format!("{opening}{content}</w:body>")
}

/// Groups of each kind arrive in story order and share a scan. An inline group
/// keeps its `wp:inline` for the room it takes on the line. An anchored group
/// leaves off the anchor because the story frame already places it.
pub(super) fn group_drawings(
    story_xml: &str,
    contents: impl Iterator<Item = Range<usize>>,
) -> String {
    let story_xml = without_byte_order_mark(story_xml);
    let mut reader = NsReader::from_str(story_xml);
    let mut bodies = String::new();
    for range in contents {
        bodies.push_str(&body_start_at(&mut reader, range.start));
        bodies.push_str("<w:drawing>");
        bodies.push_str(story_xml.get(range).unwrap_or_default());
        bodies.push_str("</w:drawing></w:body>");
    }
    bodies
}

fn body_start_at(reader: &mut NsReader<&[u8]>, position: usize) -> String {
    while (reader.buffer_position() as usize) < position {
        if matches!(reader.read_event(), Ok(Event::Eof) | Err(_)) {
            break;
        }
    }
    body_start_tag(reader)
}

/// `quick_xml` does not count a byte order mark in its positions.
fn without_byte_order_mark(xml: &str) -> &str {
    xml.trim_start_matches('\u{FEFF}')
}

/// The start tag of a body with the namespaces that apply where `reader` is. A story
/// declares most of them at its root.
fn body_start_tag(reader: &NsReader<&[u8]>) -> String {
    let mut tag = String::from("<w:body");
    for (prefix, Namespace(uri)) in reader.resolver().bindings() {
        let uri = String::from_utf8_lossy(uri);
        let name: String = match prefix {
            PrefixDeclaration::Default => "xmlns".to_string(),
            PrefixDeclaration::Named(prefix) => {
                format!("xmlns:{}", String::from_utf8_lossy(prefix))
            }
        };
        tag.push_str(&format!(r#" {name}="{uri}""#));
    }
    tag.push('>');
    tag
}

#[cfg(test)]
mod tests {
    use super::*;

    const ROOT: &str = r#"<w:hdr xmlns:w="urn:w" xmlns:pic="urn:pic">"#;
    const BODY: &str = r#"<w:body xmlns:w="urn:w" xmlns:pic="urn:pic">"#;

    #[test]
    fn keeps_the_tables_and_leaves_the_paragraphs_out() {
        let first = "<w:tbl><w:tr><w:tc><w:p><w:r><w:t>1</w:t></w:r></w:p></w:tc></w:tr></w:tbl>";
        let second = "<w:tbl><w:tr><w:tc><w:tbl><w:tr/></w:tbl><w:p/></w:tc></w:tr></w:tbl>";
        let xml = format!(
            "{ROOT}<w:p><w:r><w:txbxContent><w:tbl><w:tr/></w:tbl></w:txbxContent></w:r></w:p>\
             {first}<w:p/><w:sdt><w:sdtContent>{second}</w:sdtContent></w:sdt></w:hdr>"
        );
        assert_eq!(
            story_tables(&xml),
            format!("{BODY}{first}</w:body>{BODY}{second}</w:body>")
        );
        assert_eq!(story_tables(&format!("\u{FEFF}{xml}")), story_tables(&xml));
        assert_eq!(story_tables(""), "");
    }

    #[test]
    fn gives_the_content_of_a_box_the_namespaces_declared_around_it() {
        let xml = format!(
            r#"{ROOT}<w:p><w:r xmlns:pic="urn:other" xmlns:a="urn:a"><w:txbxContent><w:p/></w:txbxContent></w:r></w:p></w:hdr>"#
        );
        let start: usize = xml.find("<w:p/>").unwrap();
        let expected =
            r#"<w:body xmlns:w="urn:w" xmlns:pic="urn:other" xmlns:a="urn:a"><w:p/></w:body>"#;
        assert_eq!(text_box_content(&xml, start..start + 6), expected);
        assert_eq!(
            text_box_content(&format!("\u{FEFF}{xml}"), start..start + 6),
            expected
        );
    }
}
