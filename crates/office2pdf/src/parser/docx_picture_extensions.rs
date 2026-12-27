//! Leave out the extensions that docx-rs reads as the size of a picture.
//!
//! The size of a picture is the `a:ext` of its `a:xfrm`. An entry of an `a:extLst` is an
//! `a:ext` too, but holds a `uri` and no size. docx-rs takes the last `a:ext` of a
//! `pic:pic`, whichever it is, so an entry after the `a:xfrm` left the picture without a
//! size and it filled the text column (issue #2435). Word writes such an entry, the
//! `a14:shadowObscured`, for many cropped pictures. Nothing reads these entries, so
//! [`without_later_extensions`] takes them out before docx-rs reads the part.
//!
//! TODO(docx-rs reads any `a:ext`): this can go once its picture reader takes only the
//! `a:ext` of the `a:xfrm`.

use std::ops::Range;

use quick_xml::Reader;
use quick_xml::events::Event;

/// The part `xml` without the extension lists that follow the size of a picture, or
/// `None` when it has none or is not well-formed, which is left for docx-rs to report.
pub(super) fn without_later_extensions(xml: &str) -> Option<String> {
    if !xml.contains("extLst") {
        return None;
    }
    // The reader does not count a byte order mark in its positions.
    let (byte_order_mark, xml) = xml.split_at(xml.len() - xml.trim_start_matches('\u{FEFF}').len());
    let mut reader = Reader::from_str(xml);
    let mut removed: Vec<Range<usize>> = Vec::new();
    // The extension lists since the size of the open picture, or since its start.
    let mut picture: Option<Vec<Range<usize>>> = None;
    let mut in_transform: bool = false;
    loop {
        let start: usize = reader.buffer_position() as usize;
        let event: Event<'_> = reader.read_event().ok()?;
        let name = match &event {
            Event::Start(element) | Event::Empty(element) => element.name(),
            Event::End(element) => element.name(),
            Event::Eof => break,
            _ => continue,
        };
        match (&event, name.local_name().as_ref(), &mut picture) {
            (Event::Start(_), b"pic", None) => picture = Some(Vec::new()),
            (Event::End(_), b"pic", Some(lists)) => {
                removed.append(lists);
                picture = None;
            }
            (Event::Start(_), b"extLst", Some(lists)) => {
                reader.read_to_end(name).ok()?;
                lists.push(start..reader.buffer_position() as usize);
            }
            (Event::Start(_), b"xfrm", Some(_)) => in_transform = true,
            (Event::End(_), b"xfrm", _) => in_transform = false,
            // The size comes after these lists and takes their place in docx-rs.
            (Event::Start(_) | Event::Empty(_), b"ext", Some(lists)) if in_transform => {
                lists.clear();
            }
            _ => {}
        }
    }
    if removed.is_empty() {
        return None;
    }
    let mut written = String::from(byte_order_mark);
    let mut copied: usize = 0;
    for list in removed {
        written.push_str(xml.get(copied..list.start)?);
        copied = list.end;
    }
    written.push_str(xml.get(copied..)?);
    Some(written)
}

#[cfg(test)]
#[path = "docx_picture_extensions_tests.rs"]
mod tests;
