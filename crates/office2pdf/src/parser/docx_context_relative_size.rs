//! Word's wp14 relative dimensions belong to the anchor, outside the shape's transform.
//! See MS-ODRAWXML section 2.18 and references/docx-relative-box-size.md.

use std::collections::HashMap;

use quick_xml::NsReader;
use quick_xml::events::{BytesStart, Event};
use quick_xml::name::{Namespace, ResolveResult::Bound};

use crate::ir::{FrameAnchor, Margins, PageSize};
use crate::parser::xml_util::{OOXML_XML_VERSION, event_text};

const WP: Namespace<'_> =
    Namespace(b"http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing");
const WP14: Namespace<'_> =
    Namespace(b"http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing");

#[derive(Debug, Default, Clone, Copy)]
pub(in super::super) struct RelativeBoxSize {
    width: Option<(FrameAnchor, f64)>,
    height: Option<(FrameAnchor, f64)>,
}

impl RelativeBoxSize {
    pub(in super::super) fn is_set(self) -> bool {
        self.width.is_some() || self.height.is_some()
    }

    pub(in super::super) fn resolve(
        self,
        (page, margins): (PageSize, Margins),
        fixed_height: bool,
    ) -> (Option<f64>, Option<f64>) {
        let width = self.width.and_then(|(reference, ratio)| {
            let span = reference
                .page_span(page.width, margins.left, margins.right)
                .1;
            (span > 0.0).then_some(span * ratio)
        });
        // Only fixed, unlinked boxes have a text clip to resize. Preserve the
        // stored height for growing and linked boxes even with a pctHeight.
        let height = self
            .height
            .filter(|_| fixed_height)
            .and_then(|(reference, ratio)| {
                let span = reference
                    .page_span(page.height, margins.top, margins.bottom)
                    .1;
                (span > 0.0).then_some(span * ratio)
            });
        (width, height)
    }
}

/// Key by the start of `wp:anchor` so that a picture, hidden run or group skipped
/// by one of the two text-box scans cannot move a percentage to the next box.
pub(in super::super) fn scan_relative_sizes(xml: &str) -> HashMap<usize, RelativeBoxSize> {
    let mut sizes = HashMap::new();
    if !xml.contains("sizeRel") {
        return sizes;
    }
    let started = std::time::Instant::now();
    let mut reader = NsReader::from_str(xml);
    loop {
        let start = reader.buffer_position() as usize;
        match reader.read_resolved_event() {
            Ok((Bound(WP), Event::Start(element)))
                if element.local_name().as_ref() == b"anchor" =>
            {
                let mut size = RelativeBoxSize::default();
                if read_anchor(&mut reader, &mut size).is_err() {
                    break;
                }
                if size.is_set() {
                    sizes.insert(start, size);
                }
            }
            Ok((_, Event::Eof)) | Err(_) => break,
            _ => {}
        }
    }
    tracing::debug!(
        anchors = sizes.len(),
        elapsed_us = started.elapsed().as_micros(),
        "scanned DOCX relative drawing sizes"
    );
    sizes
}

fn read_anchor(reader: &mut NsReader<&[u8]>, size: &mut RelativeBoxSize) -> quick_xml::Result<()> {
    loop {
        match reader.read_resolved_event()? {
            (Bound(WP14), Event::Start(e)) if e.local_name().as_ref() == b"sizeRelH" => {
                size.width = dimension(reader, &e, true)?;
            }
            (Bound(WP14), Event::Start(e)) if e.local_name().as_ref() == b"sizeRelV" => {
                size.height = dimension(reader, &e, false)?;
            }
            (_, Event::Start(e)) => {
                reader.read_to_end(e.name())?;
            }
            (_, Event::End(_) | Event::Eof) => return Ok(()),
            _ => {}
        }
    }
}

fn dimension(
    reader: &mut NsReader<&[u8]>,
    element: &BytesStart<'_>,
    horizontal: bool,
) -> quick_xml::Result<Option<(FrameAnchor, f64)>> {
    let reference = element
        .try_get_attribute("relativeFrom")?
        .and_then(|a| {
            a.normalized_value(OOXML_XML_VERSION)
                .ok()
                .map(|s| s.into_owned())
        })
        .and_then(|name| match (name.as_str(), horizontal) {
            ("page" | "margin", _)
            | ("leftMargin" | "rightMargin", true)
            | ("topMargin" | "bottomMargin", false) => Some(super::anchor::frame_anchor(&name)),
            // TODO(#3218): a binding edge can change sides after pagination.
            _ => None,
        });
    let expected: &[u8] = if horizontal {
        b"pctWidth"
    } else {
        b"pctHeight"
    };
    let mut ratio = None;
    loop {
        match reader.read_resolved_event()? {
            (Bound(WP14), Event::Start(e)) if e.local_name().as_ref() == expected => {
                ratio = percentage(reader)?;
            }
            (_, Event::Start(e)) => {
                reader.read_to_end(e.name())?;
            }
            (_, Event::End(_)) => return Ok(reference.zip(ratio)),
            (_, Event::Eof) => return Ok(None),
            _ => {}
        }
    }
}

/// The value can be split by character references or CDATA. Reject a
/// malformed child without consuming the next dimension.
fn percentage(reader: &mut NsReader<&[u8]>) -> quick_xml::Result<Option<f64>> {
    let mut value = String::new();
    let mut valid = true;
    loop {
        match reader.read_event()? {
            Event::End(_) => {
                return Ok(if valid {
                    positive_ratio(value.trim())
                } else {
                    None
                });
            }
            Event::Eof => return Ok(None),
            Event::Start(e) => {
                reader.read_to_end(e.name())?;
                valid = false;
            }
            Event::Comment(_) | Event::PI(_) => {}
            event => match event_text(&event) {
                Some(text) => value.push_str(&text),
                None => valid = false,
            },
        }
    }
}

fn positive_ratio(value: &str) -> Option<f64> {
    // A zero paired with a nonzero dimension leaves this axis at wp:extent.
    let ratio = match value.strip_suffix('%') {
        Some(percent) => {
            // ST_PositivePercentage allows decimal digits with an optional
            // fraction. Rust also parses exponents and a trailing dot.
            if percent
                .split('.')
                .any(|s| s.is_empty() || !s.bytes().all(|b| b.is_ascii_digit()))
            {
                return None;
            }
            percent.parse::<f64>().ok()? / 100.0
        }
        None => f64::from(value.parse::<i32>().ok()?) / 100_000.0,
    };
    (ratio > 0.0 && ratio <= f64::from(i32::MAX) / 100_000.0).then_some(ratio)
}
