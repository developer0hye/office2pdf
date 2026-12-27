use crate::parser::xml_util::OOXML_XML_VERSION;
use std::cell::Cell;

use super::paragraph_cursor::hides_its_drawings;
use crate::ir::WrapMode;

/// How the text runs around the drawings of a story.
pub(in super::super) struct WrapContext {
    /// One entry per `w:drawing`, in document order.
    wraps: Vec<WrapMode>,
    cursor: Cell<usize>,
}

impl WrapContext {
    pub(in super::super) fn empty() -> Self {
        Self {
            wraps: Vec::new(),
            cursor: Cell::new(0),
        }
    }

    /// Advance once for every docx-rs `Drawing`, whatever it holds: one that goes by without
    /// it would leave its entry to the next drawing (issue #2315).
    pub(in super::super) fn consume_next(&self) -> WrapMode {
        let index = self.cursor.get();
        self.cursor.set(index + 1);
        self.wraps.get(index).copied().unwrap_or(WrapMode::None)
    }

    /// Step past drawings that another path converts.
    pub(in super::super) fn skip(&self, drawings: usize) {
        self.cursor.set(self.cursor.get() + drawings);
    }
}

pub(in super::super) fn build_wrap_context_from_xml(doc_xml: Option<&str>) -> WrapContext {
    WrapContext {
        wraps: doc_xml.map(scan_drawing_wraps).unwrap_or_default(),
        cursor: Cell::new(0),
    }
}

pub(super) fn extract_vml_wrap_mode_from_element(
    element: &quick_xml::events::BytesStart<'_>,
) -> Option<WrapMode> {
    for attribute in element.attributes().flatten() {
        if attribute.key.local_name().as_ref() != b"type" {
            continue;
        }

        let value = std::str::from_utf8(attribute.value.as_ref()).ok()?;
        return match value {
            "square" => Some(WrapMode::Square),
            "none" => Some(WrapMode::None),
            "tight" | "through" => Some(WrapMode::Tight),
            "topAndBottom" | "top-and-bottom" => Some(WrapMode::TopAndBottom),
            _ => None,
        };
    }

    None
}

/// One open `w:drawing` of [`scan_drawing_wraps`].
struct OpenDrawing {
    /// Its place among the drawings of the story.
    index: usize,
    wrap_mode: WrapMode,
    behind_doc: bool,
}

/// The wrap of every `w:drawing`; an inline one has [`WrapMode::None`].
fn scan_drawing_wraps(xml: &str) -> Vec<WrapMode> {
    let mut results: Vec<WrapMode> = Vec::new();
    let mut reader = quick_xml::Reader::from_str(xml);
    // A text box can hold drawings of its own.
    let mut drawings: Vec<OpenDrawing> = Vec::new();

    loop {
        match reader.read_event() {
            Ok(quick_xml::events::Event::Start(ref element)) if hides_its_drawings(element) => {
                if reader.read_to_end(element.name()).is_err() {
                    break;
                }
            }
            Ok(quick_xml::events::Event::Start(ref element))
                if element.local_name().as_ref() == b"drawing" =>
            {
                drawings.push(OpenDrawing {
                    index: results.len(),
                    wrap_mode: WrapMode::None,
                    behind_doc: false,
                });
                results.push(WrapMode::None);
            }
            Ok(quick_xml::events::Event::Start(ref element))
            | Ok(quick_xml::events::Event::Empty(ref element)) => {
                let Some(drawing) = drawings.last_mut() else {
                    continue;
                };
                match element.local_name().as_ref() {
                    b"anchor" => {
                        drawing.behind_doc = element.attributes().flatten().any(|attribute| {
                            attribute.key.local_name().as_ref() == b"behindDoc"
                                && attribute
                                    .normalized_value(OOXML_XML_VERSION)
                                    .is_ok_and(|value| value == "1" || value == "true")
                        });
                    }
                    b"wrapSquare" => drawing.wrap_mode = WrapMode::Square,
                    b"wrapTight" | b"wrapThrough" => drawing.wrap_mode = WrapMode::Tight,
                    b"wrapTopAndBottom" => drawing.wrap_mode = WrapMode::TopAndBottom,
                    b"wrapNone" => drawing.wrap_mode = WrapMode::None,
                    _ => {}
                }
            }
            Ok(quick_xml::events::Event::End(ref element))
                if element.local_name().as_ref() == b"drawing" =>
            {
                if let Some(drawing) = drawings.pop() {
                    results[drawing.index] = if drawing.behind_doc {
                        WrapMode::Behind
                    } else {
                        drawing.wrap_mode
                    };
                }
            }
            Ok(quick_xml::events::Event::Eof) | Err(_) => break,
            _ => {}
        }
    }

    results
}
