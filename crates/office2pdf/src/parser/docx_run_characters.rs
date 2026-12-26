//! Write the characters that Word states as elements of a run as text.
//!
//! Beside the `w:t` elements of a run stand `w:sym`, a glyph of a symbol font,
//! `w:noBreakHyphen` and `w:softHyphen`. docx-rs has no node for the hyphens, and
//! nothing read the one for the symbol, so all were missing from the page (issues
//! #2431 and #2947). [`as_text`] puts a `w:t` in their place before docx-rs and
//! the raw-XML scans read the part. They then reach the page in every place that
//! other text does.
//!
//! The hyphens that Unicode has for the same purposes mean something else to
//! Word for Mac 16.118.1. In a `w:t` it draws both U+2011 and U+00AD as a hyphen
//! at which no line ends, so both are written like a `w:noBreakHyphen`. In a font
//! with a glyph for it, such as Times New Roman, Word keeps U+2011 in the text of
//! the PDF, which this does not follow.

use std::ops::Range;

use quick_xml::Reader;
use quick_xml::escape::escape;
use quick_xml::events::{BytesStart, Event};

use super::xml_util::get_attr_str;
use crate::render::word_text_layer::{NO_BREAK_HYPHEN, SOFT_HYPHEN};
use crate::symbol_fonts::symbol_character;

/// The characters that Word draws as a hyphen at which no line ends.
const DRAWN_HYPHENS: [char; 2] = ['\u{2011}', '\u{AD}'];

/// An open `w:r`.
pub(super) struct OpenRun<'a> {
    /// Its start tag and its `w:rPr`, empty for a run without one.
    pub(super) tag: &'a str,
    pub(super) properties: &'a str,
    /// How many elements are open inside it.
    pub(super) depth: usize,
}

/// `xml` with the character elements of its runs written as text, or `None` when
/// it has none or is not well-formed, which is left for docx-rs to report.
pub(super) fn as_text(xml: &str) -> Option<String> {
    if !["noBreakHyphen", "softHyphen", "sym "]
        .iter()
        .any(|element| xml.contains(element))
        && !xml.contains(DRAWN_HYPHENS)
    {
        return None;
    }
    // The reader does not count a byte order mark in its positions.
    let (byte_order_mark, xml) = xml.split_at(xml.len() - xml.trim_start_matches('\u{FEFF}').len());
    let mut reader = Reader::from_str(xml);
    let mut written = String::new();
    let mut copied: usize = 0;
    // The prefix of the root element, with its colon: that of WordprocessingML.
    let mut word: Option<&str> = None;
    let mut runs: Vec<OpenRun<'_>> = Vec::new();
    // Whether each open field is still in its instruction, which is not shown.
    let mut fields: Vec<bool> = Vec::new();
    loop {
        let start: usize = reader.buffer_position() as usize;
        let event: Event<'_> = reader.read_event().ok()?;
        let (element, is_empty) = match &event {
            Event::Start(element) => (element, false),
            Event::Empty(element) => (element, true),
            Event::End(element) => {
                if let Some(run) = runs.last_mut() {
                    if run.depth > 0 {
                        run.depth -= 1;
                    } else if is_word(element.name().as_ref(), word?, b"r") {
                        runs.pop();
                    }
                }
                continue;
            }
            Event::Text(_) if !runs.is_empty() && !fields.contains(&true) => {
                let range: Range<usize> = start..reader.buffer_position() as usize;
                let text: &str = xml.get(range.clone())?;
                if text.contains(DRAWN_HYPHENS) {
                    written.push_str(xml.get(copied..range.start)?);
                    written.push_str(&text.replace(DRAWN_HYPHENS, NO_BREAK_HYPHEN));
                    copied = range.end;
                }
                continue;
            }
            Event::Eof => break,
            _ => continue,
        };
        let name = element.name();
        let word: &str = match word {
            Some(prefix) => prefix,
            None => {
                let length: usize = name.as_ref().len() - element.local_name().as_ref().len();
                word.insert(xml.get(start + 1..start + 1 + length)?)
            }
        };
        // An equation has runs of its own, whose text is not the paragraph's.
        if matches!(element.local_name().as_ref(), b"oMath" | b"oMathPara") {
            if !is_empty {
                reader.read_to_end(name).ok()?;
            }
            continue;
        }
        if is_word(name.as_ref(), word, b"r") {
            if !is_empty {
                runs.push(OpenRun {
                    tag: xml.get(start..reader.buffer_position() as usize)?,
                    properties: "",
                    depth: 0,
                });
            }
            continue;
        }
        let Some(run) = runs.last_mut() else {
            continue;
        };
        let is_child: bool = run.depth == 0;
        let is_properties: bool = is_child && is_word(name.as_ref(), word, b"rPr");
        let hyphen: Option<&str> = if !is_child {
            None
        } else if is_word(name.as_ref(), word, b"noBreakHyphen") {
            Some(NO_BREAK_HYPHEN)
        } else if is_word(name.as_ref(), word, b"softHyphen") {
            Some(SOFT_HYPHEN)
        } else {
            None
        };
        let is_symbol: bool = is_child && is_word(name.as_ref(), word, b"sym");
        if !(is_properties || hyphen.is_some() || is_symbol) {
            if is_child && is_word(name.as_ref(), word, b"fldChar") {
                match get_attr_str(element, b"fldCharType").as_deref() {
                    Some("begin") => fields.push(true),
                    Some("separate") => {
                        if let Some(in_instruction) = fields.last_mut() {
                            *in_instruction = false;
                        }
                    }
                    Some("end") => {
                        fields.pop();
                    }
                    _ => {}
                }
            }
            run.depth += usize::from(!is_empty);
            continue;
        }
        if !is_empty {
            reader.read_to_end(name).ok()?;
        }
        let range: Range<usize> = start..reader.buffer_position() as usize;
        if is_properties {
            run.properties = xml.get(range)?;
            continue;
        }
        if fields.contains(&true) {
            continue;
        }
        // At the end of a line of its own, Typst would draw one that Word does not.
        if hyphen == Some(SOFT_HYPHEN) && !text_follows_on_line(xml.get(range.end..)?, word) {
            continue;
        }
        let text: String = if let Some(hyphen) = hyphen {
            format!("<{word}t>{hyphen}</{word}t>")
        } else {
            let Some(symbol) = symbol_run(element, word, run) else {
                continue;
            };
            format!(
                "</{word}r>{symbol}{tag}{properties}",
                tag = run.tag,
                properties = run.properties,
            )
        };
        written.push_str(xml.get(copied..range.start)?);
        written.push_str(&text);
        copied = range.end;
    }
    if copied == 0 {
        return None;
    }
    written.push_str(xml.get(copied..)?);
    Some(format!("{byte_order_mark}{written}"))
}

/// Whether text comes before the end of the paragraph, a line break, a tab or a
/// drawing in `rest`, which starts inside a run.
fn text_follows_on_line(rest: &str, word: &str) -> bool {
    let end_of_paragraph: String = format!("/{word}p");
    rest.split('<')
        .skip(1)
        .find_map(|tag| {
            let name: &str = tag.split([' ', '\t', '\r', '\n', '/', '>']).next()?;
            if tag.starts_with(&end_of_paragraph) && tag[end_of_paragraph.len()..].starts_with('>')
            {
                return Some(false);
            }
            match name.strip_prefix(word)? {
                "t" | "sym" | "noBreakHyphen" => Some(true),
                "br" | "cr" | "tab" | "ptab" | "drawing" | "pict" | "object" => Some(false),
                _ => None,
            }
        })
        .unwrap_or(false)
}

/// Whether the qualified `name` is `local_name` with the prefix `word`.
pub(super) fn is_word(name: &[u8], word: &str, local_name: &[u8]) -> bool {
    name.strip_prefix(word.as_bytes()) == Some(local_name)
}

/// A run with the character of the `w:sym` element `symbol`, in the properties of
/// the `run` that holds it but in the font of the symbol.
fn symbol_run(symbol: &BytesStart<'_>, word: &str, run: &OpenRun<'_>) -> Option<String> {
    let font: String = get_attr_str(symbol, b"font")?;
    let code: u32 = u32::from_str_radix(get_attr_str(symbol, b"char")?.trim(), 16).ok()?;
    let character: String = symbol_character(&font, code)?.to_string();
    let attribute: String = attribute_prefix(symbol, b"font")?;
    let fonts: String = ["ascii", "hAnsi", "eastAsia", "cs"]
        .map(|script| format!(" {attribute}{script}=\"{}\"", escape(font.as_str())))
        .concat();
    Some(format!(
        "{tag}<{word}rPr><{word}rFonts{fonts}/>{properties}</{word}rPr>\
         <{word}t xml:space=\"preserve\">{character}</{word}t></{word}r>",
        tag = run.tag,
        properties = properties_without(&[b"rFonts"], run.properties)?,
        character = escape(character.as_str()),
    ))
}

/// The prefix, with its colon, of the attribute `local_name` of `element`. An attribute
/// does not take a default namespace, so it can differ from that of the element.
pub(super) fn attribute_prefix(element: &BytesStart<'_>, local_name: &[u8]) -> Option<String> {
    element.attributes().flatten().find_map(|attribute| {
        let name: &[u8] = attribute.key.as_ref();
        let prefix: &[u8] = name.strip_suffix(local_name)?;
        String::from_utf8(prefix.to_vec()).ok()
    })
}

/// The children of the `w:rPr` element `properties` except those with one of the
/// `local_names`.
pub(super) fn properties_without(local_names: &[&[u8]], properties: &str) -> Option<String> {
    let mut reader = Reader::from_str(properties);
    let mut kept = String::new();
    let mut depth: usize = 0;
    loop {
        let start: usize = reader.buffer_position() as usize;
        let event: Event<'_> = reader.read_event().ok()?;
        // The depth of the element that the event belongs to: 1 for a child.
        let own_depth: usize = match &event {
            Event::Start(_) => {
                depth += 1;
                depth - 1
            }
            Event::End(_) => {
                depth -= 1;
                depth
            }
            Event::Eof => return Some(kept),
            _ => depth,
        };
        let is_left_out: bool = own_depth == 1
            && match &event {
                Event::Start(element) | Event::Empty(element) => {
                    local_names.contains(&element.local_name().as_ref())
                }
                Event::End(element) => local_names.contains(&element.local_name().as_ref()),
                _ => false,
            };
        if own_depth > 0 && !is_left_out {
            kept.push_str(properties.get(start..reader.buffer_position() as usize)?);
        }
    }
}

#[cfg(test)]
#[path = "docx_run_characters_tests.rs"]
mod tests;
