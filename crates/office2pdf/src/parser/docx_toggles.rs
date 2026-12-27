//! The toggle properties of Word: a run has one or not depending on the styles of its table,
//! its paragraph and its own, which each turn it around (ISO 29500-1 17.7.3).
//!
//! docx-rs lays one style over the other instead, so [`super::docx_hidden_text`] and
//! [`super::docx_small_capitals`] settle theirs on the XML, before docx-rs reads it. The
//! tools to do so are here too.

use std::cmp::Reverse;
use std::collections::HashMap;
use std::ops::Range;

use quick_xml::Reader;
use quick_xml::events::{BytesStart, Event};

use super::docx_run_characters::is_word;
use super::xml_util::get_attr_str;

/// What stands in place of a range of a part.
pub(super) type Edit = (Range<usize>, String);

/// `xml` with the edits that `find` makes, or `None` when there are none.
pub(super) fn rewrite(xml: &str, find: impl FnOnce(&str) -> Option<Vec<Edit>>) -> Option<String> {
    // The reader does not count a byte order mark in its positions.
    let (byte_order_mark, xml) = xml.split_at(xml.len() - xml.trim_start_matches('\u{FEFF}').len());
    let mut edits: Vec<Edit> = find(xml)?;
    if edits.is_empty() {
        return None;
    }
    // What is inserted at the start of a removed range comes before it, and an outer range
    // before the ones in it, which go with it.
    edits.sort_by_key(|(range, _)| (range.start, !range.is_empty(), Reverse(range.end)));
    let mut written = String::from(byte_order_mark);
    let mut copied: usize = 0;
    for (range, text) in edits {
        if range.start < copied {
            continue;
        }
        written.push_str(xml.get(copied..range.start)?);
        written.push_str(&text);
        copied = range.end;
    }
    written.push_str(xml.get(copied..)?);
    Some(written)
}

/// An element of a part: its tag, and where it stands.
pub(super) struct Element<'a> {
    pub(super) tag: BytesStart<'a>,
    pub(super) range: Range<usize>,
}

impl Element<'_> {
    pub(super) fn is(&self, local_name: &[u8]) -> bool {
        self.tag.local_name().as_ref() == local_name
    }

    pub(super) fn value(&self) -> Option<String> {
        get_attr_str(&self.tag, b"val")
    }

    /// The element with only the value `value`.
    pub(super) fn with_value(&self, value: &str) -> Option<Edit> {
        let attribute = self
            .tag
            .attributes()
            .flatten()
            .find(|attribute| attribute.key.local_name().as_ref() == b"val")?;
        Some((
            self.range.clone(),
            format!(
                "<{} {}=\"{value}\"/>",
                std::str::from_utf8(self.tag.name().as_ref()).ok()?,
                std::str::from_utf8(attribute.key.as_ref()).ok()?,
            ),
        ))
    }
}

/// The elements directly in the element at `range` of `xml`.
pub(super) fn children<'a>(xml: &'a str, range: &Range<usize>) -> Option<Vec<Element<'a>>> {
    let mut reader = Reader::from_str(xml.get(range.clone())?);
    let mut children: Vec<Element<'a>> = Vec::new();
    let mut is_inside: bool = false;
    loop {
        let start: usize = reader.buffer_position() as usize;
        let tag: BytesStart<'a> = match reader.read_event().ok()? {
            Event::Start(_) if !is_inside => {
                is_inside = true;
                continue;
            }
            Event::Start(tag) => {
                reader.read_to_end(tag.name()).ok()?;
                tag
            }
            Event::Empty(tag) if is_inside => tag,
            Event::Empty(_) | Event::End(_) | Event::Eof => return Some(children),
            _ => continue,
        };
        children.push(Element {
            tag,
            range: range.start + start..range.start + reader.buffer_position() as usize,
        });
    }
}

/// What a `w:rPr` says about a toggle property.
#[derive(Default)]
pub(super) struct RunProperties {
    pub(super) character_style: Option<String>,
    /// The value it states itself.
    pub(super) value: Option<bool>,
    /// Where it states one.
    pub(super) stated: Vec<Range<usize>>,
}

impl RunProperties {
    /// The `w:rPr` at `range` of `xml`. `property` is the name of the toggle property.
    pub(super) fn read(xml: &str, range: &Range<usize>, property: &str) -> Option<Self> {
        let mut properties = Self::default();
        for child in children(xml, range)? {
            if child.is(b"rStyle") {
                properties.character_style = child.value();
            } else if child.is(property.as_bytes()) {
                properties.value = Some(is_on(&child));
                properties.stated.push(child.range);
            }
        }
        Some(properties)
    }
}

fn is_on(toggle: &Element<'_>) -> bool {
    !matches!(toggle.value().as_deref(), Some("0" | "false" | "off"))
}

/// What the styles of a document say about a toggle property, each with what it inherits.
#[derive(Default)]
pub(super) struct Styles {
    /// The value of the document defaults.
    default: bool,
    default_paragraph_style: Option<String>,
    paragraph: HashMap<String, Style>,
    character: HashMap<String, Style>,
    pub(super) table: HashMap<String, Style>,
}

#[derive(Default, Clone)]
pub(super) struct Style {
    based_on: Option<String>,
    value: Option<bool>,
    /// Whether it is a table style that toggles the text of some cells only.
    pub(super) varies: bool,
    pub(super) numbers: bool,
}

impl Styles {
    /// The styles part `xml`. `property` is the name of the toggle property.
    pub(super) fn read(xml: &str, property: &str) -> Option<Self> {
        let xml: &str = xml.trim_start_matches('\u{FEFF}');
        let mut styles = Self::default();
        for child in children(xml, &(0..xml.len()))? {
            if child.is(b"docDefaults") {
                for default in children(xml, &child.range)? {
                    if default.is(b"rPrDefault") {
                        for properties in children(xml, &default.range)? {
                            styles.default = RunProperties::read(xml, &properties.range, property)?
                                .value
                                == Some(true);
                        }
                    }
                }
            } else if child.is(b"style") {
                styles.add(xml, &child, property)?;
            }
        }
        for family in [
            &mut styles.paragraph,
            &mut styles.character,
            &mut styles.table,
        ] {
            inherit(family);
        }
        Some(styles)
    }

    fn add(&mut self, xml: &str, element: &Element<'_>, property: &str) -> Option<()> {
        let Some(id) = get_attr_str(&element.tag, b"styleId") else {
            return Some(());
        };
        let family: &mut HashMap<String, Style> =
            match get_attr_str(&element.tag, b"type").as_deref() {
                Some("character") => &mut self.character,
                Some("table") => &mut self.table,
                Some("numbering") => return Some(()),
                _ => {
                    let is_default: Option<String> = get_attr_str(&element.tag, b"default");
                    if matches!(is_default.as_deref(), Some("1" | "true" | "on")) {
                        self.default_paragraph_style = Some(id.clone());
                    }
                    &mut self.paragraph
                }
            };
        let mut style = Style::default();
        for child in children(xml, &element.range)? {
            if child.is(b"basedOn") {
                style.based_on = child.value();
            } else if child.is(b"rPr") {
                style.value = RunProperties::read(xml, &child.range, property)?.value;
            } else if child.is(b"tblStylePr") {
                style.varies |= xml
                    .get(child.range)
                    .is_some_and(|region| region.contains(property));
            } else if child.is(b"pPr") {
                style.numbers = children(xml, &child.range)?
                    .iter()
                    .any(|property| property.is(b"numPr"));
            }
        }
        family.insert(id, style);
        Some(())
    }

    /// The paragraph style of a paragraph that names `id`. One without a style, or with
    /// one the document does not define, has the default style.
    pub(super) fn paragraph_style(&self, id: Option<&str>) -> Option<&Style> {
        id.and_then(|id| self.paragraph.get(id))
            .or_else(|| self.paragraph.get(self.default_paragraph_style.as_deref()?))
    }

    /// The value for text with the direct properties `own`, in a paragraph and a table with
    /// these styles, or `None` if nothing states one. A style that states none has the one
    /// of the document defaults, and only a style that differs from these toggles.
    pub(super) fn value(
        &self,
        own: &RunProperties,
        paragraph: Option<&Style>,
        table: Option<&Style>,
    ) -> Option<bool> {
        if own.value.is_some() {
            return own.value;
        }
        let character: Option<&Style> = own
            .character_style
            .as_deref()
            .and_then(|id| self.character.get(id));
        [table, paragraph, character]
            .into_iter()
            .filter_map(|style| style?.value)
            .fold(self.default.then_some(true), |value, style| {
                Some(value.unwrap_or(false) ^ (style != self.default))
            })
    }
}

/// Give each style of `family` what it takes from the styles it is based on.
fn inherit(family: &mut HashMap<String, Style>) {
    let inherited: Vec<(String, Style)> = family
        .iter()
        .map(|(id, own)| {
            let mut style: Style = own.clone();
            let mut base: Option<&str> = own.based_on.as_deref();
            // Styles that are based on each other end after as many steps as there are.
            for _ in 0..family.len() {
                let Some(next) = base.and_then(|id| family.get(id)) else {
                    break;
                };
                style.value = style.value.or(next.value);
                style.varies |= next.varies;
                style.numbers |= next.numbers;
                base = next.based_on.as_deref();
            }
            (id.clone(), style)
        })
        .collect();
    family.extend(inherited);
}

/// The range of the element `local_name` of WordprocessingML if it comes next, which
/// `reader` has then read.
pub(super) fn take_child(
    reader: &mut Reader<&[u8]>,
    word: &str,
    local_name: &[u8],
) -> Option<Range<usize>> {
    let mut ahead: Reader<&[u8]> = reader.clone();
    loop {
        let start: usize = ahead.buffer_position() as usize;
        match ahead.read_event().ok()? {
            Event::Start(tag) if is_word(tag.name().as_ref(), word, local_name) => {
                ahead.read_to_end(tag.name()).ok()?;
            }
            Event::Empty(tag) if is_word(tag.name().as_ref(), word, local_name) => {}
            Event::Text(_) | Event::Comment(_) => continue,
            _ => return None,
        }
        *reader = ahead;
        return Some(start..reader.buffer_position() as usize);
    }
}
