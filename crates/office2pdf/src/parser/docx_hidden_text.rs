//! Take the text that Word hides out of the parts that hold paragraphs.
//!
//! docx-rs reads a `w:vanish` without its value, and only the box of a top-margin frame
//! asked for it, so hidden text was printed (issue #2358). Whether a run is hidden depends
//! on the styles of its paragraph, its table and its own, so [`HiddenText`] settles it
//! before docx-rs and the raw-XML scans read the part. In what they read:
//!
//! - A hidden run is gone, unless the page needs something of it: the note of a
//!   reference, or the mark that begins, separates or ends a field. The run that keeps
//!   these is the only one with a `w:vanish`.
//! - A hidden paragraph is gone too. One that the document still needs, for its list
//!   number, the section it ends, a note or a field it shares with other paragraphs, has a
//!   `w:vanish` in its mark. No other mark has. In a header or footer such a paragraph
//!   keeps an empty line.
//! - The label of a list level that hides it is empty. A bullet level has no number format.
//!
//! The rules were measured in Word for Mac 16.118. The table style's, the paragraph
//! style's and the character style's `w:vanish` toggle (ISO 29500-1 17.7.3). A direct
//! one decides alone. `w:specVanish` and `w:webHidden` hide nothing in print. A hidden
//! result stays where Word prints a new one in its place, see [`RENEWED_FIELDS`].
//!
//! TODO(joined paragraphs): Word sets a paragraph with text and a hidden mark on the
//! line of the next one. Here it keeps lines of its own, as if its mark were shown.
//!
//! TODO(conditional table formatting): which cells a `w:vanish` in a `w:tblStylePr` toggles
//! is not known here. In a table with such a style, only a direct one hides text.

use std::cell::OnceCell;
use std::cmp::Reverse;
use std::collections::HashMap;
use std::ops::Range;

use quick_xml::Reader;
use quick_xml::events::{BytesStart, Event};

use super::docx_run_characters::is_word;
use super::xml_util::get_attr_str;

/// What the styles part says about hidden text.
pub(super) struct HiddenText<'a> {
    styles_xml: &'a str,
    styles_hide: bool,
    styles: OnceCell<Styles>,
}

impl<'a> HiddenText<'a> {
    pub(super) fn new(styles_xml: &'a str) -> Self {
        Self {
            styles_hide: names_vanish(styles_xml),
            styles_xml,
            styles: OnceCell::new(),
        }
    }

    /// The part `xml` without its hidden text, or `None` when it has none or is not
    /// well-formed, which is left for docx-rs to report. `counts` says that the lists of
    /// the part count what is hidden, as those of the document do.
    pub(super) fn remove_from(&self, xml: &str, counts: bool) -> Option<String> {
        if !self.styles_hide && !names_vanish(xml) {
            return None;
        }
        let styles: &Styles = self
            .styles
            .get_or_init(|| Styles::read(self.styles_xml).unwrap_or_default());
        rewrite(xml, |xml| {
            let mut scan = Scan {
                xml,
                styles,
                counts,
                open: Vec::new(),
                fields: Vec::new(),
                edits: Vec::new(),
            };
            scan.read()?;
            Some(scan.edits)
        })
    }
}

/// The numbering part `xml` without the labels of the levels that hide theirs, or `None`
/// when it has none. Word sets such a level as one with an empty label: the number counts,
/// a deeper level shows it, and the text starts where it would after an empty label.
pub(super) fn remove_labels(xml: &str) -> Option<String> {
    if !names_vanish(xml) {
        return None;
    }
    rewrite(xml, hidden_labels)
}

fn names_vanish(xml: &str) -> bool {
    xml.contains("vanish")
}

/// What stands in place of a range of a part.
type Edit = (Range<usize>, String);

/// `xml` with the edits that `find` makes, or `None` when there are none.
fn rewrite(xml: &str, find: impl FnOnce(&str) -> Option<Vec<Edit>>) -> Option<String> {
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
struct Element<'a> {
    tag: BytesStart<'a>,
    range: Range<usize>,
}

impl Element<'_> {
    fn is(&self, local_name: &[u8]) -> bool {
        self.tag.local_name().as_ref() == local_name
    }

    fn value(&self) -> Option<String> {
        get_attr_str(&self.tag, b"val")
    }

    /// The element with only the value `value`.
    fn with_value(&self, value: &str) -> Option<Edit> {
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
fn children<'a>(xml: &'a str, range: &Range<usize>) -> Option<Vec<Element<'a>>> {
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

/// What a `w:rPr` says about hiding.
#[derive(Default)]
struct RunProperties {
    character_style: Option<String>,
    vanish: Option<bool>,
    /// Where it states a `w:vanish`.
    stated: Vec<Range<usize>>,
}

impl RunProperties {
    fn read(xml: &str, range: &Range<usize>) -> Option<Self> {
        let mut properties = Self::default();
        for child in children(xml, range)? {
            if child.is(b"rStyle") {
                properties.character_style = child.value();
            } else if child.is(b"vanish") {
                properties.vanish = Some(is_on(&child));
                properties.stated.push(child.range);
            }
        }
        Some(properties)
    }
}

fn is_on(toggle: &Element<'_>) -> bool {
    !matches!(toggle.value().as_deref(), Some("0" | "false" | "off"))
}

/// The styles of a document, each with what it inherits.
#[derive(Default)]
struct Styles {
    /// Whether the document defaults hide text.
    defaults_hide: bool,
    default_paragraph_style: Option<String>,
    paragraph: HashMap<String, Style>,
    character: HashMap<String, Style>,
    table: HashMap<String, Style>,
}

#[derive(Default, Clone)]
struct Style {
    based_on: Option<String>,
    vanish: Option<bool>,
    /// Whether it is a table style that toggles the text of some cells only.
    varies: bool,
    numbers: bool,
}

impl Styles {
    fn read(xml: &str) -> Option<Self> {
        let xml: &str = xml.trim_start_matches('\u{FEFF}');
        let mut styles = Self::default();
        for child in children(xml, &(0..xml.len()))? {
            if child.is(b"docDefaults") {
                for default in children(xml, &child.range)? {
                    if default.is(b"rPrDefault") {
                        for properties in children(xml, &default.range)? {
                            styles.defaults_hide =
                                RunProperties::read(xml, &properties.range)?.vanish == Some(true);
                        }
                    }
                }
            } else if child.is(b"style") {
                styles.add(xml, &child)?;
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

    fn add(&mut self, xml: &str, element: &Element<'_>) -> Option<()> {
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
                style.vanish = RunProperties::read(xml, &child.range)?.vanish;
            } else if child.is(b"tblStylePr") {
                style.varies |= xml.get(child.range).is_some_and(names_vanish);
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
    fn paragraph_style(&self, id: Option<&str>) -> Option<&Style> {
        id.and_then(|id| self.paragraph.get(id))
            .or_else(|| self.paragraph.get(self.default_paragraph_style.as_deref()?))
    }

    /// Whether text is hidden that has the direct properties `own`, in a paragraph and a
    /// table with these styles. A style that states no `w:vanish` has the one of the
    /// document defaults, and only a style that differs from these toggles.
    fn hide(&self, own: &RunProperties, paragraph: Option<&Style>, table: Option<&Style>) -> bool {
        if own.vanish.is_some() || table.is_some_and(|style| style.varies) {
            return own.vanish == Some(true);
        }
        let character: Option<&Style> = own
            .character_style
            .as_deref()
            .and_then(|id| self.character.get(id));
        [table, paragraph, character]
            .into_iter()
            .filter_map(|style| style?.vanish)
            .fold(self.defaults_hide, |hides, style| {
                hides ^ (style != self.defaults_hide)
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
                style.vanish = style.vanish.or(next.vanish);
                style.varies |= next.varies;
                style.numbers |= next.numbers;
                base = next.based_on.as_deref();
            }
            (id.clone(), style)
        })
        .collect();
    family.extend(inherited);
}

/// An open element of a part.
enum Open<'s> {
    /// One that only holds others.
    Other,
    Table(Option<&'s Style>),
    /// A cell, with its last block so far if that is a hidden paragraph.
    Cell(Option<HiddenParagraph>),
    TextBox,
    Paragraph(OpenParagraph<'s>),
    /// A run that is not hidden.
    Run,
    /// A field or a displayed equation, which goes when everything in it is hidden.
    Whole {
        start: usize,
        hides: bool,
        shows: bool,
    },
}

struct OpenParagraph<'s> {
    start: usize,
    style: Option<&'s Style>,
    mark: Mark,
    /// Whether anything in it is not hidden.
    shows: bool,
    /// Whether the document needs it even if it is hidden.
    is_needed: bool,
    /// How many fields it opens and does not close.
    open_fields: usize,
}

/// The mark at the end of a paragraph.
struct Mark {
    is_hidden: bool,
    /// Where its `w:rPr` is, or belongs.
    range: Range<usize>,
    /// Whether that is in a `w:pPr`.
    is_in_properties: bool,
    /// Where it states a `w:vanish`.
    stated: Vec<Range<usize>>,
}

/// A paragraph of which nothing shows.
struct HiddenParagraph {
    range: Range<usize>,
    mark: Mark,
    is_needed: bool,
}

/// The elements in a run that show nothing where they stand.
const UNSEEN_IN_RUN: [&[u8]; 7] = [
    b"rPr",
    b"fldChar",
    b"lastRenderedPageBreak",
    b"delText",
    b"delInstrText",
    b"commentReference",
    b"annotationRef",
];

/// The fields whose result Word sets anew when it prints. The new one looks like the code
/// of the field, so it shows if the code is not hidden. The one of a `SEQ` field stands in
/// the place of the old one already ([`super::docx_sequence_fields`]).
const RENEWED_FIELDS: [&str; 13] = [
    "DATE",
    "IF",
    "LISTNUM",
    "NOTEREF",
    "NUMPAGES",
    "PAGE",
    "PAGEREF",
    "REF",
    "SECTION",
    "SECTIONPAGES",
    "SEQ",
    "STYLEREF",
    "TIME",
];

#[derive(Default)]
struct OpenField {
    /// What of its code is not hidden.
    code: String,
    is_in_result: bool,
}

impl OpenField {
    /// Whether the old result stands for a new one that shows. `\* MERGEFORMAT` gives the
    /// new one the look of the old.
    fn is_in_renewed_result(&self) -> bool {
        self.is_in_result
            && self.code.split_whitespace().next().is_some_and(|name| {
                RENEWED_FIELDS
                    .iter()
                    .any(|renewed| name.eq_ignore_ascii_case(renewed))
            })
            && !self.code.contains("MERGEFORMAT")
    }
}

/// The walk through a part that holds paragraphs.
struct Scan<'a, 's> {
    xml: &'a str,
    styles: &'s Styles,
    counts: bool,
    open: Vec<Open<'s>>,
    fields: Vec<OpenField>,
    edits: Vec<Edit>,
}

impl<'a, 's> Scan<'a, 's> {
    fn read(&mut self) -> Option<()> {
        let xml: &'a str = self.xml;
        let mut reader = Reader::from_str(xml);
        // The prefix of the root element, with its colon: that of WordprocessingML.
        let mut word: Option<&'a str> = None;
        loop {
            let start: usize = reader.buffer_position() as usize;
            let (tag, is_empty) = match reader.read_event().ok()? {
                Event::Start(tag) => (tag, false),
                Event::Empty(tag) => (tag, true),
                Event::End(_) => {
                    let closed: Open<'s> = self.open.pop()?;
                    self.close(closed, reader.buffer_position() as usize, word?);
                    continue;
                }
                Event::Eof => return Some(()),
                _ => continue,
            };
            let name = tag.name();
            let local_name = tag.local_name();
            let word: &'a str = match word {
                Some(prefix) => prefix,
                None => {
                    let length: usize = name.as_ref().len() - local_name.as_ref().len();
                    word.insert(xml.get(start + 1..start + 1 + length)?)
                }
            };
            let is_word: bool = is_word(name.as_ref(), word, local_name.as_ref());
            match local_name.as_ref() {
                b"oMath" if !is_empty => {
                    reader.read_to_end(name).ok()?;
                    self.read_equation(start..reader.buffer_position() as usize, word)?;
                }
                b"oMathPara" => self.start_whole(start, is_empty),
                b"fldSimple" if is_word => self.start_whole(start, is_empty),
                b"tbl" if is_word && !is_empty => {
                    self.start_block(word);
                    let style: Option<&Style> = match take_child(&mut reader, word, b"tblPr") {
                        Some(properties) => children(xml, &properties)?
                            .iter()
                            .find(|property| property.is(b"tblStyle"))
                            .and_then(|style| self.styles.table.get(&style.value()?)),
                        None => None,
                    };
                    self.open.push(Open::Table(style));
                }
                b"tc" if is_word && !is_empty => self.open.push(Open::Cell(None)),
                b"txbxContent" if is_word && !is_empty => self.open.push(Open::TextBox),
                b"p" if is_word => {
                    self.start_block(word);
                    let start_tag: Range<usize> = start..reader.buffer_position() as usize;
                    let properties: Option<Range<usize>> = if is_empty {
                        None
                    } else {
                        take_child(&mut reader, word, b"pPr")
                    };
                    let end: usize = start_tag.end;
                    let paragraph: OpenParagraph<'s> =
                        self.read_paragraph(start_tag, properties)?;
                    if is_empty {
                        self.close(Open::Paragraph(paragraph), end, word);
                    } else {
                        self.open.push(Open::Paragraph(paragraph));
                    }
                }
                b"r" if is_word && !is_empty => {
                    let properties: RunProperties = match take_child(&mut reader, word, b"rPr") {
                        Some(range) => RunProperties::read(xml, &range)?,
                        None => RunProperties::default(),
                    };
                    if self.hides(&properties)
                        && !self.fields.iter().any(OpenField::is_in_renewed_result)
                    {
                        reader.read_to_end(name).ok()?;
                        self.remove_run(start..reader.buffer_position() as usize, word)?;
                    } else {
                        self.remove(properties.stated);
                        self.open.push(Open::Run);
                    }
                }
                b"instrText" if is_word && !is_empty => {
                    let code = reader.read_to_end(name).ok()?;
                    let code: &str = xml.get(code.start as usize..code.end as usize)?;
                    if let Some(field) = self.fields.last_mut() {
                        field.code.push_str(code);
                    }
                    self.show();
                }
                _ => {
                    if matches!(self.open.last(), Some(Open::Run)) {
                        self.read_shown(&tag);
                    }
                    if !is_empty {
                        self.open.push(Open::Other);
                    }
                }
            }
        }
    }

    /// Read what a paragraph says about itself. `start_tag` is where its tag is.
    fn read_paragraph(
        &self,
        start_tag: Range<usize>,
        properties: Option<Range<usize>>,
    ) -> Option<OpenParagraph<'s>> {
        let mut style_id: Option<String> = None;
        let mut mark_properties = RunProperties::default();
        let mut mark_range: Range<usize> = start_tag.end..start_tag.end;
        let mut mark_is_in_properties: bool = false;
        let mut numbers: bool = false;
        let mut is_needed: bool = false;
        if let Some(range) = properties {
            let text: &str = self.xml.get(range.clone())?;
            if text.ends_with("/>") {
                mark_range = range.clone();
            } else {
                let content: usize = range.start + text.find('>')? + 1;
                mark_range = content..content;
                mark_is_in_properties = true;
            }
            for property in children(self.xml, &range)? {
                match property.tag.local_name().as_ref() {
                    b"pStyle" => style_id = property.value(),
                    b"numPr" => numbers = true,
                    b"sectPr" => is_needed = true,
                    b"rPr" => {
                        mark_properties = RunProperties::read(self.xml, &property.range)?;
                        mark_range = property.range;
                    }
                    _ => {}
                }
            }
        }
        let style: Option<&'s Style> = self.styles.paragraph_style(style_id.as_deref());
        is_needed |= self.counts && (numbers || style.is_some_and(|style| style.numbers));
        Some(OpenParagraph {
            start: start_tag.start,
            style,
            mark: Mark {
                is_hidden: self
                    .styles
                    .hide(&mark_properties, style, self.table_style()),
                range: mark_range,
                is_in_properties: mark_is_in_properties,
                stated: mark_properties.stated,
            },
            shows: false,
            is_needed,
            open_fields: 0,
        })
    }

    /// Remove the hidden runs of the equation at `range`, or all of it if they all are.
    fn read_equation(&mut self, range: Range<usize>, word: &str) -> Option<()> {
        let mut reader = Reader::from_str(self.xml.get(range.clone())?);
        let mut hidden: Vec<Range<usize>> = Vec::new();
        let mut shows: bool = false;
        loop {
            let start: usize = range.start + reader.buffer_position() as usize;
            match reader.read_event().ok()? {
                Event::Start(tag) if tag.local_name().as_ref() == b"r" => {
                    reader.read_to_end(tag.name()).ok()?;
                    let run: Range<usize> = start..range.start + reader.buffer_position() as usize;
                    let properties: RunProperties = match children(self.xml, &run)?
                        .iter()
                        .find(|child| is_word(child.tag.name().as_ref(), word, b"rPr"))
                    {
                        Some(properties) => RunProperties::read(self.xml, &properties.range)?,
                        None => RunProperties::default(),
                    };
                    if self.hides(&properties) {
                        hidden.push(run);
                    } else {
                        shows = true;
                        self.remove(properties.stated);
                    }
                }
                Event::Eof => break,
                _ => {}
            }
        }
        if shows || hidden.is_empty() {
            self.show();
            self.remove(hidden);
        } else {
            self.hide_in_whole();
            self.remove(Some(range));
        }
        Some(())
    }

    /// Remove the hidden run at `range`, except what the page needs of it.
    fn remove_run(&mut self, range: Range<usize>, word: &str) -> Option<()> {
        self.hide_in_whole();
        let mut kept = String::new();
        for child in children(self.xml, &range)? {
            let text: &str = self.xml.get(child.range.clone())?;
            match child.tag.local_name().as_ref() {
                b"fldChar" => {
                    self.read_field_mark(&child.tag);
                    kept.push_str(text);
                }
                // Word prints the note, and numbers it, without its mark in the text.
                b"footnoteReference" | b"endnoteReference" => {
                    self.need_paragraph();
                    kept.push_str(text);
                }
                _ => {}
            }
        }
        let run: String = if kept.is_empty() {
            kept
        } else {
            format!("<{word}r><{word}rPr><{word}vanish/></{word}rPr>{kept}</{word}r>")
        };
        self.edits.push((range, run));
        Some(())
    }

    /// Read the element `tag` in a run that is not hidden.
    fn read_shown(&mut self, tag: &BytesStart<'_>) {
        let local_name = tag.local_name();
        if local_name.as_ref() == b"fldChar" {
            self.read_field_mark(tag);
        }
        if !UNSEEN_IN_RUN.contains(&local_name.as_ref()) {
            self.show();
        }
    }

    /// Follow the fields, and count those that the paragraph shares with others, for which
    /// it is needed.
    fn read_field_mark(&mut self, tag: &BytesStart<'_>) {
        let kind: Option<String> = get_attr_str(tag, b"fldCharType");
        match kind.as_deref() {
            Some("begin") => self.fields.push(OpenField::default()),
            Some("separate") => {
                if let Some(field) = self.fields.last_mut() {
                    field.is_in_result = true;
                }
            }
            Some("end") => {
                self.fields.pop();
            }
            _ => {}
        }
        let Some(paragraph) = self.paragraph() else {
            return;
        };
        match kind.as_deref() {
            Some("begin") => paragraph.open_fields += 1,
            Some("end") if paragraph.open_fields > 0 => paragraph.open_fields -= 1,
            _ if paragraph.open_fields == 0 => paragraph.is_needed = true,
            _ => {}
        }
    }

    /// Open a field or a displayed equation. An empty one is not hidden.
    fn start_whole(&mut self, start: usize, is_empty: bool) {
        if is_empty {
            self.show();
        } else {
            self.open.push(Open::Whole {
                start,
                hides: false,
                shows: false,
            });
        }
    }

    /// A paragraph or a table starts, so a hidden paragraph before it in its cell is not
    /// the last one there.
    fn start_block(&mut self, word: &str) {
        let hidden: Option<HiddenParagraph> = match self.container() {
            Some(Open::Cell(last)) => last.take(),
            _ => None,
        };
        if let Some(paragraph) = hidden {
            self.remove_paragraph(paragraph, word);
        }
    }

    fn close(&mut self, closed: Open<'s>, end: usize, word: &str) {
        match closed {
            Open::Whole {
                start,
                hides: true,
                shows: false,
            } => self.remove(Some(start..end)),
            Open::Whole { shows: false, .. } => self.show(),
            Open::Paragraph(paragraph) if paragraph.mark.is_hidden && !paragraph.shows => {
                let hidden = HiddenParagraph {
                    range: paragraph.start..end,
                    mark: paragraph.mark,
                    is_needed: paragraph.is_needed || paragraph.open_fields > 0,
                };
                if let Some(Open::Cell(last)) = self.container() {
                    *last = Some(hidden);
                } else {
                    self.remove_paragraph(hidden, word);
                }
            }
            Open::Paragraph(paragraph) => self.remove(paragraph.mark.stated),
            // Word never hides the end of a cell, so its last paragraph keeps its line.
            Open::Cell(Some(last)) => self.remove(last.mark.stated),
            _ => {}
        }
    }

    fn remove_paragraph(&mut self, paragraph: HiddenParagraph, word: &str) {
        if !paragraph.is_needed {
            self.remove(Some(paragraph.range));
            return;
        }
        let mark: String = format!("<{word}rPr><{word}vanish/></{word}rPr>");
        let mark: String = if paragraph.mark.is_in_properties {
            mark
        } else {
            format!("<{word}pPr>{mark}</{word}pPr>")
        };
        // An empty element has no place for a mark until it has an end tag.
        if paragraph.mark.range.start == paragraph.range.end {
            let tag: &str = self.xml[paragraph.range.clone()].trim_end_matches("/>");
            let opened: String = format!("{tag}>{mark}</{word}p>");
            self.edits.push((paragraph.range, opened));
            return;
        }
        self.edits.push((paragraph.mark.range, mark));
    }

    fn remove(&mut self, ranges: impl IntoIterator<Item = Range<usize>>) {
        self.edits
            .extend(ranges.into_iter().map(|range| (range, String::new())));
    }

    /// Something here is not hidden.
    fn show(&mut self) {
        for open in self.open.iter_mut().rev() {
            match open {
                Open::Whole { shows, .. } => *shows = true,
                Open::Paragraph(paragraph) => {
                    paragraph.shows = true;
                    return;
                }
                _ => {}
            }
        }
    }

    /// Something here is hidden.
    fn hide_in_whole(&mut self) {
        for open in self.open.iter_mut().rev() {
            match open {
                Open::Whole { hides, .. } => *hides = true,
                Open::Paragraph(_) => return,
                _ => {}
            }
        }
    }

    fn need_paragraph(&mut self) {
        if let Some(paragraph) = self.paragraph() {
            paragraph.is_needed = true;
        }
    }

    /// The paragraph that is read.
    fn paragraph(&mut self) -> Option<&mut OpenParagraph<'s>> {
        self.open.iter_mut().rev().find_map(|open| match open {
            Open::Paragraph(paragraph) => Some(paragraph),
            _ => None,
        })
    }

    /// The cell or the text box that is read.
    fn container(&mut self) -> Option<&mut Open<'s>> {
        self.open
            .iter_mut()
            .rev()
            .find(|open| matches!(open, Open::Cell(_) | Open::TextBox))
    }

    /// The style of the table that is read. That of a table around it does not hide its
    /// text.
    fn table_style(&self) -> Option<&'s Style> {
        self.open
            .iter()
            .rev()
            .find_map(|open| match open {
                Open::Table(style) => Some(*style),
                Open::TextBox => Some(None),
                _ => None,
            })
            .flatten()
    }

    /// Whether a run with the direct properties `own` is hidden here.
    fn hides(&self, own: &RunProperties) -> bool {
        let paragraph: Option<&Style> = self
            .open
            .iter()
            .rev()
            .find_map(|open| match open {
                Open::Paragraph(paragraph) => Some(paragraph.style),
                _ => None,
            })
            .flatten();
        self.styles.hide(own, paragraph, self.table_style())
    }
}

/// The range of the element `local_name` of WordprocessingML if it comes next, which
/// `reader` has then read.
fn take_child(reader: &mut Reader<&[u8]>, word: &str, local_name: &[u8]) -> Option<Range<usize>> {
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

/// An empty label for each level of the numbering part `xml` that hides its label.
fn hidden_labels(xml: &str) -> Option<Vec<Edit>> {
    let mut reader = Reader::from_str(xml);
    let mut edits: Vec<Edit> = Vec::new();
    loop {
        let start: usize = reader.buffer_position() as usize;
        match reader.read_event().ok()? {
            Event::Start(tag) if tag.local_name().as_ref() == b"lvl" => {
                reader.read_to_end(tag.name()).ok()?;
            }
            Event::Eof => return Some(edits),
            _ => continue,
        }
        let level: Vec<Element<'_>> = children(xml, &(start..reader.buffer_position() as usize))?;
        let find = |local_name: &[u8]| level.iter().find(|child| child.is(local_name));
        let vanish: Option<bool> = match find(b"rPr") {
            Some(properties) => RunProperties::read(xml, &properties.range)?.vanish,
            None => None,
        };
        // TODO(picture bullets): whether Word hides one was not measured, so it stays.
        if vanish != Some(true) || find(b"lvlPicBulletId").is_some() {
            continue;
        }
        edits.extend(find(b"lvlText").and_then(|label| label.with_value("")));
        // A bullet without a text would be drawn as the usual one.
        edits.extend(
            find(b"numFmt")
                .filter(|format| format.value().as_deref() == Some("bullet"))
                .and_then(|format| format.with_value("none")),
        );
    }
}

#[cfg(test)]
#[path = "docx_hidden_text_tests.rs"]
mod tests;
