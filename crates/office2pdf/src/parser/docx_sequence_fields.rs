//! Count the `SEQ` fields, which number the captions of figures and tables.
//!
//! Word counts them again when it exports a document and ignores the numbers that it
//! stored. [`with_current_numbers`] writes the new numbers where the stored ones are, so
//! docx-rs reads one number for each field, in every place that text can stand in.
//! Measured in Word for Mac 16.118.1 (issue #3002):
//!
//! - The fields count in document order, also those in tables, links, insertions, hidden
//!   text and text boxes. Those of a deletion do not count.
//! - The case of an identifier makes no difference.
//! - `\r N` starts at N. `\c` repeats the last number. `\s N` starts again after a
//!   paragraph in the style of a heading of level N or above, even an empty one, but not
//!   after one in a text box or one that only has the outline level of a heading.
//! - `\h` counts without a number, unless the field asks for a format of the number.
//! - A locked field counts and keeps its stored number.
//!
//! These fields also keep the stored number:
//!
//! - One in a format that is not written here, such as `\* Ordinal`. It shows a plain
//!   number when it stores none.
//! - One with a bookmark or an unknown switch. Word prints an error in its place and does
//!   not count it.
//!
//! TODO(notes): a field in a footnote or an endnote keeps its stored number. How Word
//! counts those is not measured. In a header or footer Word prints an error.

use std::borrow::Cow;
use std::collections::HashMap;
use std::ops::Range;

use quick_xml::Reader;
use quick_xml::escape::unescape;
use quick_xml::events::{BytesStart, Event};

use super::xml_util::get_attr_str;
use crate::numbering::{format_roman_counter, format_word_alphabetic_counter};

const HEADING_LEVELS: usize = 9;

/// The level, from 1, of each built-in heading style, by style ID.
pub(super) type HeadingLevels = HashMap<String, usize>;

/// Whether `xml` can hold a field. An instruction may be split anywhere, so its keyword is
/// no sign to look for.
pub(super) fn may_have_fields(xml: &str) -> bool {
    xml.contains("instrText") || xml.contains("fldSimple")
}

/// The levels of the heading styles in `styles_xml`.
pub(super) fn heading_levels(styles_xml: &str) -> HeadingLevels {
    let mut reader = Reader::from_str(styles_xml);
    let mut levels = HeadingLevels::new();
    let mut style_id: Option<String> = None;
    loop {
        match reader.read_event() {
            Ok(Event::Start(element) | Event::Empty(element)) => {
                match element.local_name().as_ref() {
                    b"style" => style_id = get_attr_str(&element, b"styleId"),
                    b"name" => {
                        let level: Option<usize> = get_attr_str(&element, b"val")
                            .and_then(|name| {
                                let name: String = name.to_ascii_lowercase();
                                name.strip_prefix("heading ")?.trim().parse().ok()
                            })
                            .filter(|level| (1..=HEADING_LEVELS).contains(level));
                        if let (Some(id), Some(level)) = (style_id.take(), level) {
                            levels.insert(id, level);
                        }
                    }
                    _ => {}
                }
            }
            Ok(Event::Eof) | Err(_) => return levels,
            _ => {}
        }
    }
}

/// `xml` with the numbers that Word computes for its `SEQ` fields, or `None` when it has
/// none or is not well-formed, which is left for docx-rs to report.
pub(super) fn with_current_numbers(xml: &str, headings: &HeadingLevels) -> Option<String> {
    // The reader does not count a byte order mark in its positions.
    let (byte_order_mark, xml) = xml.split_at(xml.len() - xml.trim_start_matches('\u{FEFF}').len());
    let mut scan = Scan::new(headings);
    scan.read(xml)?;
    if scan.edits.is_empty() {
        return None;
    }
    // A field inside another one ends first.
    scan.edits.sort_by_key(|(range, _)| range.start);
    let mut written = String::with_capacity(xml.len());
    written.push_str(byte_order_mark);
    let mut copied: usize = 0;
    for (range, text) in scan.edits {
        written.push_str(xml.get(copied..range.start)?);
        written.push_str(&text);
        copied = range.end;
    }
    written.push_str(xml.get(copied..)?);
    Some(written)
}

/// What a `SEQ` instruction asks for.
#[derive(Debug, Default, PartialEq)]
struct Sequence {
    /// In lower case.
    identifier: String,
    repeats_last: bool,
    starts_at: Option<u32>,
    starts_after_heading: Option<usize>,
    is_hidden: bool,
    format: Option<String>,
    has_picture: bool,
}

impl Sequence {
    /// `None` when `instruction` is no `SEQ` field, or one that Word prints an error for.
    fn parse(instruction: &str) -> Option<Self> {
        let mut words = instruction_words(instruction).into_iter().peekable();
        if !words.next()?.eq_ignore_ascii_case("SEQ") {
            return None;
        }
        let identifier: String = words.next().filter(|word| !word.starts_with('\\'))?;
        let mut sequence = Self {
            identifier: identifier.to_lowercase(),
            ..Self::default()
        };
        while let Some(word) = words.next() {
            let mut rest = word.strip_prefix('\\')?.chars();
            let switch: char = rest.next()?.to_ascii_lowercase();
            let rest: &str = rest.as_str();
            let mut argument = || {
                if rest.is_empty() {
                    words.next_if(|word| !word.starts_with('\\'))
                } else {
                    Some(rest.to_string())
                }
            };
            match switch {
                'n' => {}
                'c' => sequence.repeats_last = true,
                'h' => sequence.is_hidden = true,
                'r' => {
                    // Word drops a sign, and takes 0 for what is no number.
                    let number: Option<u32> =
                        argument().and_then(|number| number.trim_start_matches('-').parse().ok());
                    sequence.starts_at = Some(number.unwrap_or(0));
                }
                's' => {
                    sequence.starts_after_heading = argument()
                        .and_then(|level| level.parse().ok())
                        .filter(|level| (1..=HEADING_LEVELS).contains(level));
                }
                '*' => {
                    // These two say how the text of the result looks.
                    sequence.format = argument()
                        .filter(|format| {
                            !["MERGEFORMAT", "CHARFORMAT"]
                                .iter()
                                .any(|other| format.eq_ignore_ascii_case(other))
                        })
                        .or(sequence.format);
                }
                '#' => {
                    argument();
                    sequence.has_picture = true;
                }
                _ => return None,
            }
        }
        Some(sequence)
    }

    /// `number` as the field shows it, or `None` in a format that is not written here.
    fn formatted(&self, number: u32) -> Option<String> {
        if self.has_picture {
            return None;
        }
        let Some(format) = &self.format else {
            return Some(if self.is_hidden {
                String::new()
            } else {
                number.to_string()
            });
        };
        let is_uppercase: bool = format.starts_with(|first: char| first.is_ascii_uppercase());
        match format.to_ascii_lowercase().as_str() {
            "arabic" | "upper" | "lower" | "firstcap" | "caps" => Some(number.to_string()),
            "roman" => Some(format_roman_counter(number, is_uppercase)),
            "alphabetic" => Some(format_word_alphabetic_counter(number, is_uppercase)),
            _ => None,
        }
    }
}

/// The words of a field instruction. One in quotation marks may hold spaces, and a switch
/// starts a word of its own.
fn instruction_words(instruction: &str) -> Vec<String> {
    let mut words: Vec<String> = Vec::new();
    let mut word: Option<String> = None;
    let mut is_quoted = false;
    for character in instruction.chars() {
        if character == '"' {
            words.extend(word.take());
            is_quoted = !is_quoted;
            word = is_quoted.then(String::new);
        } else if !is_quoted && character.is_whitespace() {
            words.extend(word.take());
        } else {
            if !is_quoted && character == '\\' {
                words.extend(word.take());
            }
            word.get_or_insert_default().push(character);
        }
    }
    words.extend(word);
    words
}

#[derive(Clone, Default)]
struct Counters {
    /// By identifier: the last number, and what `headings` was at that time.
    sequences: HashMap<String, (u32, [u32; HEADING_LEVELS])>,
    /// How many headings of each level or a level above it came so far.
    headings: [u32; HEADING_LEVELS],
}

impl Counters {
    fn count_heading(&mut self, level: usize) {
        for count in &mut self.headings[level - 1..] {
            *count += 1;
        }
    }

    /// The number of the next field that asks for `sequence`.
    fn next(&mut self, sequence: &Sequence) -> u32 {
        let (last, headings) = self
            .sequences
            .entry(sequence.identifier.clone())
            .or_insert((0, self.headings));
        if sequence
            .starts_after_heading
            .is_some_and(|level| headings[level - 1] != self.headings[level - 1])
        {
            *last = 0;
        }
        *headings = self.headings;
        *last = if sequence.repeats_last {
            *last
        } else {
            sequence.starts_at.unwrap_or(last.saturating_add(1))
        };
        *last
    }
}

/// An open `w:fldChar` or `w:fldSimple` field.
#[derive(Default)]
struct OpenField {
    instruction: String,
    is_in_result: bool,
    is_locked: bool,
    /// Whether it stands in a deletion, where it does not count.
    is_deleted: bool,
    /// Whether it stands in the instruction of another field, where it counts but is not
    /// shown.
    is_in_instruction: bool,
    /// The `w:t` elements of its result.
    texts: Vec<Range<usize>>,
}

struct Scan<'a> {
    headings: &'a HeadingLevels,
    /// The prefix of the root element, with its colon: that of WordprocessingML.
    prefix: Option<&'a str>,
    counters: Counters,
    fields: Vec<OpenField>,
    /// The counters at the start of each open `mc:AlternateContent`, and those after its
    /// first branch. The other branches hold the same fields again.
    choices: Vec<(Counters, Option<Counters>)>,
    deletions: usize,
    text_boxes: usize,
    edits: Vec<(Range<usize>, String)>,
}

impl<'a> Scan<'a> {
    fn new(headings: &'a HeadingLevels) -> Self {
        Self {
            headings,
            prefix: None,
            counters: Counters::default(),
            fields: Vec::new(),
            choices: Vec::new(),
            deletions: 0,
            text_boxes: 0,
            edits: Vec::new(),
        }
    }

    fn read(&mut self, xml: &'a str) -> Option<()> {
        let mut reader = Reader::from_str(xml);
        loop {
            let start: usize = reader.buffer_position() as usize;
            match reader.read_event().ok()? {
                Event::Start(element) => {
                    let Some(name) = self.word_name(xml, start, &element) else {
                        if element.local_name().as_ref() == b"AlternateContent" {
                            self.choices.push((self.counters.clone(), None));
                        }
                        continue;
                    };
                    match name {
                        "t" => {
                            reader.read_to_end(element.name()).ok()?;
                            self.add_text(start..reader.buffer_position() as usize);
                        }
                        "instrText" => {
                            let text = reader.read_to_end(element.name()).ok()?;
                            self.add_instruction(xml.get(text.start as usize..text.end as usize)?);
                        }
                        "fldSimple" => self.open_simple_field(&element),
                        // It holds the style from before a tracked change.
                        "pPrChange" => {
                            reader.read_to_end(element.name()).ok()?;
                        }
                        "del" | "moveFrom" => self.deletions += 1,
                        "txbxContent" => self.text_boxes += 1,
                        _ => self.read_element(name, &element, start),
                    }
                }
                Event::Empty(element) => match self.word_name(xml, start, &element) {
                    Some("t") => self.add_text(start..reader.buffer_position() as usize),
                    Some("fldSimple") => {
                        self.open_simple_field(&element);
                        if let Some(text) = self.close_field() {
                            let end: usize = reader.buffer_position() as usize;
                            let tag: &str = xml.get(start..end)?.trim_end_matches("/>");
                            let field =
                                format!("{tag}>{}</{}fldSimple>", self.run(&text), self.prefix?);
                            self.edits.push((start..end, field));
                        }
                    }
                    Some(name) => self.read_element(name, &element, start),
                    None => {}
                },
                Event::End(element) => {
                    let name = element.name();
                    let name: &[u8] = name.as_ref();
                    match name.strip_prefix(self.prefix?.as_bytes()) {
                        Some(b"fldSimple") => {
                            if let Some(text) = self.close_field() {
                                self.edits.push((start..start, self.run(&text)));
                            }
                        }
                        Some(b"del" | b"moveFrom") => {
                            self.deletions = self.deletions.saturating_sub(1);
                        }
                        Some(b"txbxContent") => {
                            self.text_boxes = self.text_boxes.saturating_sub(1);
                        }
                        _ => match element.local_name().as_ref() {
                            b"Choice" | b"Fallback" => self.end_branch(),
                            b"AlternateContent" => {
                                if let Some((_, Some(after))) = self.choices.pop() {
                                    self.counters = after;
                                }
                            }
                            _ => {}
                        },
                    }
                }
                Event::Eof => return Some(()),
                _ => {}
            }
        }
    }

    /// The local name of `element` at `start`, if it is one of WordprocessingML.
    fn word_name(&mut self, xml: &'a str, start: usize, element: &BytesStart) -> Option<&'a str> {
        let length: usize = element.name().as_ref().len();
        let name: &'a str = xml.get(start + 1..start + 1 + length)?;
        let prefix: &str = self
            .prefix
            .get_or_insert_with(|| &name[..length - element.local_name().as_ref().len()]);
        name.strip_prefix(prefix)
            .filter(|local_name| !local_name.contains(':'))
    }

    fn read_element(&mut self, name: &str, element: &BytesStart, start: usize) {
        match name {
            "pStyle" if self.text_boxes == 0 => {
                if let Some(level) =
                    get_attr_str(element, b"val").and_then(|style| self.headings.get(&style))
                {
                    self.counters.count_heading(*level);
                }
            }
            "fldChar" => match get_attr_str(element, b"fldCharType").as_deref() {
                Some("begin") => self.open_field(element),
                Some("separate") => {
                    if let Some(field) = self.fields.last_mut() {
                        field.is_in_result = true;
                    }
                }
                Some("end") => {
                    let has_result: bool =
                        self.fields.last().is_some_and(|field| field.is_in_result);
                    if let (Some(mut text), Some(word)) = (self.close_field(), self.prefix) {
                        if !has_result {
                            let separate =
                                format!(r#"<{word}fldChar {word}fldCharType="separate"/>"#);
                            text.insert_str(0, &separate);
                        }
                        self.edits.push((start..start, text));
                    }
                }
                _ => {}
            },
            _ => {}
        }
    }

    /// The next branch, if there is one, starts from the same numbers.
    fn end_branch(&mut self) {
        if let Some((before, after)) = self.choices.last_mut() {
            let counters: Counters = std::mem::replace(&mut self.counters, before.clone());
            after.get_or_insert(counters);
        }
    }

    fn open_field(&mut self, element: &BytesStart) {
        self.fields.push(OpenField {
            is_locked: get_attr_str(element, b"fldLock")
                .is_some_and(|value| matches!(value.as_str(), "1" | "true" | "on")),
            is_deleted: self.deletions > 0,
            is_in_instruction: self.fields.iter().any(|field| !field.is_in_result),
            ..OpenField::default()
        });
    }

    fn open_simple_field(&mut self, element: &BytesStart) {
        self.open_field(element);
        if let Some(field) = self.fields.last_mut() {
            field.instruction = get_attr_str(element, b"instr").unwrap_or_default();
            field.is_in_result = true;
        }
    }

    fn add_instruction(&mut self, code: &str) {
        if let Some(field) = self.fields.last_mut()
            && !field.is_in_result
        {
            field
                .instruction
                .push_str(&unescape(code).unwrap_or(Cow::Borrowed(code)));
        }
    }

    fn add_text(&mut self, text: Range<usize>) {
        if let Some(field) = self.fields.last_mut()
            && field.is_in_result
        {
            field.texts.push(text);
        }
    }

    /// Close the innermost field and write its number over the stored one. Returns the
    /// `w:t` to add at its end when it stores none.
    fn close_field(&mut self) -> Option<String> {
        let field: OpenField = self.fields.pop()?;
        if field.is_deleted {
            return None;
        }
        let sequence = Sequence::parse(&field.instruction)?;
        let number: u32 = self.counters.next(&sequence);
        if field.is_locked || field.is_in_instruction {
            return None;
        }
        let shown: Option<String> = sequence.formatted(number);
        let Some((first, others)) = field.texts.split_first() else {
            // A number in a wrong format says more than none.
            let shown: String = shown.unwrap_or_else(|| number.to_string());
            return (!shown.is_empty()).then(|| self.text(&shown));
        };
        let text: String = match shown?.as_str() {
            "" => String::new(),
            shown => self.text(shown),
        };
        self.edits.push((first.clone(), text));
        self.edits
            .extend(others.iter().map(|other| (other.clone(), String::new())));
        None
    }

    fn text(&self, number: &str) -> String {
        let word: &str = self.prefix.unwrap_or_default();
        format!("<{word}t>{number}</{word}t>")
    }

    fn run(&self, text: &str) -> String {
        let word: &str = self.prefix.unwrap_or_default();
        format!("<{word}r>{text}</{word}r>")
    }
}

#[cfg(test)]
#[path = "docx_sequence_fields_tests.rs"]
mod tests;
