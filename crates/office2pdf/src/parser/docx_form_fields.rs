//! Write what Word shows for the check boxes and drop-down lists of legacy form
//! fields as text.
//!
//! Such a field keeps no text for its result. Whether a `FORMCHECKBOX` is checked, and
//! which entries a `FORMDROPDOWN` has, stands in the `w:ffData` of the field's first
//! `w:fldChar`, which docx-rs does not pass on, so both were missing from the page
//! (issue #3000). [`as_text`] puts text in place of the field before docx-rs and the
//! raw-XML scans read the part: the chosen entry of a list, or a character that the
//! renderer draws as a box. It then reaches the page in every place that other text
//! does.
//!
//! Word for Mac 16.118.1 shows both in the properties of the run in which the field's
//! instruction starts, whatever its other parts have. It ignores a result that the
//! file states, also when the field has no `w:ffData` and nothing is shown for it.
//!
//! TODO(rare: a long entry at the end of a line): Word never ends a line inside an entry;
//! here one wraps like other text.

use std::ops::Range;

use quick_xml::Reader;
use quick_xml::escape::escape;
use quick_xml::events::{BytesStart, Event};

use super::docx_run_characters::{OpenRun, attribute_prefix, is_word, properties_without};
use super::xml_util::get_attr_str;
use crate::ir::{CHECKED_BOX_CHAR, EMPTY_BOX_CHAR};

/// What Word shows for a list whose choice is none of its entries.
const NO_ENTRY: &str = "\u{2002}\u{2002}\u{2002}\u{2002}\u{2002}";

/// What the `w:ffData` of a form field says.
enum FormData {
    CheckBox {
        /// `w:size` in half points, unless the box is as large as the text.
        size: Option<String>,
        is_checked: bool,
    },
    List {
        choice: String,
    },
}

/// The run that shows the result of a form field.
struct Seat<'a> {
    /// The `w:instrText` that it takes the place of.
    range: Range<usize>,
    /// The start tag and the `w:rPr` of the run around that.
    tag: &'a str,
    properties: &'a str,
}

/// A field whose end is still to come.
struct OpenField<'a> {
    data: Option<FormData>,
    /// The prefix of the attributes of its `w:fldChar`, with its colon.
    attribute: String,
    instruction: String,
    seat: Option<Seat<'a>>,
    /// Its marks and its instruction, and the result of a form field.
    parts: Vec<Range<usize>>,
    is_in_result: bool,
}

impl<'a> OpenField<'a> {
    fn begin(mark: &BytesStart<'_>, content: &str) -> Self {
        Self {
            data: form_data(content),
            attribute: attribute_prefix(mark, b"fldCharType").unwrap_or_default(),
            instruction: String::new(),
            seat: None,
            parts: Vec::new(),
            is_in_result: false,
        }
    }

    fn is(&self, name: &str) -> bool {
        self.instruction
            .split_whitespace()
            .next()
            .is_some_and(|word| word.eq_ignore_ascii_case(name))
    }

    fn is_check_box(&self) -> bool {
        self.is("FORMCHECKBOX")
    }

    fn is_list(&self) -> bool {
        self.is("FORMDROPDOWN")
    }

    fn ignores_result(&self) -> bool {
        self.is_in_result && (self.is_check_box() || self.is_list())
    }

    /// What takes the place of the parts of this field, if it is a check box or a list:
    /// what Word shows, or nothing when the field stands in the instruction of another.
    fn edits(self, word: &str, is_in_instruction: bool) -> Vec<(Range<usize>, String)> {
        let is_check_box: bool = self.is_check_box();
        if !is_check_box && !self.is_list() {
            return Vec::new();
        }
        let shown: Option<String> = match &self.data {
            _ if is_in_instruction => None,
            Some(FormData::CheckBox { size, is_checked }) if is_check_box => {
                self.check_box_run(size.as_deref(), *is_checked, word)
            }
            Some(FormData::List { choice }) if !is_check_box => {
                // Word shows an entry as it stands, also in a run of capitals.
                self.run_of_its_own(choice, &[b"caps", b"smallCaps"], "", word)
            }
            _ => None,
        };
        let seat: Option<&Range<usize>> = self.seat.as_ref().map(|seat| &seat.range);
        self.parts
            .iter()
            .map(|part| {
                let text: Option<&String> = shown.as_ref().filter(|_| Some(part) == seat);
                (part.clone(), text.cloned().unwrap_or_default())
            })
            .collect()
    }

    fn check_box_run(&self, size: Option<&str>, is_checked: bool, word: &str) -> Option<String> {
        let character: String = if is_checked {
            CHECKED_BOX_CHAR
        } else {
            EMPTY_BOX_CHAR
        }
        .to_string();
        let sizes: String = size.map_or_else(String::new, |size| {
            ["sz", "szCs"]
                .map(|name| format!("<{word}{name} {}val=\"{}\"/>", self.attribute, escape(size)))
                .concat()
        });
        let replaced: &[&[u8]] = if size.is_some() {
            &[b"sz", b"szCs"]
        } else {
            &[]
        };
        self.run_of_its_own(&character, replaced, &sizes, word)
    }

    /// `text` in a run with the properties of the one around the seat, except those
    /// `left_out`, and with those `added`. The run around the seat goes on behind it.
    fn run_of_its_own(
        &self,
        text: &str,
        left_out: &[&[u8]],
        added: &str,
        word: &str,
    ) -> Option<String> {
        let seat: &Seat<'_> = self.seat.as_ref()?;
        Some(format!(
            "</{word}r>{tag}<{word}rPr>{properties}{added}</{word}rPr>\
             <{word}t xml:space=\"preserve\">{text}</{word}t></{word}r>{tag}{own_properties}",
            tag = seat.tag,
            properties = properties_without(left_out, seat.properties)?,
            text = escape(text),
            own_properties = seat.properties,
        ))
    }
}

/// `xml` with the check boxes and lists of its form fields written as text, or `None`
/// when it has none or is not well-formed, which is left for docx-rs to report.
pub(super) fn as_text(xml: &str) -> Option<String> {
    if !["ffData", "FORMCHECKBOX", "FORMDROPDOWN"]
        .iter()
        .any(|sign| xml.contains(sign))
    {
        return None;
    }
    // The reader does not count a byte order mark in its positions.
    let (byte_order_mark, xml) = xml.split_at(xml.len() - xml.trim_start_matches('\u{FEFF}').len());
    let mut reader = Reader::from_str(xml);
    // The prefix of the root element, with its colon: that of WordprocessingML.
    let mut word: Option<&str> = None;
    let mut runs: Vec<OpenRun<'_>> = Vec::new();
    let mut fields: Vec<OpenField<'_>> = Vec::new();
    let mut edits: Vec<(Range<usize>, String)> = Vec::new();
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
        let is_mark: bool = is_child && is_word(name.as_ref(), word, b"fldChar");
        let is_instruction: bool = is_child && is_word(name.as_ref(), word, b"instrText");
        let ignoring: Option<usize> = fields.iter().position(OpenField::ignores_result);
        let is_ignored: bool = is_child && ignoring.is_some();
        if !(is_properties || is_mark || is_instruction || is_ignored) {
            run.depth += usize::from(!is_empty);
            continue;
        }
        let content: String = if is_empty {
            String::new()
        } else {
            reader.read_text(name).ok()?.decode().ok()?.into_owned()
        };
        let range: Range<usize> = start..reader.buffer_position() as usize;
        if is_properties {
            run.properties = xml.get(range)?;
            continue;
        }
        let mark: Option<String> = is_mark
            .then(|| get_attr_str(element, b"fldCharType"))
            .flatten();
        let mut ended: Option<OpenField<'_>> = None;
        match mark.as_deref() {
            Some("begin") => fields.push(OpenField::begin(element, &content)),
            Some("separate") => {
                if let Some(field) = fields.last_mut() {
                    field.is_in_result = true;
                }
            }
            Some("end") => ended = fields.pop(),
            _ => {
                if let Some(field) = fields.last_mut().filter(|field| !field.is_in_result)
                    && !content.is_empty()
                {
                    field.instruction.push_str(&content);
                    field.seat.get_or_insert(Seat {
                        range: range.clone(),
                        tag: run.tag,
                        properties: run.properties,
                    });
                }
            }
        }
        // What stands in the ignored result of a field goes with that field.
        if let Some(outer) = ignoring.and_then(|index| fields.get_mut(index)) {
            outer.parts.push(range);
        } else if let Some(mut field) = ended {
            field.parts.push(range);
            let is_in_instruction: bool = fields.iter().any(|outer| !outer.is_in_result);
            edits.extend(field.edits(word, is_in_instruction));
        } else if let Some(field) = fields.last_mut()
            && (is_mark || !field.is_in_result)
        {
            field.parts.push(range);
        }
    }
    if edits.is_empty() {
        return None;
    }
    edits.sort_by_key(|(range, _)| range.start);
    let mut written = String::from(byte_order_mark);
    let mut copied: usize = 0;
    for (range, text) in edits {
        written.push_str(xml.get(copied..range.start)?);
        written.push_str(&text);
        copied = range.end;
    }
    written.push_str(xml.get(copied..)?);
    Some(written)
}

/// The check box or the list in the content of a field's first `w:fldChar`.
fn form_data(content: &str) -> Option<FormData> {
    let mut reader = Reader::from_str(content);
    let mut is_list: Option<bool> = None;
    let mut size: Option<String> = None;
    let mut has_auto_size: bool = false;
    let mut checked: Option<bool> = None;
    let mut default: Option<String> = None;
    let mut result: Option<String> = None;
    let mut entries: Vec<String> = Vec::new();
    loop {
        let event: Event<'_> = reader.read_event().ok()?;
        let (Event::Start(element) | Event::Empty(element)) = &event else {
            if matches!(event, Event::Eof) {
                break;
            }
            continue;
        };
        let value: Option<String> = get_attr_str(element, b"val");
        match element.local_name().as_ref() {
            b"checkBox" => is_list = Some(false),
            b"ddList" => is_list = Some(true),
            b"size" => size = value,
            b"sizeAuto" => has_auto_size = is_on(value.as_deref()),
            b"checked" => checked = Some(is_on(value.as_deref())),
            b"default" => default = Some(value.unwrap_or_else(|| "on".to_string())),
            b"result" => result = value,
            b"listEntry" => entries.push(value.unwrap_or_default()),
            _ => {}
        }
    }
    if !is_list? {
        return Some(FormData::CheckBox {
            size: size.filter(|size| {
                !has_auto_size
                    && size
                        .parse::<f64>()
                        .is_ok_and(|half_points| half_points > 0.0)
            }),
            is_checked: checked.unwrap_or_else(|| default.is_some_and(|value| is_on(Some(&value)))),
        });
    }
    let entry = |index: &str| entries.get(index.parse::<usize>().ok()?);
    let choice: Option<&String> = result
        .as_deref()
        .and_then(entry)
        .or_else(|| entry(default.as_deref().unwrap_or("0")));
    Some(FormData::List {
        choice: choice.map_or(NO_ENTRY, String::as_str).to_string(),
    })
}

/// The meaning of the `w:val` of an ST_OnOff element, which is on without one.
fn is_on(value: Option<&str>) -> bool {
    !matches!(value, Some("0" | "false" | "off"))
}

#[cfg(test)]
#[path = "docx_form_fields_tests.rs"]
mod tests;
