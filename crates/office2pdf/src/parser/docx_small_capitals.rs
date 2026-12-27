//! Tell docx-rs which runs of a part have small capitals.
//!
//! docx-rs drops `w:smallCaps`, wherever it stands. The property toggles between the styles
//! ([`super::docx_toggles`]), so [`SmallCapitals`] settles it for every run and writes the
//! result into the `w:rPr` of the run, as an element that docx-rs keeps there and that no
//! document has there: a `w:ptab` aligned to the right for a run with small capitals, and
//! to the left for one whose styles or properties say that it has none. [`of_run`] reads it.
//!
//! The rules were measured in Word for Mac 16.118 (issue #3035). The label of a list never
//! has small capitals, whether its level, the mark of its paragraph or a style asks for
//! them, so the numbering part stays as it is.
//!
//! TODO(docx-rs): read `w:smallCaps` there, and keep only the toggling here.
//!
//! TODO(conditional table formatting): a `w:smallCaps` in a `w:tblStylePr` gives them to the
//! text for which nothing else states any, see [`super::docx`]. In Word it toggles too.

use std::cell::OnceCell;
use std::ops::Range;

use quick_xml::Reader;
use quick_xml::events::Event;

use super::docx_run_characters::is_word;
use super::docx_toggles::{Edit, RunProperties, Style, Styles, children, rewrite, take_child};

const SMALL_CAPS: &str = "smallCaps";

const ON: &str = "right";
const OFF: &str = "left";

/// Whether the serialized `w:rPr` of a run says that it has small capitals.
pub(super) fn of_run(run_property: &serde_json::Value) -> Option<bool> {
    run_property
        .get("positionalTab")?
        .get("alignment")?
        .as_str()
        .map(of_mark)
}

/// Whether a run with a mark of this alignment has small capitals.
pub(super) fn of_mark(alignment: &str) -> bool {
    alignment == ON
}

/// What the styles part says about small capitals.
pub(super) struct SmallCapitals<'a> {
    styles_xml: &'a str,
    styles: OnceCell<Styles>,
}

impl<'a> SmallCapitals<'a> {
    pub(super) fn new(styles_xml: &'a str) -> Self {
        Self {
            styles_xml,
            styles: OnceCell::new(),
        }
    }

    /// The part `xml` with a mark in the runs that [`of_run`] can tell about, or `None` when
    /// it has none or is not well-formed, which is left for docx-rs to report.
    pub(super) fn mark_runs(&self, xml: &str) -> Option<String> {
        if !self.styles_xml.contains(SMALL_CAPS) && !xml.contains(SMALL_CAPS) {
            return None;
        }
        let styles: &Styles = self
            .styles
            .get_or_init(|| Styles::read(self.styles_xml, SMALL_CAPS).unwrap_or_default());
        rewrite(xml, |xml| marks(xml, styles))
    }
}

/// An open element of a part.
enum Open<'s> {
    /// One that only holds others.
    Other,
    Table(Option<&'s Style>),
    TextBox,
    Paragraph(Option<&'s Style>),
}

fn marks(xml: &str, styles: &Styles) -> Option<Vec<Edit>> {
    let mut reader = Reader::from_str(xml);
    let mut edits: Vec<Edit> = Vec::new();
    let mut open: Vec<Open<'_>> = Vec::new();
    // The prefix of the root element, with its colon: that of WordprocessingML.
    let mut word: Option<&str> = None;
    loop {
        let start: usize = reader.buffer_position() as usize;
        let tag = match reader.read_event().ok()? {
            Event::Start(tag) => tag,
            Event::End(_) => {
                open.pop()?;
                continue;
            }
            Event::Eof => return Some(edits),
            _ => continue,
        };
        let name = tag.name();
        let local_name = tag.local_name();
        let word: &str = match word {
            Some(prefix) => prefix,
            None => {
                let length: usize = name.as_ref().len() - local_name.as_ref().len();
                word.insert(xml.get(start + 1..start + 1 + length)?)
            }
        };
        if !is_word(name.as_ref(), word, local_name.as_ref()) {
            open.push(Open::Other);
            continue;
        }
        let mut style_of = |properties: &[u8], style: &[u8]| -> Option<Option<String>> {
            let Some(range) = take_child(&mut reader, word, properties) else {
                return Some(None);
            };
            Some(
                children(xml, &range)?
                    .iter()
                    .find(|property| property.is(style))
                    .and_then(|style| style.value()),
            )
        };
        open.push(match local_name.as_ref() {
            b"tbl" => {
                let id: Option<String> = style_of(b"tblPr", b"tblStyle")?;
                Open::Table(id.and_then(|id| styles.table.get(&id)))
            }
            b"p" => {
                let id: Option<String> = style_of(b"pPr", b"pStyle")?;
                Open::Paragraph(styles.paragraph_style(id.as_deref()))
            }
            b"txbxContent" => Open::TextBox,
            b"r" => {
                let run_start: usize = reader.buffer_position() as usize;
                let range: Option<Range<usize>> = take_child(&mut reader, word, b"rPr");
                let own: RunProperties = match &range {
                    Some(range) => RunProperties::read(xml, range, SMALL_CAPS)?,
                    None => RunProperties::default(),
                };
                if let Some(value) = value_here(styles, &own, &open) {
                    edits.push(mark(xml, word, run_start, range, value)?);
                }
                Open::Other
            }
            _ => Open::Other,
        });
    }
}

/// Whether a run with the direct properties `own` has small capitals in `open`, or `None`
/// if nothing states any.
fn value_here(styles: &Styles, own: &RunProperties, open: &[Open<'_>]) -> Option<bool> {
    let paragraph: Option<&Style> = open.iter().rev().find_map(|open| match open {
        Open::Paragraph(style) => Some(*style),
        _ => None,
    })?;
    let table: Option<&Style> = open
        .iter()
        .rev()
        .find_map(|open| match open {
            Open::Table(style) => Some(*style),
            // The style of a table around a text box does not reach into it.
            Open::TextBox => Some(None),
            _ => None,
        })
        .flatten();
    styles.value(own, paragraph, table.filter(|style| !style.varies))
}

/// The edit that marks a run whose content starts at `run_start` and whose `w:rPr` is at
/// `properties`.
fn mark(
    xml: &str,
    word: &str,
    run_start: usize,
    properties: Option<Range<usize>>,
    value: bool,
) -> Option<Edit> {
    let alignment: &str = if value { ON } else { OFF };
    let mark: String = format!("<{word}ptab {word}alignment=\"{alignment}\"/>");
    let with_properties: String = format!("<{word}rPr>{mark}</{word}rPr>");
    Some(match properties {
        None => (run_start..run_start, with_properties),
        Some(range) => {
            let text: &str = xml.get(range.clone())?;
            let content: usize = range.start + text.find('>')? + 1;
            if content == range.end {
                (range, with_properties)
            } else {
                (content..content, mark)
            }
        }
    })
}

#[cfg(test)]
#[path = "docx_small_capitals_tests.rs"]
mod tests;
