//! The numbers of notes, which `w:footnotePr` and `w:endnotePr` set for each section.
//!
//! Measured with Word 16.118 for Mac (issue #2873): a section without these properties has the
//! defaults, not those of the section before it, and Word does not print what
//! `word/settings.xml` states in their place. Footnotes and endnotes count for themselves.

use quick_xml::events::{BytesStart, Event};

use super::notes::{NoteKind, NoteReference};
use crate::ir::{FootnoteMark, NoteNumberFormat};
use crate::parser::xml_util::OOXML_XML_VERSION;

/// A reference in the order of the document.
#[derive(Debug, Clone, PartialEq, Eq)]
pub(super) struct CountedReference {
    pub(super) reference: NoteReference,
    /// `w:customMarkFollows`: the text after the reference is the mark of the note.
    pub(super) has_custom_mark: bool,
    /// The number of the note. One with a mark of its own is not counted, but Word prints
    /// the next number for a `w:footnoteRef` in its text.
    pub(super) number: FootnoteMark,
}

#[derive(Debug, Clone, Copy, Default, PartialEq, Eq)]
enum Restart {
    #[default]
    Never,
    EachSection,
    EachPage,
}

/// How a section numbers its notes of one kind.
#[derive(Debug, Clone, Copy)]
struct NoteNumbering {
    format: NoteNumberFormat,
    /// `w:numStart`. Word adds it to the count, so it moves the numbers of a section that goes
    /// on with those of the last one too.
    start: u32,
    restart: Restart,
}

impl NoteNumbering {
    fn default_of(kind: NoteKind) -> Self {
        Self {
            format: match kind {
                NoteKind::Footnote => NoteNumberFormat::Decimal,
                NoteKind::Endnote => NoteNumberFormat::LowerRoman,
            },
            start: 1,
            restart: Restart::Never,
        }
    }

    /// Take the property that `element`, a child of `w:footnotePr` or `w:endnotePr`, states.
    ///
    /// TODO(rare formats): Word has more of them, such as `decimalZero` and
    /// `ideographDigital`. Their notes get decimal numbers.
    fn read(&mut self, element: &BytesStart) {
        let Some(value) = attribute(element, b"val") else {
            return;
        };
        match element.local_name().as_ref() {
            b"numFmt" => {
                self.format = match value.as_str() {
                    "lowerLetter" => NoteNumberFormat::LowerLetter,
                    "upperLetter" => NoteNumberFormat::UpperLetter,
                    "lowerRoman" => NoteNumberFormat::LowerRoman,
                    "upperRoman" => NoteNumberFormat::UpperRoman,
                    "chicago" => NoteNumberFormat::Symbols,
                    "decimalEnclosedCircle" => NoteNumberFormat::EnclosedCircle,
                    "ganada" => NoteNumberFormat::Ganada,
                    "chosung" => NoteNumberFormat::Chosung,
                    _ => NoteNumberFormat::Decimal,
                }
            }
            b"numStart" => self.start = value.parse().unwrap_or(1),
            b"numRestart" => {
                self.restart = match value.as_str() {
                    "eachSect" => Restart::EachSection,
                    "eachPage" => Restart::EachPage,
                    _ => Restart::Never,
                }
            }
            _ => {}
        }
    }
}

/// The notes of one kind as far as the document was read.
struct NoteCount {
    kind: NoteKind,
    numbering: NoteNumbering,
    counted: u32,
}

impl NoteCount {
    fn new(kind: NoteKind) -> Self {
        Self {
            kind,
            numbering: NoteNumbering::default_of(kind),
            counted: 0,
        }
    }

    /// Give the notes in `section` their numbers. The properties of a section stand at its end.
    fn close_section(&mut self, section: &mut [CountedReference]) {
        let NoteNumbering {
            format,
            start,
            restart,
        } = std::mem::replace(&mut self.numbering, NoteNumbering::default_of(self.kind));
        let mut next: u32 = start;
        if restart == Restart::Never {
            next = next.saturating_add(self.counted);
        }
        for note in section
            .iter_mut()
            .filter(|note| note.reference.kind == self.kind)
        {
            note.number = if restart == Restart::EachPage && !note.has_custom_mark {
                FootnoteMark::NumberOnPage(format)
            } else {
                FootnoteMark::Number(format.format(next))
            };
            if !note.has_custom_mark {
                next = next.saturating_add(1);
                self.counted += 1;
            }
        }
    }
}

/// The references of the document part `xml` for which `has_note` holds, with their numbers.
/// Those that a tracked change has removed do not count.
pub(super) fn number_references(
    xml: &str,
    has_note: impl Fn(NoteReference) -> bool,
) -> Vec<CountedReference> {
    let mut references: Vec<CountedReference> = Vec::new();
    let mut section_start: usize = 0;
    // The paragraph that states the properties of a section belongs to it, and its text
    // follows them. A text box in it has paragraphs too.
    let mut open_paragraphs: usize = 0;
    let mut last_paragraph: Option<usize> = None;
    let mut counts: [NoteCount; 2] = [NoteKind::Footnote, NoteKind::Endnote].map(NoteCount::new);
    let mut properties_of: Option<NoteKind> = None;
    let mut reader = quick_xml::Reader::from_str(xml);
    // Also `<w:sectPr/>` ends a section.
    reader.config_mut().expand_empty_elements = true;

    loop {
        match reader.read_event() {
            Ok(Event::Start(element))
                if matches!(
                    element.local_name().as_ref(),
                    b"del" | b"moveFrom" | b"Fallback" | b"sectPrChange"
                ) =>
            {
                if reader.read_to_end(element.name()).is_err() {
                    break;
                }
            }
            Ok(Event::Start(element)) => {
                match element.local_name().as_ref() {
                    b"footnotePr" => properties_of = Some(NoteKind::Footnote),
                    b"endnotePr" => properties_of = Some(NoteKind::Endnote),
                    b"p" => open_paragraphs += 1,
                    _ => {}
                }
                if let Some(count) = counts
                    .iter_mut()
                    .find(|count| properties_of == Some(count.kind))
                {
                    count.numbering.read(&element);
                }
                if let Some(reference) =
                    NoteReference::from_element(&element).filter(|reference| has_note(*reference))
                {
                    references.push(CountedReference {
                        reference,
                        has_custom_mark: matches!(
                            attribute(&element, b"customMarkFollows").as_deref(),
                            Some("1" | "true" | "on")
                        ),
                        number: FootnoteMark::Automatic,
                    });
                }
            }
            Ok(Event::End(element)) => match element.local_name().as_ref() {
                b"footnotePr" | b"endnotePr" => properties_of = None,
                b"sectPr" => last_paragraph = Some(open_paragraphs),
                b"p" => {
                    if last_paragraph == Some(open_paragraphs) {
                        for count in &mut counts {
                            count.close_section(&mut references[section_start..]);
                        }
                        section_start = references.len();
                        last_paragraph = None;
                    }
                    open_paragraphs = open_paragraphs.saturating_sub(1);
                }
                _ => {}
            },
            Ok(Event::Eof) | Err(_) => break,
            _ => {}
        }
    }
    for count in &mut counts {
        count.close_section(&mut references[section_start..]);
    }
    references
}

pub(super) fn attribute(element: &BytesStart, name: &[u8]) -> Option<String> {
    element
        .attributes()
        .flatten()
        .find(|attribute| attribute.key.local_name().as_ref() == name)?
        .normalized_value(OOXML_XML_VERSION)
        .ok()
        .map(|value| value.to_string())
}
