//! Write what a Strict package writes in its own way as a Transitional package does.
//!
//! ISO 29500 has two forms of WordprocessingML. Word can save either, and docx-rs and the
//! raw-XML scans know the names and values of the Transitional one. Word reads the lengths
//! of the Strict form in every package, and so does [`with_plain_values`].

use std::ops::Range;

use quick_xml::Reader;
use quick_xml::events::Event;

use super::docx_toggles::{Edit, rewrite};

/// What the relationship types of a Strict package start with.
const STRICT_TYPES: &str = "http://purl.oclc.org/ooxml/officeDocument/relationships/";
const TRANSITIONAL_TYPES: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/";

/// The relationships part `xml` with the types of a Transitional package, or `None` when it
/// has no others. docx-rs finds the styles, the numbering, the headers, the footers and the
/// pictures by these types (issue #2243).
///
/// The types of the package properties differ in more than their start, so what they become
/// here is in neither form. Nothing looks for them.
pub(super) fn with_transitional_types(xml: &str) -> Option<String> {
    rewrite(xml, |xml| {
        let edits: Vec<Edit> = xml
            .match_indices(STRICT_TYPES)
            // The target of a link can be the same address.
            .filter(|(at, _)| {
                xml[..*at]
                    .trim_end_matches(['"', '\''])
                    .trim_end()
                    .strip_suffix('=')
                    .is_some_and(|name| name.trim_end().ends_with("Type"))
            })
            .map(|(at, types)| (at..at + types.len(), TRANSITIONAL_TYPES.to_string()))
            .collect();
        Some(edits)
    })
}

/// The part `xml` with whole numbers for its lengths, or `None` when it has only those or is
/// not well-formed, which is left for docx-rs to report.
pub(super) fn with_plain_values(xml: &str) -> Option<String> {
    rewrite(xml, |xml| {
        let mut reader = Reader::from_str(xml);
        let mut edits: Vec<Edit> = Vec::new();
        // The prefix of the root element: that of WordprocessingML.
        let mut word: Option<Vec<u8>> = None;
        loop {
            let start: usize = reader.buffer_position() as usize;
            let event: Event<'_> = reader.read_event().ok()?;
            let end: usize = reader.buffer_position() as usize;
            let name = match &event {
                Event::Start(tag) | Event::Empty(tag) => tag.name(),
                Event::Eof => return Some(edits),
                _ => continue,
            };
            let (local_name, prefix) = name.decompose();
            let prefix: &[u8] = prefix.map_or(b"", |prefix| prefix.into_inner());
            if word.get_or_insert_with(|| prefix.to_vec()) != prefix {
                continue;
            }
            if let Some(units) = units_per_point(local_name.as_ref()) {
                edits.extend(whole_numbers(xml.get(start..end)?, start, units));
            }
        }
    })
}

/// How many of the units in the attributes of `element` make a point, if they are lengths.
fn units_per_point(element: &[u8]) -> Option<f64> {
    match element {
        b"sz" | b"szCs" | b"kern" | b"position" => Some(2.0),
        b"spacing" | b"ind" | b"tab" | b"framePr" | b"fitText" | b"trHeight" | b"gridCol"
        | b"tblW" | b"tblInd" | b"tblCellSpacing" | b"tcW" | b"wBefore" | b"wAfter" | b"top"
        | b"start" | b"left" | b"bottom" | b"end" | b"right" | b"tblpPr" | b"pgSz" | b"pgMar"
        | b"cols" | b"col" | b"lnNumType" | b"defaultTabStop" => Some(20.0),
        _ => None,
    }
}

/// The edits that make whole numbers of the lengths in `tag`, which starts at `start`.
fn whole_numbers(tag: &str, start: usize, units_per_point: f64) -> impl Iterator<Item = Edit> {
    let mut at: usize = start;
    // The values of the attributes, and what stands between them, which is no length.
    tag.split(['"', '\'']).filter_map(move |value| {
        let range: Range<usize> = at..at + value.len();
        at = range.end + 1;
        Some((range, whole_number(value, units_per_point)?.to_string()))
    })
}

/// The number of units that `value` is, or `None` if it is a whole number already or neither
/// a length nor a percentage, which counts in fiftieths.
fn whole_number(value: &str, units_per_point: f64) -> Option<i64> {
    let number: &str =
        value.trim_end_matches(|last: char| last.is_ascii_alphabetic() || last == '%');
    let factor: f64 = match &value[number.len()..] {
        "pt" => units_per_point,
        "pc" | "pi" => 12.0 * units_per_point,
        "in" => 72.0 * units_per_point,
        "cm" => 72.0 / 2.54 * units_per_point,
        "mm" => 72.0 / 25.4 * units_per_point,
        "%" => 50.0,
        "" if number.contains('.') => 1.0,
        _ => return None,
    };
    let units: f64 = number.parse::<f64>().ok()? * factor;
    // Word cuts off a fraction. 5.08cm have none: they are 2880 twips.
    Some((units + 1e-6_f64.copysign(units)) as i64)
}

#[cfg(test)]
#[path = "docx_strict_forms_tests.rs"]
mod tests;
