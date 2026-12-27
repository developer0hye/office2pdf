//! Tell docx-rs how far the runs of a part are raised or lowered.
//!
//! docx-rs drops `w:position`, in the styles too. It keeps `w:fitText`, a number that this
//! converter has no use for, so [`mark`] writes the position as one with an identifier of
//! its own, and [`of_run`] reads it back. The styles then hand it down like any other
//! property.
//!
//! TODO(docx-rs): read `w:position` there.
//!
//! TODO(list labels): Word raises the label of a list too where its level says so. The
//! numbering part keeps its positions, which nothing reads.

use quick_xml::Reader;
use quick_xml::events::Event;

use super::docx_run_characters::is_word;
use super::docx_toggles::{Edit, rewrite};
use super::units::half_points_to_pt;
use super::xml_util::get_attr_str;

/// The identifier of a `w:fitText` that states a position.
const MARK_ID: u32 = 0x6f32_7066;

/// What the mark adds to the position, because docx-rs reads no negative width.
const OFFSET: i64 = 100_000;

/// How far Word lets a run be raised or lowered, in half points: 1584pt.
const LARGEST_POSITION: i64 = 3168;

/// How far the serialized `w:rPr` of a run raises it, in points.
pub(super) fn of_run(run_property: &serde_json::Value) -> Option<f64> {
    let mark = run_property.get("fitText")?;
    (mark.get("id")?.as_u64()? == u64::from(MARK_ID)).then_some(())?;
    Some(half_points_to_pt(
        (mark.get("val")?.as_i64()? - OFFSET) as f64,
    ))
}

/// The part `xml` with each `w:position` as a mark that [`of_run`] can read, or `None` when
/// it has none or is not well-formed, which is left for docx-rs to report.
pub(super) fn mark(xml: &str) -> Option<String> {
    if !xml.contains("position ") {
        return None;
    }
    rewrite(xml, marks)
}

fn marks(xml: &str) -> Option<Vec<Edit>> {
    let mut reader = Reader::from_str(xml);
    let mut positions: Vec<Edit> = Vec::new();
    let mut fitted_widths: Vec<Edit> = Vec::new();
    // The prefix of the root element, with its colon: that of WordprocessingML.
    let mut word: Option<&str> = None;
    loop {
        let start: usize = reader.buffer_position() as usize;
        let (element, is_empty) = match reader.read_event().ok()? {
            Event::Start(element) => (element, false),
            Event::Empty(element) => (element, true),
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
        // The properties before a tracked change say nothing about the text.
        if is_word(name.as_ref(), word, b"rPrChange") && !is_empty {
            reader.read_to_end(name).ok()?;
            continue;
        }
        let is_position: bool = is_word(name.as_ref(), word, b"position");
        if !is_position && !is_word(name.as_ref(), word, b"fitText") {
            continue;
        }
        if !is_empty {
            reader.read_to_end(name).ok()?;
        }
        let range = start..reader.buffer_position() as usize;
        if is_position {
            let half_points: Option<i64> =
                get_attr_str(&element, b"val").and_then(|value| value.trim().parse().ok());
            let mark: String = half_points.map_or_else(String::new, |half_points| {
                format!(
                    "<{word}fitText {word}val=\"{}\" {word}id=\"{MARK_ID}\"/>",
                    OFFSET + half_points.clamp(-LARGEST_POSITION, LARGEST_POSITION)
                )
            });
            positions.push((range, mark));
        } else {
            // It stands behind the position and would take its place.
            fitted_widths.push((range, String::new()));
        }
    }
    if positions.is_empty() {
        return None;
    }
    positions.append(&mut fitted_widths);
    Some(positions)
}

#[cfg(test)]
#[path = "docx_raised_text_tests.rs"]
mod tests;
