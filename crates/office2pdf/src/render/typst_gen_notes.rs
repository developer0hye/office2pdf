//! The marks of notes: the number at the reference and the one in the note.
//!
//! Word prints both as text of the runs that hold them, at the places of these runs. A
//! note may have its number in the middle, twice or not at all. The place and the look of
//! Typst's marks are fixed, but they carry the links between the reference and the note
//! and the tags of an accessible PDF. So the marks stay Typst's, and the rules of
//! [`write_note_preamble`] put them where the runs stand.

use super::*;

/// The number of a note in its own text.
const NUMBER_IN_NOTE: &str = "#o2p-note-number;";

/// What the markup of a reference starts with. In text, the `#` is escaped.
const REFERENCE_OPENING: &str = "#footnote[";

/// Whether `source` has a note, and so needs the rules of [`write_note_preamble`].
pub(in super::super) fn source_has_notes(source: &str) -> bool {
    source.contains(REFERENCE_OPENING)
}

/// Write the rules that take from the marks of Typst their format, a superscript of the text
/// around them, and their gaps. The gap before a reference would take a space with it.
pub(in super::super) fn write_note_preamble(out: &mut String) {
    out.push_str(
        r#"#show footnote: reference => {
  show h: none
  show super.where(typographic: true): mark => mark.body
  reference
}
#let o2p-note-number = [#metadata(none)<o2p-note-number>]
#show footnote.entry: entry => {
  show <o2p-note-number>: {
    show h: none
    show <o2p-note-text>: none
    show super.where(typographic: true): mark => mark.body
    entry
  }
  entry.note.body
}
"#,
    );
}

/// Put `number` where the markup in `out` from `start` on has the number of a note.
fn write_number_from(out: &mut String, start: usize, number: &str) {
    let markup: String = out.split_off(start);
    out.push_str(&markup.replace(NOTE_NUMBER_CHAR, number));
}

/// Finish the markup in `out` from `start` on, a run of a note that has its number.
pub(super) fn write_number_in_note(out: &mut String, start: usize) {
    write_number_from(out, start, NUMBER_IN_NOTE);
}

/// Write the reference `run` to the note whose markup is `content`.
///
/// The number is text of `run`. An invisible one takes no place in the line, while the note
/// is still set and counted.
pub(super) fn write_reference(
    out: &mut String,
    run: &Run,
    content: &str,
    place: RunPlace,
    run_line_metrics: Option<RunLineMetrics<'_>>,
) {
    let note: String = format!("{REFERENCE_OPENING}#[{content}]<o2p-note-text>];");
    if run.style.color_alpha == Some(0.0) {
        let _ = write!(out, "#{{show footnote: none; [{note}]}}");
        return;
    }
    let number = Run {
        text: NOTE_NUMBER_CHAR.to_string(),
        style: run.style.clone(),
        href: run.href.clone(),
        footnote: None,
        inline_box: None,
    };
    let start: usize = out.len();
    write_text_run(out, &number, place, None, run_line_metrics);
    write_number_from(out, start, &note);
}
