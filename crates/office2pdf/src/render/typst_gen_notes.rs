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

/// What marks the text of a note in the markup. In text, the `<` is escaped.
const NOTE_TEXT: &str = "<o2p-note-text>";

/// Whether `source` has a note, and so needs the rules of [`write_note_preamble`].
pub(in super::super) fn source_has_notes(source: &str) -> bool {
    source.contains(NOTE_TEXT)
}

/// Write the rules that take from the marks of Typst their format, a superscript of the text
/// around them, and their gaps. The gap before a reference would take a space with it.
///
/// `source` is the markup that follows them.
pub(in super::super) fn write_note_preamble(out: &mut String, source: &str) {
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
    if source.contains(NOTE_ON_PAGE) {
        // The notes of a page are few, those of the document can be many.
        let _ = writeln!(
            out,
            "#let o2p-number-on-page(numbers) = {{
  let page = here().page()
  let notes = query(selector({NOTE_ON_PAGE}).before(here()))
  let number = 0
  while number < notes.len() and notes.at(-1 - number).location().page() == page {{ number += 1 }}
  numbers.at(calc.max(number, 1) - 1, default: str(number))
}}"
        );
    }
    for format in NUMBER_FORMATS_ON_PAGE {
        let numbers: String = numbers_on_page(format);
        if source.contains(&numbers) {
            let _ = write!(out, "#let {numbers} = (");
            for number in 1..=NUMBERS_ON_PAGE {
                let _ = write!(out, "\"{}\", ", escape_typst_string(&format.format(number)));
            }
            out.push_str(")\n");
        }
    }
}

/// What marks a note whose number is that on its page.
const NOTE_ON_PAGE: &str = "<o2p-note-on-page>";

/// The numbers that are ready for the notes of one page. More notes get decimal ones.
const NUMBERS_ON_PAGE: u32 = 60;

const NUMBER_FORMATS_ON_PAGE: [NoteNumberFormat; 9] = [
    NoteNumberFormat::Decimal,
    NoteNumberFormat::LowerLetter,
    NoteNumberFormat::UpperLetter,
    NoteNumberFormat::LowerRoman,
    NoteNumberFormat::UpperRoman,
    NoteNumberFormat::Symbols,
    NoteNumberFormat::EnclosedCircle,
    NoteNumberFormat::Ganada,
    NoteNumberFormat::Chosung,
];

/// The name of the numbers of a page in `format`.
fn numbers_on_page(format: NoteNumberFormat) -> String {
    format!("o2p-note-numbers-{}", format as u8)
}

/// Whether something stands on the line for the note that `run` references, if any.
pub(super) fn prints_mark(run: &Run) -> bool {
    run.footnote.as_ref().is_some_and(|note| {
        run.style.color_alpha != Some(0.0) && note.mark != FootnoteMark::Custom(String::new())
    })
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

/// Write the reference `run` to the note with `mark` whose markup is `content`.
///
/// The mark is text of `run`. An invisible one takes no place in the line, while the note is
/// still set and counted.
pub(super) fn write_reference(
    out: &mut String,
    run: &Run,
    mark: &FootnoteMark,
    content: &str,
    place: RunPlace,
    run_line_metrics: Option<RunLineMetrics<'_>>,
) {
    let write_mark = |out: &mut String, text: String| {
        let mark = Run {
            text,
            style: run.style.clone(),
            href: run.href.clone(),
            footnote: None,
            inline_box: None,
        };
        write_text_run(out, &mark, place, None, run_line_metrics);
    };
    let numbering: String = match mark {
        FootnoteMark::Automatic => String::new(),
        FootnoteMark::Number(number) => {
            format!("(numbering: _ => \"{}\")", escape_typst_string(number))
        }
        FootnoteMark::NumberOnPage(format) => {
            format!(
                "(numbering: _ => o2p-number-on-page({}))",
                numbers_on_page(*format)
            )
        }
        // The format is in the numbering, because it can draw some characters in another font
        // or as capitals.
        FootnoteMark::Custom(mark) => {
            let mut markup = String::new();
            write_mark(&mut markup, mark.clone());
            format!("(numbering: _ => [{markup}])")
        }
    };
    let end: &str = match mark {
        FootnoteMark::NumberOnPage(_) => NOTE_ON_PAGE,
        _ => ";",
    };
    let note: String = format!("#footnote{numbering}[#[{content}]{NOTE_TEXT}]{end}");
    if run.style.color_alpha == Some(0.0) {
        let _ = write!(out, "#{{show footnote: none; [{note}]}}");
    } else if matches!(mark, FootnoteMark::Custom(_)) {
        out.push_str(&note);
    } else {
        let start: usize = out.len();
        write_mark(out, NOTE_NUMBER_CHAR.to_string());
        write_number_from(out, start, &note);
    }
}
