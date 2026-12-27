//! Keep Typst from repeating a hyphen at the start of the next line.
//!
//! Where a line ends after a hyphen of the text, the spelling rules of some
//! languages ask for a second one at the start of the next line, and Typst adds it
//! (`should_repeat_hyphen` of typst-layout 0.15.1). Word, PowerPoint and Excel never
//! do (issue #2409), and Typst has no setting for it.
//!
//! Typst looks for the hyphen at the very end of the text of a line, where a
//! [`HYPHEN_GUARD`] after it hides it. The guard has no glyph and no width, and a line
//! can end before the same characters as without it (UAX #14, LB9). Kerning and
//! ligatures reach across it. `word_text_layer` takes it out of the finished pages.
//!
//! In an address, Typst ends lines by rules of its own, up to the first character that
//! an address cannot hold. A guard would be one, so an address is set in no language
//! instead, and its hyphens stay as they are.
//!
//! Typst avoids two justified lines in a row that both end with a dash. It does not see
//! a guarded hyphen, so such lines are no longer avoided.
//!
//! TODO(run by run): an address whose hyphen is in another run than its `://` or `www.`
//! is not recognized, so it breaks like other text after that hyphen.

use std::cell::Cell;
use std::ops::Range;

use crate::ir::DocumentLanguage;
use crate::render::word_text_layer::{HYPHEN_GUARD, WORD_JOINER, ZERO_WIDTH_SPACE};

/// The languages in which Typst repeats a hyphen, in Spanish only before a small letter.
const REPEATING_LANGUAGES: [&str; 7] = ["cs", "dsb", "es", "hr", "pl", "pt", "sk"];

thread_local! {
    static GUARDS_HYPHENS: Cell<bool> = const { Cell::new(false) };
}

/// Run `operation`, which writes the text of a document in `language`, with the hyphens
/// guarded if Typst would repeat them. The enclosing state comes back even when
/// generation panics.
pub(in super::super) fn with_hyphens_guarded_in<T>(
    language: Option<&DocumentLanguage>,
    operation: impl FnOnce() -> T,
) -> T {
    let repeats: bool =
        language.is_some_and(|language| REPEATING_LANGUAGES.contains(&language.language.as_str()));
    GUARDS_HYPHENS.with(|guards| {
        let previous: bool = guards.replace(repeats);
        let result = std::panic::catch_unwind(std::panic::AssertUnwindSafe(operation));
        guards.set(previous);
        match result {
            Ok(value) => value,
            Err(panic) => std::panic::resume_unwind(panic),
        }
    })
}

/// The markup that `escape` gives for `text`, with no hyphen that Typst would repeat.
pub(super) fn escape_with_guarded_hyphens(text: &str, escape: impl Fn(&str) -> String) -> String {
    if !guards_hyphens_of(text) {
        return escape(text);
    }
    guarded(text, &escape, |address| {
        format!("#text(lang: \"zxx\", region: none)[{}];", escape(address))
    })
}

/// `text`, which goes into a string of Typst, with guarded hyphens.
///
/// TODO(string): it cannot change the language of an address, whose hyphens Typst still
/// repeats.
pub(super) fn guard_hyphens_of_string(text: &str) -> String {
    if !guards_hyphens_of(text) {
        return text.to_string();
    }
    guarded(text, str::to_string, str::to_string)
}

fn guards_hyphens_of(text: &str) -> bool {
    GUARDS_HYPHENS.with(Cell::get) && text.contains('-')
}

/// `text` with its addresses written by `write_address`, and what stands between them
/// guarded and written by `write_text`.
fn guarded(
    text: &str,
    write_text: impl Fn(&str) -> String,
    write_address: impl Fn(&str) -> String,
) -> String {
    let mut written = String::with_capacity(text.len());
    let mut start: usize = 0;
    for address in hyphenated_addresses(text) {
        written.push_str(&write_text(&with_guards(&text[start..address.start])));
        written.push_str(&write_address(&text[address.clone()]));
        start = address.end;
    }
    written.push_str(&write_text(&with_guards(&text[start..])));
    written
}

/// The words of `text` that hold an address, as Typst finds one, and a hyphen.
///
/// The whole word counts, so that kerning is lost only beside its spaces.
fn hyphenated_addresses(text: &str) -> impl Iterator<Item = Range<usize>> {
    let mut start: usize = 0;
    text.split_inclusive(char::is_whitespace)
        .filter_map(move |word| {
            let range: Range<usize> = start..start + word.trim_end().len();
            start += word.len();
            (word.contains('-') && (word.contains("://") || word.contains("www."))).then_some(range)
        })
}

/// `text` with a guard after each hyphen that Typst could repeat.
fn with_guards(text: &str) -> String {
    let mut written = String::with_capacity(text.len());
    let mut characters = text.chars().peekable();
    while let Some(character) = characters.next() {
        written.push(character);
        // Between a hyphen and one of these, no line ends, or only a forced one, after
        // which Typst repeats nothing. A superscript such as "-1" keeps the glyphs that
        // some fonts have for it.
        // A place for a line end hides the hyphen by itself.
        let needs_no_guard = |next: &char| {
            matches!(
                *next,
                '0'..='9' | ' ' | '\r' | '\n' | WORD_JOINER | ZERO_WIDTH_SPACE
            )
        };
        if character == '-' && !characters.peek().is_some_and(needs_no_guard) {
            written.push(HYPHEN_GUARD);
        }
    }
    written
}
