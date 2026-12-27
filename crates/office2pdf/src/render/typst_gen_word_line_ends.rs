//! Let the lines of a Word document end inside a word where Word ends them.
//!
//! Typst follows UAX #14, which knows the text better than Word does: it keeps
//! "COVID-19" and "2021-2027" together, and may end a line after the slash of "and/or".
//! Word 16.118 for Mac was measured with the characters below beside letters and digits,
//! in six languages:
//!
//! - A line may end after every hyphen, also after one that opens a word and between two
//!   hyphens, unless a character follows that starts no line ([`starts_no_line`]);
//!   issues #3041 and #2421.
//! - Beside a dash the two agree. After all other marks inside a word no line ends,
//!   except after a slash before a digit; issue #2297.
//! - An address is a word like any other.
//!
//! Characters in the text say so to Typst: U+200B where a line may end, U+2060 where none
//! does. They draw nothing and have no width, kerning and ligatures reach across them,
//! and `word_text_layer` takes them out of the finished pages.
//!
//! A word without a place for a line end runs out of a narrow column, where Word cuts it
//! between two characters. So U+2060 is written after a mark only where every such word
//! is known to fit its line or is cut ([`WordEnds`]).
//!
//! TODO(East Asian line ends): between a mark and an East Asian character both end lines by rules of
//! their own, which differ for Han characters and kana.

use std::cell::Cell;
use std::ops::Range;

use super::is_cjk_like;
use crate::render::word_text_layer::{HYPHEN_GUARD, WORD_JOINER, ZERO_WIDTH_SPACE, is_hyphen};

thread_local! {
    static ENDS_LINES_AS_WORD: Cell<bool> = const { Cell::new(false) };
}

/// Run `operation`, which writes pages of a Word document, with the line ends of Word.
/// The enclosing state comes back even when generation panics.
pub(in super::super) fn with_line_ends_of_word<T>(operation: impl FnOnce() -> T) -> T {
    ENDS_LINES_AS_WORD.with(|ends| {
        let previous: bool = ends.replace(true);
        let result = std::panic::catch_unwind(std::panic::AssertUnwindSafe(operation));
        ends.set(previous);
        match result {
            Ok(value) => value,
            Err(panic) => std::panic::resume_unwind(panic),
        }
    })
}

/// Which line ends the marks may take away.
#[derive(Clone, Copy, Debug, Default, PartialEq)]
pub(super) enum WordEnds {
    /// None: a word may be too wide for its line, and Typst has to end the line in it.
    #[default]
    OfTypst,
    /// Those that Word does not have: each word fits its line or is cut.
    OfWord,
}

/// Whether Word may end a line between `before` and `after`, two characters of one word,
/// because of the hyphen before it.
pub(super) fn ends_after_hyphen(before: char, after: char) -> bool {
    is_hyphen(before) && !after.is_whitespace() && after != WORD_JOINER && !starts_no_line(after)
}

/// The characters that Word keeps on the line of the hyphen before them.
fn starts_no_line(character: char) -> bool {
    matches!(
        character,
        '”' | '’' | ')' | ']' | '}' | ':' | ';' | '!' | '?' | '.' | ',' | '%' | '°' | '\u{A0}'
    )
}

/// Whether Typst may end a line between `before` and `after`, two characters of one word,
/// and Word does not. Neither `before` nor `after` is a hyphen.
pub(super) fn is_joined_by_word(before: char, after: char) -> bool {
    let is_joined: bool = match before {
        '/' if after.is_ascii_digit() => false,
        '/' | '?' | '!' | '…' | '}' | '|' => !matches!(
            after,
            ')' | ']'
                | '}'
                | '"'
                | '\''
                | '”'
                | '’'
                | '“'
                | '‘'
                | '«'
                | '»'
                | '.'
                | ','
                | ':'
                | ';'
                | '!'
                | '?'
                | '/'
                | '-'
                | '\u{2010}'
                | '–'
                | '…'
                | '|'
        ),
        ':' | ';' | ',' | '.' | ')' | ']' | '%' | '‰' | '°' | '\\' | '$' | '€' | '£' | '+'
        | '±' | '−' | '№' => matches!(
            after,
            '(' | '[' | '{' | '%' | '‰' | '°' | '\\' | '$' | '€' | '£' | '+' | '±' | '−' | '№'
        ),
        _ => false,
    };
    is_joined
        && !after.is_whitespace()
        && !matches!(after, WORD_JOINER | ZERO_WIDTH_SPACE)
        && !is_cjk_like(after)
}

/// Whether [`WordEnds::OfWord`] takes a line end away between two neighbours among
/// `characters`.
pub(super) fn loses_line_ends(characters: impl Iterator<Item = char>) -> bool {
    let mut before: Option<char> = None;
    for character in characters {
        if before
            .replace(character)
            .is_some_and(|before| is_joined_by_word(before, character))
        {
            return true;
        }
    }
    false
}

/// Whether Typst takes `word`, or a part of it, for an address.
pub(super) fn holds_address(word: &str) -> bool {
    word.contains("://") || word.contains("www.")
}

/// `text` of a run, which `next` follows in the paragraph, with marks for the line ends.
pub(super) fn with_marks(text: &str, next: Option<char>, ends: WordEnds) -> String {
    if !ENDS_LINES_AS_WORD.with(Cell::get) {
        return text.to_string();
    }
    let mut written = String::with_capacity(text.len() + 16);
    for (range, is_address) in words(text) {
        let word: &str = &text[range.clone()];
        // Typst ends the lines of an address by rules of its own, up to the first mark.
        if is_address && ends == WordEnds::OfTypst {
            written.push_str(word);
            continue;
        }
        let after_word: Option<char> = text[range.end..].chars().next().or(next);
        let mut characters = word.char_indices().peekable();
        while let Some((start, character)) = characters.next() {
            written.push(character);
            let end: usize = start + character.len_utf8();
            if is_address && word[..end].ends_with("www") && word[end..].starts_with('.') {
                // So Typst does not see the address.
                written.push(HYPHEN_GUARD);
            }
            let after: Option<char> = characters.peek().map(|&(_, next)| next).or(after_word);
            written.extend(after.and_then(|after| mark_between(character, after, ends)));
        }
    }
    written
}

/// The words of `text` with the space after each, and whether it is an address.
fn words(text: &str) -> impl Iterator<Item = (Range<usize>, bool)> {
    let mut start: usize = 0;
    text.split_inclusive(char::is_whitespace).map(move |word| {
        let range: Range<usize> = start..start + word.len();
        start = range.end;
        (range, holds_address(word))
    })
}

fn mark_between(before: char, after: char, ends: WordEnds) -> Option<char> {
    if is_hyphen(before) {
        // Typst ends a line before these.
        if matches!(after, '%' | '°' | '\u{A0}') {
            return Some(WORD_JOINER);
        }
        // And before most others that Word does, but not before these.
        let is_kept_by_typst: bool = after.is_numeric()
            || is_hyphen(after)
            || matches!(
                after,
                '–' | '/' | '|' | '…' | '"' | '\'' | '“' | '‘' | '«' | '»' | '‹' | '›'
            );
        return is_kept_by_typst.then_some(ZERO_WIDTH_SPACE);
    }
    (ends == WordEnds::OfWord && is_joined_by_word(before, after)).then_some(WORD_JOINER)
}
