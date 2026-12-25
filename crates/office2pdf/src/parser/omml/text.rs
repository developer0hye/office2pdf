//! Math text processing for OMML-to-Typst conversion.
//!
//! Handles mapping of Unicode characters, splitting multi-letter sequences,
//! and recognizing known math function names.

use typst::utils::default_math_class;

use super::unicode::unicode_to_typst;

/// Map Unicode characters in math text to Typst math identifiers.
///
/// Converts Greek letters and common math symbols to their Typst equivalents.
/// Splits consecutive ASCII letters into individual variables (Typst treats
/// multi-letter sequences as single identifiers), but preserves known math
/// function names like `cos`, `sin`, `log`.
///
/// Typst ignores a plain space in math. Word sets typed spaces on top of the
/// space around an operator, so they become quoted text (see
/// [`quote_spaces`] for the exception).
pub(crate) fn map_math_text(input: &str) -> String {
    let mut result = String::new();
    let mut word_buf = String::new();
    let mut last_was_name = false;

    let mut non_ascii_buf = String::new();
    let mut spaces = String::new();

    for ch in input.chars() {
        if !ch.is_whitespace() {
            flush_spaces(&mut result, &mut spaces, &mut last_was_name);
        }
        if ch.is_ascii_alphabetic() {
            // Flush non-ASCII buffer first
            if !non_ascii_buf.is_empty() {
                flush_non_ascii_text(&mut result, &non_ascii_buf, &mut last_was_name);
                non_ascii_buf.clear();
            }
            word_buf.push(ch);
            continue;
        }

        // Flush accumulated word before processing this character
        if !word_buf.is_empty() {
            // Flush non-ASCII buffer first
            if !non_ascii_buf.is_empty() {
                flush_non_ascii_text(&mut result, &non_ascii_buf, &mut last_was_name);
                non_ascii_buf.clear();
            }
            flush_math_word(&mut result, &word_buf, &mut last_was_name);
            word_buf.clear();
        }

        if ch.is_whitespace() {
            if !non_ascii_buf.is_empty() {
                flush_non_ascii_text(&mut result, &non_ascii_buf, &mut last_was_name);
                non_ascii_buf.clear();
            }
            spaces.push(if ch.is_ascii() { ' ' } else { ch });
        } else if let Some(name) = unicode_to_typst(ch) {
            if !non_ascii_buf.is_empty() {
                flush_non_ascii_text(&mut result, &non_ascii_buf, &mut last_was_name);
                non_ascii_buf.clear();
            }
            if !result.is_empty()
                && (last_was_name || result.chars().last().is_some_and(|c| c.is_alphanumeric()))
            {
                result.push(' ');
            }
            result.push_str(name);
            last_was_name = true;
        } else if ch.is_ascii_digit() {
            if !non_ascii_buf.is_empty() {
                flush_non_ascii_text(&mut result, &non_ascii_buf, &mut last_was_name);
                non_ascii_buf.clear();
            }
            // Typst reads a digit after a letter as part of one name, `x1`.
            if last_was_name || result.chars().last().is_some_and(char::is_alphabetic) {
                result.push(' ');
            }
            result.push(ch);
            last_was_name = false;
        } else if !ch.is_ascii() && ch.is_alphabetic() {
            // Non-ASCII alphabetic (Cyrillic, CJK, etc.) — accumulate for upright() wrapping
            non_ascii_buf.push(ch);
        } else {
            if !non_ascii_buf.is_empty() {
                flush_non_ascii_text(&mut result, &non_ascii_buf, &mut last_was_name);
                non_ascii_buf.clear();
            }
            if is_typst_syntax(ch) {
                result.push('\\');
            }
            result.push(ch);
            last_was_name = false;
        }
    }

    // Flush remaining buffers
    if !word_buf.is_empty() {
        flush_math_word(&mut result, &word_buf, &mut last_was_name);
    }
    if !non_ascii_buf.is_empty() {
        flush_non_ascii_text(&mut result, &non_ascii_buf, &mut last_was_name);
    }
    flush_spaces(&mut result, &mut spaces, &mut last_was_name);

    result
}

/// [`map_math_text`] for a run directly in an equation of an array, where `&`
/// marks an alignment point, as in Typst, and `#` the start of the equation's
/// number. Word prints neither.
pub(crate) fn map_equation_array_text(input: &str) -> String {
    input
        .split('&')
        .map(|part| map_math_text(&part.replace('#', "")))
        .collect::<Vec<_>>()
        .join("&")
}

/// The typed `spaces` after `before` as quoted text.
///
/// Typst and Word both leave a space of their own after a comma and a colon.
/// Word absorbs the first typed space there, wholly after a comma and mostly
/// after a colon, so it is left out. A plain space, which Typst ignores, takes
/// its place: the next typed space, which may be in another run, is then set.
///
/// Word absorbs one after a full stop too, where it leaves 0.17em anyway. Typst
/// leaves nothing there, so that typed space is set.
pub(crate) fn quote_spaces(before: &str, spaces: &str) -> String {
    let is_absorbed: bool = before.ends_with(r"\,") || before.ends_with(r"\:");
    match spaces.strip_prefix(' ').filter(|_| is_absorbed) {
        Some("") => " ".to_string(),
        Some(rest) => format!("\"{rest}\""),
        None => format!("\"{spaces}\""),
    }
}

/// Write the typed `spaces`, if any.
fn flush_spaces(result: &mut String, spaces: &mut String, last_was_name: &mut bool) {
    if !spaces.is_empty() {
        let quoted: String = quote_spaces(result, spaces);
        result.push_str(&quoted);
        *last_was_name = false;
        spaces.clear();
    }
}

/// Whether `ch` can mean something to Typst instead of standing for itself.
///
/// `<m:t>` holds characters, never markup, but Typst math reads ASCII
/// punctuation as syntax: `/` makes a fraction, `#` starts code, `,` ends an
/// argument, and `<=` is one sign. The root signs take what follows them under
/// the root, and a bracket, `⌈` and `⟨` included, opens or closes a group, so
/// one without its partner breaks what stands around it. An escaped character
/// is set like a plain one (issue #2858).
///
/// The rest of ASCII punctuation is safe as it is. `-`, `*`, `'` and `~` have to
/// stay plain: Typst sets them as the minus, asterisk, prime and tilde signs,
/// and an escape would turn them into the text characters. Except for a
/// row of primes, every longer sign they or `=` are part of has a character that is
/// escaped here.
fn is_typst_syntax(ch: char) -> bool {
    let class = default_math_class(ch);
    if class == default_math_class('(') || class == default_math_class(')') {
        return true;
    }
    matches!(
        ch,
        '\\' | '#'
            | '$'
            | '"'
            | '_'
            | '^'
            | '/'
            | '&'
            | ','
            | ';'
            | ':'
            | '.'
            | '!'
            | '<'
            | '>'
            | '|'
            | '√'
            | '∛'
            | '∜'
    )
}

/// Flush accumulated non-ASCII alphabetic text as `upright("text")` for Typst math mode.
fn flush_non_ascii_text(result: &mut String, text: &str, last_was_name: &mut bool) {
    if !result.is_empty()
        && (*last_was_name || result.chars().last().is_some_and(|c| c.is_alphanumeric()))
    {
        result.push(' ');
    }
    result.push_str("upright(\"");
    result.push_str(text);
    result.push_str("\")");
    *last_was_name = true;
}

/// Flush an accumulated word of ASCII letters to the result.
///
/// Known math function names (cos, sin, etc.) are kept intact.
/// Unknown multi-letter sequences are split into individual characters
/// with spaces to prevent Typst from treating them as single identifiers.
fn flush_math_word(result: &mut String, word: &str, last_was_name: &mut bool) {
    if is_known_math_name(word) {
        // Known math name — emit as a single identifier
        if !result.is_empty()
            && (*last_was_name || result.chars().last().is_some_and(|c| c.is_alphanumeric()))
        {
            result.push(' ');
        }
        result.push_str(word);
        *last_was_name = true;
    } else if word.len() == 1 {
        // Single letter — emit as-is
        if *last_was_name {
            result.push(' ');
        }
        result.push_str(word);
        *last_was_name = false;
    } else {
        // Multiple unknown letters — split into individual characters
        for (i, c) in word.chars().enumerate() {
            if i > 0 || *last_was_name {
                result.push(' ');
            }
            result.push(c);
        }
        *last_was_name = false;
    }
}

/// Check if a word is a known math function name that should not be split.
fn is_known_math_name(text: &str) -> bool {
    matches!(
        text,
        "sin"
            | "cos"
            | "tan"
            | "cot"
            | "sec"
            | "csc"
            | "arcsin"
            | "arccos"
            | "arctan"
            | "sinh"
            | "cosh"
            | "tanh"
            | "coth"
            | "ln"
            | "log"
            | "lg"
            | "exp"
            | "det"
            | "dim"
            | "gcd"
            | "lcm"
            | "max"
            | "min"
            | "sup"
            | "inf"
            | "lim"
            | "arg"
            | "deg"
            | "mod"
    )
}
