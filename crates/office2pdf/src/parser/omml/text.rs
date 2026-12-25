//! Math text processing for OMML-to-Typst conversion.
//!
//! Handles mapping of Unicode characters, splitting multi-letter sequences,
//! and the style of the letters.

use typst::utils::default_math_class;

use super::unicode::unicode_to_typst;

/// How the run properties say the characters of a run are set.
#[derive(Clone, Copy, Default)]
pub(crate) struct LetterStyle {
    /// `m:scr`: the Typst function of an alphabet other than roman.
    pub(crate) alphabet: Option<&'static str>,
    /// From `m:sty`, or from `w:i` and `w:b` for ordinary text. The letters of math are
    /// in italics unless `m:sty` says otherwise.
    pub(crate) is_upright: bool,
    pub(crate) is_bold: bool,
    /// `m:nor`: the run is ordinary text, not math.
    pub(crate) is_text: bool,
    /// `w:color` and `w:sz` of the run, unless the whole equation has taken them (see
    /// `lift_run_properties` in `docx_math.rs`).
    pub(crate) color: Option<[u8; 3]>,
    pub(crate) size_pt: Option<f64>,
}

impl LetterStyle {
    /// `typst` in the colour and at the size of the run.
    fn painted(&self, typst: String) -> String {
        if typst.is_empty() || (self.color.is_none() && self.size_pt.is_none()) {
            return typst;
        }
        let color: String = self.color.map_or_else(String::new, |[red, green, blue]| {
            format!("fill: #rgb({red}, {green}, {blue}), ")
        });
        let size: String = self
            .size_pt
            .map_or_else(String::new, |size_pt| format!("size: #{size_pt}pt, "));
        format!("text({color}{size}{typst})")
    }

    /// Typst math that sets `letter` in this style: a letter, the Typst name of one, or
    /// several letters spaced apart. `character` is the letter or one of them.
    fn letter(&self, letter: &str, character: char) -> String {
        let mut typst: String = letter.to_string();
        if self.is_upright {
            typst = format!("upright({typst})");
        } else if matches!(character, 'Α'..='Ω' | '∇' | 'ϴ') {
            // Typst sets small Greek letters in italics by itself, but not these.
            typst = format!("italic({typst})");
        }
        self.weight_and_alphabet(typst)
    }

    /// Typst math that sets a digit in this style. Digits are always upright.
    fn digit(&self, digit: char) -> String {
        self.weight_and_alphabet(digit.to_string())
    }

    fn weight_and_alphabet(&self, mut typst: String) -> String {
        if let Some(alphabet) = self.alphabet {
            typst = format!("{alphabet}({typst})");
        }
        if self.is_bold {
            typst = format!("bold({typst})");
        }
        typst
    }

    /// `text` as ordinary text. The spaces at its ends are quoted apart: Typst drops
    /// those at the end of a longer text, and the caller looks for those in front.
    fn text(&self, text: &str) -> String {
        let inner: &str = text.trim();
        if inner.is_empty() {
            return format!("\"{text}\"");
        }
        let start: usize = text.len() - text.trim_start().len();
        let mut typst: String = format!("\"{}\"", inner.replace('\\', r"\\").replace('"', r#"\""#));
        if !self.is_upright {
            typst = format!("italic({typst})");
        }
        if self.is_bold {
            typst = format!("bold({typst})");
        }
        for (spaces, is_before) in [
            (&text[..start], true),
            (&text[start + inner.len()..], false),
        ] {
            if !spaces.is_empty() {
                typst = if is_before {
                    format!("\"{spaces}\"{typst}")
                } else {
                    format!("{typst}\"{spaces}\"")
                };
            }
        }
        typst
    }
}

/// Map Unicode characters in math text to Typst math in the `style` of their run.
///
/// Converts Greek letters and common math symbols to their Typst equivalents.
/// Splits consecutive ASCII letters into individual variables: Typst treats
/// multi-letter sequences as single identifiers, and Word sets the name of a
/// function like any letters.
///
/// Typst ignores a plain space in math. Word sets typed spaces on top of the
/// space around an operator, so they become quoted text (see
/// [`quote_spaces`] for the exception).
pub(crate) fn map_math_text(input: &str, style: LetterStyle) -> String {
    style.painted(if style.is_text {
        style.text(input)
    } else {
        map_characters(input, style)
    })
}

fn map_characters(input: &str, style: LetterStyle) -> String {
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
                flush_non_ascii_text(&mut result, &non_ascii_buf, style, &mut last_was_name);
                non_ascii_buf.clear();
            }
            word_buf.push(ch);
            continue;
        }

        // Flush accumulated word before processing this character
        if !word_buf.is_empty() {
            // Flush non-ASCII buffer first
            if !non_ascii_buf.is_empty() {
                flush_non_ascii_text(&mut result, &non_ascii_buf, style, &mut last_was_name);
                non_ascii_buf.clear();
            }
            flush_math_word(&mut result, &word_buf, style, &mut last_was_name);
            word_buf.clear();
        }

        if ch.is_whitespace() {
            if !non_ascii_buf.is_empty() {
                flush_non_ascii_text(&mut result, &non_ascii_buf, style, &mut last_was_name);
                non_ascii_buf.clear();
            }
            spaces.push(if ch.is_ascii() { ' ' } else { ch });
        } else if let Some(name) = unicode_to_typst(ch) {
            if !non_ascii_buf.is_empty() {
                flush_non_ascii_text(&mut result, &non_ascii_buf, style, &mut last_was_name);
                non_ascii_buf.clear();
            }
            if !result.is_empty()
                && (last_was_name || result.chars().last().is_some_and(|c| c.is_alphanumeric()))
            {
                result.push(' ');
            }
            // The signs that Typst takes for letters have a style too.
            if matches!(ch, 'Α'..='ω' | '∂' | '∇') {
                result.push_str(&style.letter(name, ch));
            } else {
                result.push_str(name);
            }
            last_was_name = true;
        } else if ch.is_ascii_digit() {
            if !non_ascii_buf.is_empty() {
                flush_non_ascii_text(&mut result, &non_ascii_buf, style, &mut last_was_name);
                non_ascii_buf.clear();
            }
            // Typst reads a digit after a letter as part of one name, `x1`.
            if last_was_name || result.chars().last().is_some_and(char::is_alphabetic) {
                result.push(' ');
            }
            result.push_str(&style.digit(ch));
            last_was_name = false;
        } else if matches!(ch, 'ϑ' | 'ϕ' | 'ϖ' | 'ϰ' | 'ϱ' | 'ϵ' | 'ϴ' | 'ı' | 'ȷ') {
            if !non_ascii_buf.is_empty() {
                flush_non_ascii_text(&mut result, &non_ascii_buf, style, &mut last_was_name);
                non_ascii_buf.clear();
            }
            if last_was_name || result.chars().last().is_some_and(char::is_alphanumeric) {
                result.push(' ');
            }
            result.push_str(&style.letter(&ch.to_string(), ch));
            last_was_name = false;
        } else if !ch.is_ascii() && ch.is_alphabetic() {
            // Non-ASCII alphabetic (Cyrillic, CJK, etc.) — accumulate for upright() wrapping
            non_ascii_buf.push(ch);
        } else {
            if !non_ascii_buf.is_empty() {
                flush_non_ascii_text(&mut result, &non_ascii_buf, style, &mut last_was_name);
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
        flush_math_word(&mut result, &word_buf, style, &mut last_was_name);
    }
    if !non_ascii_buf.is_empty() {
        flush_non_ascii_text(&mut result, &non_ascii_buf, style, &mut last_was_name);
    }
    flush_spaces(&mut result, &mut spaces, &mut last_was_name);

    result
}

/// [`map_math_text`] for a run directly in an equation of an array, where `&`
/// marks an alignment point, as in Typst, and `#` the start of the equation's
/// number. Word prints neither.
pub(crate) fn map_equation_array_text(input: &str, style: LetterStyle) -> String {
    input
        .split('&')
        .map(|part| map_math_text(&part.replace('#', ""), style))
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

/// Flush accumulated non-ASCII alphabetic text as `upright("text")` for Typst math mode,
/// in bold where the run is bold.
fn flush_non_ascii_text(
    result: &mut String,
    text: &str,
    style: LetterStyle,
    last_was_name: &mut bool,
) {
    if !result.is_empty()
        && (*last_was_name || result.chars().last().is_some_and(|c| c.is_alphanumeric()))
    {
        result.push(' ');
    }
    let typst: String = format!("upright(\"{text}\")");
    result.push_str(&if style.is_bold {
        format!("bold({typst})")
    } else {
        typst
    });
    *last_was_name = true;
}

/// Flush an accumulated word of ASCII letters to the result, each letter for itself.
fn flush_math_word(result: &mut String, word: &str, style: LetterStyle, last_was_name: &mut bool) {
    let letters: String = word
        .chars()
        .map(|letter| letter.to_string())
        .collect::<Vec<_>>()
        .join(" ");
    let typst: String = style.letter(&letters, 'a');
    // A function is a name to Typst, which would read a letter before it as part of it.
    if *last_was_name
        || (typst != letters && result.chars().last().is_some_and(char::is_alphanumeric))
    {
        result.push(' ');
    }
    result.push_str(&typst);
    *last_was_name = false;
}
