//! Which words the lines of a justified Word paragraph hold.
//!
//! Word fills a line with the words that fit at their natural width. From
//! compatibility mode 15 it also keeps a word that runs past the line's end, and
//! squeezes the spaces of the line for it, as long as (issue #2063)
//!
//! - no space loses more than a quarter of its width, and
//! - a space loses at most half of what it would gain with the word on the next
//!   line.
//!
//! These two limits give 1,828 of the 1,843 justified lines in 42 public documents
//! of mode 15 with a PDF made by Word for Windows, and 208 of the 245 lines of one
//! more.
//!
//! TODO(#2959): the limits of Word for Mac depend on the size of the text. The two
//! agree at 12pt; Word 16.118.1 for Mac squeezes a space by up to about 0.28 of its
//! width at 11pt and 0.33 at 10pt.

use std::ops::Range;

use super::*;

/// The largest share of its width that a space loses for one more word.
const LARGEST_SQUEEZE: f64 = 0.25;

/// The largest share a space may lose of what it would gain without the word.
const SQUEEZE_PER_STRETCH: f64 = 0.5;

/// How far a word may pass the line's end before it counts as passing it.
const PASSED_END_TOLERANCE_PT: f64 = 0.1;

/// How close to the line's end a word may come and still be left to Typst.
const SAFE_DISTANCE_PT: f64 = 0.05;

/// The room left on a squeezed line, so that Typst finds that it fits.
const SQUEEZED_LINE_ROOM_PT: f64 = 0.1;

/// The part of a paragraph on lines that need one width for their spaces.
#[derive(Debug)]
struct LineGroup {
    runs: Vec<Run>,
    /// The width of the spaces in percent of their own, if Word squeezes them.
    spacing_percent: Option<f64>,
}

/// How a justified Word paragraph breaks into lines when Typst fills each line
/// with the words that fit.
#[derive(Debug)]
pub(in super::super) struct SqueezedLines(Vec<LineGroup>);

impl SqueezedLines {
    /// The lines of a paragraph's `runs`; `None` if Word squeezes none in this
    /// `style` and document, or if the width of a word or a place where Typst breaks
    /// a line is not known.
    pub(in super::super) fn of(
        runs: &[Run],
        style: &ParagraphStyle,
        lines: WordTabLines,
    ) -> Option<Self> {
        if style.alignment != Some(Alignment::Justify)
            || WORD_JUSTIFICATION.with(std::cell::Cell::get) != WordJustification::Squeezing
        {
            return None;
        }
        let end_pt: f64 = lines.end_pt?;
        let glyphs: Vec<Glyph> = measured_glyphs(runs)?;
        let words: Vec<Word> = split_words(&glyphs)?;
        let lines: Vec<Line> = fill_lines(
            &words,
            end_pt - lines.first_origin_pt,
            end_pt - lines.continuation_origin_pt,
        )?;
        Some(Self(group_lines(runs, &glyphs, &words, &lines)))
    }

    /// Write the paragraph's runs, those of a squeezed line with narrower spaces.
    pub(super) fn write(&self, out: &mut String, run_line_metrics: Option<RunLineMetrics<'_>>) {
        // `fill_lines` found that every word fits its line.
        let mut places =
            run_places_among(self.0.iter().flat_map(|group| group.runs.iter().map(Some)))
                .into_iter()
                .map(|place| RunPlace {
                    word_ends: WordEnds::OfWord,
                    ..place
                });
        for group in &self.0 {
            if let Some(percent) = group.spacing_percent {
                let _ = write!(out, "#text(spacing: {percent:.3}%)[");
            }
            for (run, place) in group.runs.iter().zip(&mut places) {
                generate_run_at_with_metrics(out, run, place, run_line_metrics);
            }
            if group.spacing_percent.is_some() {
                out.push(']');
            }
        }
    }
}

struct Glyph {
    run: usize,
    /// Where the character starts in the text of its run.
    offset: usize,
    ch: char,
    class: BreakClass,
    advance_pt: f64,
}

/// The characters of `runs` with their widths; `None` if one of them can be drawn in
/// another width, or break a line in a way that [`typst_breaks_before`] does not know.
fn measured_glyphs(runs: &[Run]) -> Option<Vec<Glyph>> {
    let mut glyphs: Vec<Glyph> = Vec::new();
    for (index, run) in runs.iter().enumerate() {
        if run.text.is_empty() && run_text_on_line(run).is_some() {
            continue;
        }
        if !draws_plain_glyphs(run) {
            return None;
        }
        let classes: Vec<BreakClass> = run
            .text
            .chars()
            .map(BreakClass::of)
            .collect::<Option<Vec<_>>>()?;
        // A line break and a check box have no glyph to measure.
        let mut measured: Run = run.clone();
        measured.text = run.text.replace(|ch| ch == '\n' || is_check_box(ch), " ");
        let advances: Vec<(char, f64)> = glyph_advances_with_typst_fallback_pt(&measured)?;
        glyphs.extend(run.text.char_indices().zip(classes).zip(advances).map(
            |(((offset, ch), class), (_, advance_pt))| Glyph {
                run: index,
                offset,
                ch,
                class,
                advance_pt: if class == BreakClass::Frame {
                    check_box_side_pt(run)
                } else {
                    advance_pt
                },
            },
        ));
    }
    // Typst breaks links by rules of their own.
    let text: String = glyphs.iter().map(|glyph| glyph.ch).collect();
    if text.contains("://") || text.contains("www.") {
        return None;
    }
    Some(glyphs)
}

/// Whether Typst draws `run` as the glyphs of its characters side by side, without
/// kerning, ligatures or any other change of their widths.
fn draws_plain_glyphs(run: &Run) -> bool {
    let style: &TextStyle = &run.style;
    let is_zero = |value: Option<f64>| value.is_none_or(|value| value == 0.0);
    run_text_on_line(run).is_some()
        && is_zero(style.letter_spacing)
        && is_zero(style.baseline_shift.map(|BaselineShiftEm(shift)| shift))
        && style.all_caps != Some(true)
        && style.small_caps != Some(true)
        && style.ligatures.is_some_and(|ligatures| {
            !standard_ligatures_apply(ligatures) && !ligatures.historical && !ligatures.discretional
        })
        && kerning_param(style, KerningText::known(&run.text))
            .is_some_and(|param| param.ends_with("false"))
        && synthetic_oblique_units(style, &run.text).is_none()
        && run_with_drawable_symbols(run).is_none()
}

/// The classes of UAX #14 that text without East Asian or right-to-left
/// characters needs.
#[derive(Clone, Copy, Debug, PartialEq)]
enum BreakClass {
    NewLine,
    Space,
    Letter,
    Digit,
    Open,
    CloseParenthesis,
    ClosePunctuation,
    /// A quotation mark that can only open.
    OpenQuote,
    /// A quotation mark that can only close.
    CloseQuote,
    Quote,
    Exclamation,
    Separator,
    Slash,
    Hyphen,
    BreakAfter,
    EmDash,
    Inseparable,
    Prefix,
    Postfix,
    Glue,
    /// A check box, which is a frame to Typst.
    Frame,
}

impl BreakClass {
    fn of(ch: char) -> Option<Self> {
        Some(match ch {
            '\n' => Self::NewLine,
            ' ' => Self::Space,
            '\u{A0}' => Self::Glue,
            ch if is_check_box(ch) => Self::Frame,
            '(' | '[' | '{' | '„' | '¿' | '¡' => Self::Open,
            ')' | ']' => Self::CloseParenthesis,
            '}' => Self::ClosePunctuation,
            '‘' | '“' | '«' | '‹' => Self::OpenQuote,
            '’' | '”' | '»' | '›' => Self::CloseQuote,
            '"' | '\'' => Self::Quote,
            '!' | '?' => Self::Exclamation,
            ',' | '.' | ':' | ';' => Self::Separator,
            '/' => Self::Slash,
            '-' => Self::Hyphen,
            '–' | '|' => Self::BreakAfter,
            '—' => Self::EmDash,
            '…' => Self::Inseparable,
            '$' | '£' | '€' | '+' | '\\' | '№' | '±' | '−' => Self::Prefix,
            '%' | '‰' | '°' => Self::Postfix,
            '0'..='9' => Self::Digit,
            '*' | '&' | '#' | '@' | '=' | '<' | '>' | '_' | '~' | '^' | '`' | '·' | '•' | '†'
            | '§' | '©' => Self::Letter,
            // Latin, Greek and Cyrillic. The composed letters only: a combining
            // mark has no width of its own.
            '\u{41}'..='\u{24F}' | '\u{370}'..='\u{52F}' | '\u{1E00}'..='\u{1FFF}'
                if ch.is_alphabetic() =>
            {
                Self::Letter
            }
            _ => return None,
        })
    }

    fn is_blank(self) -> bool {
        matches!(self, Self::Space | Self::NewLine)
    }

    fn is_quote(self) -> bool {
        matches!(self, Self::OpenQuote | Self::CloseQuote | Self::Quote)
    }
}

/// Whether Typst may end a line before `glyphs[at]`, which is not blank and does not start
/// the paragraph.
fn breaks_before(glyphs: &[Glyph], classes: &[BreakClass], at: usize) -> bool {
    let [before, after] = [at - 1, at].map(|index| glyphs[index].ch);
    if is_hyphen(before) {
        word_line_ends::ends_after_hyphen(before, after)
    } else {
        typst_breaks_before(classes, at) && !word_line_ends::is_joined_by_word(before, after)
    }
}

/// [`breaks_before`] where no mark of `word_line_ends` stands: the rules of UAX #14 for
/// these classes.
fn typst_breaks_before(classes: &[BreakClass], at: usize) -> bool {
    use BreakClass::*;
    let next: BreakClass = classes[at];
    let Some(last) = classes[..at].iter().rposition(|class| *class != Space) else {
        return false;
    };
    let before: BreakClass = classes[last];
    if before == NewLine {
        return true;
    }
    if matches!(
        next,
        ClosePunctuation | CloseParenthesis | Exclamation | Slash | Separator
    ) {
        return false;
    }
    let follows_space: bool = last + 1 < at;
    if before == Open || (before == EmDash && next == EmDash) {
        return false;
    }
    if follows_space {
        let opens_quotation: bool = before == OpenQuote
            && last.checked_sub(1).is_none_or(|index| {
                let class = classes[index];
                class.is_blank() || class.is_quote() || matches!(class, Open | Glue)
            });
        let closes_quotation: bool = next == CloseQuote
            && classes.get(at + 1).is_none_or(|class| {
                class.is_blank()
                    || class.is_quote()
                    || matches!(
                        class,
                        Glue | ClosePunctuation
                            | CloseParenthesis
                            | Exclamation
                            | Separator
                            | Slash
                    )
            });
        return !opens_quotation && !closes_quotation;
    }
    match (before, next) {
        (Glue, _) => false,
        (_, Glue) => matches!(before, BreakAfter | Hyphen),
        (before, next) if before.is_quote() || next.is_quote() => false,
        (Frame, _) | (_, Frame) => true,
        (_, BreakAfter | Hyphen | Inseparable) => false,
        (Letter | Digit, Letter | Digit | Prefix | Postfix | Open)
        | (Prefix | Postfix, Letter | Digit | Open)
        | (CloseParenthesis | ClosePunctuation, Prefix | Postfix)
        | (CloseParenthesis | Separator, Letter | Digit)
        | (Hyphen | Slash, Digit) => false,
        _ => true,
    }
}

/// Some spaces of a line.
#[derive(Clone, Copy, Debug, Default)]
struct Blanks {
    count: usize,
    width_pt: f64,
}

impl Blanks {
    fn of(glyphs: &[Glyph], class: BreakClass) -> Self {
        glyphs
            .iter()
            .filter(|glyph| glyph.class == class)
            .fold(Self::default(), |blanks, glyph| Self {
                count: blanks.count + 1,
                width_pt: blanks.width_pt + glyph.advance_pt,
            })
    }
}

impl std::ops::Add for Blanks {
    type Output = Self;

    fn add(self, other: Self) -> Self {
        Self {
            count: self.count + other.count,
            width_pt: self.width_pt + other.width_pt,
        }
    }
}

/// A part of the text that Typst keeps on one line.
#[derive(Debug)]
struct Word {
    /// Its glyphs, without the spaces before it.
    glyphs: Range<usize>,
    /// The width of its glyphs.
    width_pt: f64,
    before: Blanks,
    /// The spaces in it, such as the one before a colon.
    inside: Blanks,
    no_break_pt: f64,
    /// Whether Word too may end a line before it.
    word_breaks_before: bool,
    starts_after_line_break: bool,
}

/// The words of a paragraph; `None` if it is blank or ends in a line break.
fn split_words(glyphs: &[Glyph]) -> Option<Vec<Word>> {
    let classes: Vec<BreakClass> = glyphs.iter().map(|glyph| glyph.class).collect();
    let mut words: Vec<Word> = Vec::new();
    let mut blank_from: usize = 0;
    let mut start: Option<usize> = None;
    let mut close = |range: Range<usize>, blank_from: usize| {
        let blanks: &[Glyph] = &glyphs[blank_from..range.start];
        let glyphs_in_word: &[Glyph] = &glyphs[range.clone()];
        words.push(Word {
            width_pt: glyphs_in_word.iter().map(|glyph| glyph.advance_pt).sum(),
            before: Blanks::of(blanks, BreakClass::Space),
            inside: Blanks::of(glyphs_in_word, BreakClass::Space),
            no_break_pt: Blanks::of(glyphs_in_word, BreakClass::Glue).width_pt,
            word_breaks_before: !blanks.is_empty() || word_breaks_before(glyphs, range.start),
            starts_after_line_break: blanks
                .iter()
                .any(|glyph| glyph.class == BreakClass::NewLine),
            glyphs: range,
        });
    };
    let mut end: usize = 0;
    for (index, class) in classes.iter().enumerate() {
        if class.is_blank() {
            continue;
        }
        if let Some(from) = start
            && breaks_before(glyphs, &classes, index)
        {
            close(from..end, blank_from);
            blank_from = end;
            start = Some(index);
        }
        start.get_or_insert(index);
        end = index + 1;
    }
    close(start?..end, blank_from);
    if classes[end..].contains(&BreakClass::NewLine) {
        return None;
    }
    Some(words)
}

/// Whether Word may end a line before the glyph at `at`, which follows no space: after a
/// hyphen, or after a dash inside a word (measured in Word 16.118.1 for Mac).
fn word_breaks_before(glyphs: &[Glyph], at: usize) -> bool {
    let is_dash = |glyph: &Glyph| matches!(glyph.ch, '–' | '—');
    let follows_hyphen: bool = at
        .checked_sub(1)
        .is_some_and(|before| word_line_ends::ends_after_hyphen(glyphs[before].ch, glyphs[at].ch));
    follows_hyphen
        || (at >= 2
            && is_dash(&glyphs[at - 1])
            && !is_dash(&glyphs[at])
            && glyphs[at].ch != '-'
            && !glyphs[at - 2].class.is_blank())
}

#[derive(Debug)]
struct Line {
    words: Range<usize>,
    /// The share of their width that the spaces lose.
    squeeze: Option<f64>,
}

/// Fill lines of `first_pt` and then `next_pt` with `words` as Word does; `None` if a
/// word is wider than its line.
fn fill_lines(words: &[Word], first_pt: f64, next_pt: f64) -> Option<Vec<Line>> {
    let mut lines: Vec<Line> = Vec::new();
    let mut start: usize = 0;
    while start < words.len() {
        let measure_pt: f64 = if lines.is_empty() { first_pt } else { next_pt };
        let first: &Word = &words[start];
        // Spaces that open a paragraph or follow a line break take their room.
        // Those at the end of a line do not count.
        let opening_pt: f64 = if start == 0 || first.starts_after_line_break {
            first.before.width_pt
        } else {
            0.0
        };
        let mut line = Fill {
            measure_pt,
            width_pt: opening_pt + first.width_pt,
            opening_pt,
            gaps: first.inside,
            no_break_pt: first.no_break_pt,
        };
        if line.width_pt > measure_pt - SAFE_DISTANCE_PT {
            return None;
        }
        let mut end: usize = start + 1;
        while end < words.len() && !words[end].starts_after_line_break {
            let next: &Word = &words[end];
            let natural: Fill = line.with(next);
            if natural.width_pt <= measure_pt - SAFE_DISTANCE_PT {
                line = natural;
                end += 1;
                continue;
            }
            // Typst may break a line at more places than Word does.
            let after: usize = (end + 1..words.len())
                .find(|index| words[*index].word_breaks_before)
                .unwrap_or(words.len());
            let kept: Fill = words[end..after]
                .iter()
                .fold(line, |line, word| line.with(word));
            if !next.word_breaks_before || !line.keeps(&kept, next.before.count > 0) {
                break;
            }
            line = kept;
            end = after;
        }
        lines.push(Line {
            words: start..end,
            squeeze: line.squeeze(),
        });
        start = end;
    }
    Some(lines)
}

/// The words on a line so far.
#[derive(Clone, Copy)]
struct Fill {
    measure_pt: f64,
    width_pt: f64,
    /// The width of the spaces before the first word.
    opening_pt: f64,
    gaps: Blanks,
    /// The width of the no-break spaces, which Word does not squeeze.
    no_break_pt: f64,
}

impl Fill {
    fn with(self, word: &Word) -> Self {
        Self {
            width_pt: self.width_pt + word.before.width_pt + word.width_pt,
            gaps: self.gaps + word.before + word.inside,
            no_break_pt: self.no_break_pt + word.no_break_pt,
            ..self
        }
    }

    /// Whether Word keeps the text that makes this line `longer` than it can be.
    fn keeps(&self, longer: &Self, follows_space: bool) -> bool {
        if longer.gaps.count == 0 {
            return false;
        }
        let gap_count: f64 = longer.gaps.count as f64;
        let passed_pt: f64 = longer.width_pt - longer.measure_pt - PASSED_END_TOLERANCE_PT;
        if passed_pt > LARGEST_SQUEEZE * longer.gaps.width_pt {
            return false;
        }
        let room_pt: f64 = longer.width_pt - self.width_pt - passed_pt;
        let stretch_pt: f64 = match (follows_space, self.gaps.count) {
            (true, 0) => return true,
            (true, count) => room_pt / count as f64,
            (false, _) => room_pt / gap_count,
        };
        passed_pt / gap_count <= SQUEEZE_PER_STRETCH * stretch_pt
    }

    /// The share of their width that the spaces have to lose for the line to fit. Typst
    /// narrows the no-break spaces too.
    fn squeeze(&self) -> Option<f64> {
        let passed_pt: f64 = self.width_pt - self.measure_pt;
        let blanks_pt: f64 = self.gaps.width_pt + self.opening_pt + self.no_break_pt;
        (passed_pt > -SAFE_DISTANCE_PT).then_some((passed_pt + SQUEEZED_LINE_ROOM_PT) / blanks_pt)
    }
}

/// Cut `runs` where a squeezed line starts and ends. The spaces after a line belong to
/// it.
fn group_lines(runs: &[Run], glyphs: &[Glyph], words: &[Word], lines: &[Line]) -> Vec<LineGroup> {
    // Spaces after a line break open the next line.
    let line_start = |line: &Line| {
        let start: usize = words[line.words.start].glyphs.start;
        let after_blanks: usize = glyphs[..start]
            .iter()
            .rposition(|glyph| glyph.class != BreakClass::Space)
            .map_or(0, |last| last + 1);
        match after_blanks.checked_sub(1).map(|last| glyphs[last].class) {
            None | Some(BreakClass::NewLine) => after_blanks,
            _ => start,
        }
    };
    let mut groups: Vec<(usize, Option<f64>)> = Vec::new();
    for (index, line) in lines.iter().enumerate() {
        let spacing_percent: Option<f64> = line.squeeze.map(|squeeze| 100.0 * (1.0 - squeeze));
        if index == 0
            || spacing_percent.is_some()
            || groups.last().is_some_and(|(_, spacing)| spacing.is_some())
        {
            groups.push((line_start(line), spacing_percent));
        }
    }
    let ends = groups
        .iter()
        .skip(1)
        .map(|(start, _)| (glyphs[*start].run, glyphs[*start].offset))
        .chain([(runs.len(), 0)]);
    let mut start: (usize, usize) = (0, 0);
    groups
        .iter()
        .zip(ends)
        .map(|((_, spacing_percent), end)| {
            let group = LineGroup {
                runs: slice_runs(runs, start, end),
                spacing_percent: *spacing_percent,
            };
            start = end;
            group
        })
        .collect()
}

/// The runs between two positions, each a run and an offset in its text.
fn slice_runs(runs: &[Run], start: (usize, usize), end: (usize, usize)) -> Vec<Run> {
    runs.iter()
        .enumerate()
        .skip(start.0)
        .take_while(|(index, _)| *index < end.0 || (*index == end.0 && end.1 > 0))
        .filter_map(|(index, run)| {
            let from: usize = if index == start.0 { start.1 } else { 0 };
            let to: usize = if index == end.0 {
                end.1
            } else {
                run.text.len()
            };
            (from < to || run.text.is_empty()).then(|| Run {
                text: run.text[from..to].to_string(),
                ..run.clone()
            })
        })
        .collect()
}

#[cfg(all(test, not(target_arch = "wasm32")))]
mod tests {
    use super::super::word_line_ends::{WordEnds, with_line_ends_of_word, with_marks};
    use super::{BreakClass, Glyph, breaks_before};
    use crate::ir::EMPTY_BOX_CHAR;
    use crate::render::pdf::compiled_text_runs;

    /// Every two characters of the classes in a word, after a space and before one: the
    /// lines of a block without width end where the rules say.
    #[test]
    fn typst_ends_a_line_where_the_rules_say() {
        let marks: Vec<char> = "a5([„)]}\"'’“”«»!?,.:;/-–|—…$€+%°&*\u{A0}"
            .chars()
            .chain([EMPTY_BOX_CHAR])
            .collect();
        let mut texts: Vec<String> = Vec::new();
        for first in &marks {
            for second in &marks {
                texts.push(format!("xa{first}{second}bx"));
            }
            texts.extend([
                format!("xa {first}bx"),
                format!("xa{first} bx"),
                format!("xa {first} bx"),
                format!("x5{first}5x"),
            ]);
        }
        let mut source = String::from(
            "#set page(width: 100pt, height: auto)\n\
             #set text(font: \"Libertinus Serif\", hyphenate: false)\n\
             #set par(linebreaks: \"simple\", justify: true)\n",
        );
        for text in &texts {
            let marked: String =
                with_line_ends_of_word(|| with_marks(text, None, WordEnds::OfWord));
            let escaped: String = marked.replace('"', "\\\"");
            // A letter in a frame, so that its line can be read.
            const FRAME: &str = "\") + box(width: 9pt)[□] + text(\"";
            let framed: String = escaped.replace(EMPTY_BOX_CHAR, FRAME);
            source.push_str(&format!("#block(width: 0pt, text(\"{framed}\"))\n"));
        }
        let runs = compiled_text_runs(&source, 0).unwrap();
        let mut lines = runs.iter();
        let mut line: Option<(f64, String)> = None;
        let mut next_line = || {
            loop {
                let run = lines.next();
                match (&mut line, run) {
                    (Some((baseline, text)), Some(run))
                        if (*baseline - run.baseline_pt).abs() < 1.0 =>
                    {
                        text.push_str(&run.text);
                    }
                    (_, Some(run)) => {
                        let finished = line.replace((run.baseline_pt, run.text.clone()));
                        if let Some((_, text)) = finished {
                            return text;
                        }
                    }
                    (_, None) => return line.take().map(|(_, text)| text).unwrap_or_default(),
                }
            }
        };
        for text in &texts {
            let glyphs: Vec<Glyph> = text
                .chars()
                .map(|ch| Glyph {
                    run: 0,
                    offset: 0,
                    ch,
                    class: BreakClass::of(ch).unwrap(),
                    advance_pt: 0.0,
                })
                .collect();
            let classes: Vec<BreakClass> = glyphs.iter().map(|glyph| glyph.class).collect();
            let mut expected: Vec<String> = vec![String::new()];
            for (at, ch) in text.chars().enumerate() {
                if at > 0 && ch != ' ' && breaks_before(&glyphs, &classes, at) {
                    expected.push(String::new());
                }
                let shown: char = if ch == EMPTY_BOX_CHAR { '□' } else { ch };
                expected.last_mut().unwrap().push(shown);
            }
            for part in expected {
                assert_eq!(
                    next_line()
                        .replace(['\u{200B}', '\u{2060}'], "")
                        .trim_matches(' '),
                    part.trim_matches(' '),
                    "{text:?}"
                );
            }
        }
    }
}
