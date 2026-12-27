//! The capitals that Word and PowerPoint print for the small letters of a run.
//!
//! Neither uses the small capitals of a font. Both draw the ordinary capital of a small
//! letter in a size of 0.8 of the run's, in every face, and the text of their PDFs has
//! these capitals too (issue #3035). Everything else keeps the size of the run: capitals,
//! digits, punctuation, East Asian text. The line, the underline and the highlight are
//! those of the full size as well.
//!
//! Measured with Word 16.118 and PowerPoint 16.118 for Mac, and Word's sizes also in PDFs
//! made by Word for Windows:
//!
//! | | Word | PowerPoint |
//! |---|---|---|
//! | the size of 0.8, rounded to | half points | whole points |
//! | a space | is as small as the letters | has the full size |
//! | a superscript or subscript | gets 0.8 of its own size | gets capitals only |
//! | pair kerning beside a letter of the other size | none | in the size of the left one |
//!
//! TODO(run language): the capital of `i` is `İ` in Turkish and Azerbaijani text, and Greek
//! and (in Word) French of France lose their accents. The IR has no language of a run.

use std::borrow::Cow;

use super::*;
use crate::render::pdf::FaceScriptMetrics;
use crate::render::word_text_layer::{WORD_JOINER, ZERO_WIDTH_SPACE};

thread_local! {
    static RULE: std::cell::Cell<CapitalRule> = const { std::cell::Cell::new(CapitalRule::Word) };
}

/// The program whose capitals are drawn.
#[derive(Clone, Copy, Debug, PartialEq)]
pub(super) enum CapitalRule {
    Word,
    PowerPoint,
}

/// Run `operation` with the capitals of PowerPoint, restoring the enclosing state even when
/// generation panics.
pub(in super::super) fn with_powerpoint_capitals<T>(operation: impl FnOnce() -> T) -> T {
    RULE.with(|rule| {
        let previous: CapitalRule = rule.replace(CapitalRule::PowerPoint);
        let result = std::panic::catch_unwind(std::panic::AssertUnwindSafe(operation));
        rule.set(previous);
        match result {
            Ok(value) => value,
            Err(panic) => std::panic::resume_unwind(panic),
        }
    })
}

impl CapitalRule {
    fn current() -> Self {
        RULE.with(std::cell::Cell::get)
    }

    /// What is drawn for `letter` in capitals. A letter whose capital has several
    /// characters, such as `ß`, stays as it is. PowerPoint draws only the first of them for
    /// a ligature (`F` for `ﬁ`) and may lose the text after it, which is not copied.
    fn capital(self, letter: char) -> char {
        let mut capitals = letter.to_uppercase();
        let (Some(capital), None) = (capitals.next(), capitals.next()) else {
            return match (self, letter) {
                (Self::Word, '\u{390}') => '\u{3AA}',
                (Self::Word, '\u{3B0}') => '\u{3AB}',
                _ => letter,
            };
        };
        // Word leaves phonetic, polytonic Greek and Georgian letters alone, and a few that
        // have the capital of another letter or a rare one: `µ`, `ſ`, `ẛ` and old Greek.
        let is_left_alone: bool = self == Self::Word
            && (!matches!(
                capital,
                '\u{41}'..='\u{109F}' | '\u{1E00}'..='\u{1EFF}' | '\u{FF21}'..='\u{FF3A}'
            ) || matches!(
                letter,
                '\u{B5}' | '\u{17F}' | '\u{1E9B}' | '\u{1FBE}' | '\u{371}'
                    ..='\u{37D}'
                        | '\u{3D7}'
                        | '\u{3D9}'
                        | '\u{3F2}'
                        | '\u{3F3}'
                        | '\u{3F5}'
                        | '\u{3F8}'
                        | '\u{3FB}'
            ));
        if is_left_alone { letter } else { capital }
    }

    /// Whether `ch` is drawn in the reduced size.
    fn reduces(self, ch: char) -> bool {
        match ch {
            ' ' => self == Self::Word,
            // Modifier letters, Georgian, Roman numerals such as `ⅳ`, circled letters.
            '\u{2B0}'..='\u{2FF}'
            | '\u{37A}'
            | '\u{10D0}'..='\u{10FF}'
            | '\u{1D00}'..='\u{1DBF}'
            | '\u{2090}'..='\u{209C}'
            | '\u{2160}'..='\u{24FF}' => false,
            // Letters like `ǅ`, a capital beside a small letter, have a capital too.
            _ => ch.is_lowercase() || !ch.to_uppercase().eq([ch]),
        }
    }

    /// The size of the capitals in a run of `size_pt`.
    fn reduced_size_pt(self, size_pt: f64) -> f64 {
        const SHARE: f64 = 0.8;
        match self {
            Self::Word => ((size_pt * 2.0 * SHARE).round() / 2.0).max(0.5),
            Self::PowerPoint => (size_pt * SHARE).round().max(1.0),
        }
    }
}

/// Whether `ch` is drawn over or with the character before it, and so in its size.
///
/// TODO(rare): Word draws a combining accent in the full size.
fn joins_previous(ch: char) -> bool {
    is_line_end_mark(ch)
        || matches!(
            ch,
            '\u{300}'..='\u{36F}' | '\u{200C}' | '\u{200D}' | '\u{FE00}'..='\u{FE0F}'
        )
}

/// Whether `ch` only says where a line ends, as [`super::word_line_ends`] writes it.
fn is_line_end_mark(ch: char) -> bool {
    matches!(ch, WORD_JOINER | ZERO_WIDTH_SPACE)
}

/// `text` in the capitals of a run that has all capitals.
pub(super) fn all_capitals(text: &str) -> String {
    let rule = CapitalRule::current();
    text.chars().map(|ch| rule.capital(ch)).collect()
}

/// Characters of a run that are drawn in one size and written in one way.
#[derive(Clone, Debug, PartialEq)]
struct Piece {
    source: String,
    drawn: String,
    is_reduced: bool,
    /// Whether Typst makes the same capitals of `source`.
    is_cased: bool,
    /// Whether it ends a word without a full character, so that a line of such words would
    /// not get the height of the full size.
    ends_low_word: bool,
}

impl Piece {
    fn first(&self) -> Option<char> {
        self.drawn.chars().next()
    }

    fn last(&self) -> Option<char> {
        self.drawn.chars().rev().find(|ch| !is_line_end_mark(*ch))
    }

    /// This piece without the space at its end, and that space.
    fn split_last_space(&self) -> Option<(Self, Self)> {
        let part = |source: &str, drawn: &str| Self {
            source: source.to_string(),
            drawn: drawn.to_string(),
            ..self.clone()
        };
        Some((
            part(
                self.source.strip_suffix(' ')?,
                self.drawn.strip_suffix(' ')?,
            ),
            part(" ", " "),
        ))
    }
}

fn pieces(rule: CapitalRule, text: &str) -> Vec<Piece> {
    let mut pieces: Vec<Piece> = Vec::new();
    // Whether the word so far has no full character.
    let mut is_low_word: bool = false;
    let mut follows_space: bool = true;
    for ch in text.chars() {
        if joins_previous(ch)
            && let Some(last) = pieces.last_mut()
        {
            last.source.push(ch);
            last.drawn.push(ch);
            continue;
        }
        let drawn: char = rule.capital(ch);
        let is_reduced: bool = rule.reduces(ch);
        let is_cased: bool = ch.to_uppercase().eq([drawn]);
        if ch != ' ' {
            is_low_word = is_reduced && (is_low_word || follows_space);
        } else if is_low_word && let Some(last) = pieces.last_mut() {
            last.ends_low_word = true;
            is_low_word = false;
        }
        follows_space = ch == ' ';
        match pieces.last_mut() {
            Some(last)
                if (last.is_reduced, last.is_cased) == (is_reduced, is_cased)
                    && !last.ends_low_word =>
            {
                last.source.push(ch);
                last.drawn.push(drawn);
            }
            _ => pieces.push(Piece {
                source: ch.to_string(),
                drawn: drawn.to_string(),
                is_reduced,
                is_cased,
                ends_low_word: false,
            }),
        }
    }
    if is_low_word && let Some(last) = pieces.last_mut() {
        last.ends_low_word = true;
    }
    pieces
}

/// The room between two pieces.
enum Gap {
    /// In points.
    Known(f64),
    /// Typst code that measures it, for a place with a context.
    Measured(String),
}

/// Gives the line the height of the run at the end of a word of only reduced letters. The
/// `context` keeps it out of the bookmark of a heading.
const STRUT: &str = "#context text(tracking: 0pt)[#sym.wj]";

/// The small capitals of a run.
#[derive(Debug, Clone, Copy)]
pub(super) struct SmallCapitals<'a> {
    style: &'a TextStyle,
    script: Option<RunScript>,
    face: Option<FaceScriptMetrics>,
    /// The edges of the highlight, if they are not those of Typst.
    highlight_em: Option<(f64, f64)>,
    rule: CapitalRule,
    /// The size of the full letters and that of the reduced ones.
    full_pt: f64,
    reduced_pt: f64,
}

impl<'a> SmallCapitals<'a> {
    /// `None` for a run without small capitals. In a run that has both, all are full.
    pub(super) fn of(run: &'a Run) -> Option<Self> {
        let style: &TextStyle = &run.style;
        if style.small_caps != Some(true) || style.all_caps == Some(true) {
            return None;
        }
        let rule = CapitalRule::current();
        let script: Option<RunScript> = RunScript::of(run);
        let full_pt: f64 = script.map_or_else(|| run_size_pt(run), |script| script.size_pt());
        let is_powerpoint_script: bool =
            rule == CapitalRule::PowerPoint && baseline_shift_move(style).is_some();
        Some(Self {
            style,
            script,
            face: run_face_metrics(run),
            highlight_em: drawingml_highlight_edges_em(run),
            rule,
            full_pt,
            reduced_pt: if is_powerpoint_script {
                full_pt
            } else {
                rule.reduced_size_pt(full_pt)
            },
        })
    }

    /// The edges of the highlight of full letters above and below the baseline.
    pub(super) fn highlight_edges_pt(&self) -> Option<(f64, f64)> {
        let (top_em, bottom_em) = self.highlight_em.or(self.face.map(|face| face.highlight))?;
        Some((top_em * self.full_pt, bottom_em * self.full_pt))
    }

    /// The depth and the thickness of the underline of full letters.
    pub(super) fn underline_pt(&self) -> Option<(f64, f64)> {
        let (depth_em, thickness_em) = self.face?.underline;
        Some((depth_em * self.full_pt, thickness_em * self.full_pt))
    }

    /// The height and the thickness of the line that strikes full letters through.
    pub(super) fn strikethrough_pt(&self) -> Option<(f64, f64)> {
        let (height_em, thickness_em) = self.face?.strikethrough;
        Some((height_em * self.full_pt, thickness_em * self.full_pt))
    }

    /// `text` as it is drawn.
    pub(super) fn drawn(&self, text: &str) -> String {
        text.chars().map(|ch| self.rule.capital(ch)).collect()
    }

    /// The markup of `text`, for the inside of the `#text(...)` of the run.
    /// `keeps_opening_space` is as in [`RunPlace`].
    pub(super) fn markup(&self, text: &str, keeps_opening_space: bool) -> String {
        let mut markup = String::new();
        let pieces: Vec<Piece> = pieces(self.rule, text);
        // No line ends beside a word joiner, so the strut of a run of spaces is in front.
        if self.script.is_none() && !text.is_empty() && text.chars().all(|ch| ch == ' ') {
            markup.push_str(STRUT);
        }
        for (index, piece) in pieces.iter().enumerate() {
            let opens_run: bool = index == 0 && keeps_opening_space;
            let next: Option<&Piece> = pieces.get(index + 1);
            let gap: Option<Gap> = next.and_then(|next| self.gap(piece, next));
            // A line may end after a space, so the space itself is wider there.
            if let Some(gap) = &gap
                && let Some((before, space)) = piece.split_last_space()
            {
                let has_text_before: bool = !before.source.is_empty();
                if has_text_before {
                    self.write_piece(&mut markup, &before, opens_run, None);
                    if let Some(gap) = self.gap(&before, &space) {
                        self.write_gap(&mut markup, &gap);
                    }
                }
                self.write_piece(
                    &mut markup,
                    &space,
                    opens_run && !has_text_before,
                    Some(gap),
                );
                continue;
            }
            self.write_piece(&mut markup, piece, opens_run, None);
            if let Some(gap) = gap {
                self.write_gap(&mut markup, &gap);
            } else if piece.ends_low_word && self.script.is_none() {
                markup.push_str(STRUT);
            }
        }
        markup
    }

    /// Typst makes the capitals where it can, so that a heading keeps its own letters for
    /// its bookmark, as in a PDF from Word. `gap` is the room after a `piece` that is a
    /// space.
    fn write_piece(
        &self,
        out: &mut String,
        piece: &Piece,
        keeps_opening_space: bool,
        gap: Option<&Gap>,
    ) {
        let text: &str = if piece.is_cased {
            &piece.source
        } else {
            &piece.drawn
        };
        let mut letters: String = match text.strip_prefix(' ') {
            Some(rest) if keeps_opening_space && !rest.starts_with(' ') => {
                format!("#\" \";{}", escape_typst(rest))
            }
            _ => escape_typst(text),
        };
        // The letters of the next run join these, and so keep their letter space and their
        // kerning, if both have the same styles. So the spaces get them too.
        if piece.is_cased && (piece.is_reduced || piece.source != piece.drawn) {
            letters = format!("#upper[{letters}]");
        }
        letters = match gap {
            Some(Gap::Known(gap_pt)) => format!(
                "#text(spacing: 100% + {}pt)[{letters}]",
                format_f64(*gap_pt)
            ),
            Some(Gap::Measured(gap)) => {
                format!("#context text(spacing: 100% + {gap})[{letters}]")
            }
            None => letters,
        };
        let size_pt: f64 = self.size_pt(piece);
        let _ = match &self.script {
            Some(script) => write!(
                out,
                "{}{letters}]]",
                script.opening_for_size(size_pt, self.style.letter_spacing)
            ),
            None if size_pt != self.full_pt => {
                write!(out, "#text(size: {})[{letters}]", self.size_markup(size_pt))
            }
            // Text after a content block could go on with the expression.
            None => write!(out, "#[{letters}]"),
        };
    }

    fn size_pt(&self, piece: &Piece) -> f64 {
        if piece.is_reduced {
            self.reduced_pt
        } else {
            self.full_pt
        }
    }

    fn size_markup(&self, size_pt: f64) -> String {
        match self.style.font_size {
            Some(_) => format!("{}pt", format_f64(size_pt)),
            None => format!("{}em", format_f64(size_pt / self.full_pt)),
        }
    }

    /// The room between two pieces, which Typst shapes one by one: their letter space and
    /// their kerning, if there is any.
    fn gap(&self, left: &Piece, right: &Piece) -> Option<Gap> {
        let kerns: bool = kerning_param(self.style, KerningText::known(""))
            .is_none_or(|param| !param.ends_with("false"));
        let is_kerned_pair: bool = match self.rule {
            CapitalRule::Word => left.is_reduced == right.is_reduced && left.last() != Some(' '),
            CapitalRule::PowerPoint => true,
        };
        if kerns
            && is_kerned_pair
            && let (Some(left_letter), Some(right_letter)) = (left.last(), right.first())
        {
            // The letters get the letter space of the run, except the last one, so the
            // difference has it too. A space at the end would have no width.
            return Some(Gap::Measured(format!(
                "{{ let width(letters) = measure(text(size: {}, letters)).width; \
                 width(\"{left}{right}.\") - width(\"{left}\") - width(\"{right}.\") }}",
                self.size_markup(self.size_pt(left)),
                left = escape_typst_string(&left_letter.to_string()),
                right = escape_typst_string(&right_letter.to_string()),
            )));
        }
        self.style
            .letter_spacing
            .filter(|spacing_pt| *spacing_pt != 0.0)
            .map(Gap::Known)
    }

    /// Write the room between two letters, with the lines and the highlight of the run. It
    /// is a strut too.
    fn write_gap(&self, out: &mut String, gap: &Gap) {
        let bands: String = self.bands_in_gap();
        let room: &str = if bands.is_empty() {
            "#h(gap)"
        } else {
            "#box(width: gap, height: 0pt, place(top + left, bands))"
        };
        let gap: String = match gap {
            Gap::Known(gap_pt) => format!("{}pt", format_f64(*gap_pt)),
            Gap::Measured(gap) => gap.clone(),
        };
        let bands: String = if bands.is_empty() {
            bands
        } else {
            format!("let bands = {{ {bands}}}; ")
        };
        let _ = write!(
            out,
            "#context {{ let gap = {gap}; {bands}text(tracking: 0pt)[#sym.wj{room}#sym.wj] }}"
        );
    }

    /// The highlight, the underline and the strikethrough between two letters, in Typst code.
    fn bands_in_gap(&self) -> String {
        if self.script.is_some() {
            return String::new();
        }
        let text_color: Color = self.style.color.unwrap_or(Color::black());
        let line = |is_on: Option<bool>, line_pt: Option<(f64, f64)>, side: f64| {
            let (distance, thickness) = line_pt.filter(|_| is_on == Some(true))?;
            Some((side * distance - thickness / 2.0, thickness, text_color))
        };
        let highlight = self
            .style
            .text_background()
            .zip(self.highlight_edges_pt())
            .map(|(color, (top, bottom))| (-top, top + bottom, color));
        let mut bands = String::new();
        for (top, height, color) in [
            highlight,
            line(self.style.underline, self.underline_pt(), 1.0),
            line(self.style.strikethrough, self.strikethrough_pt(), -1.0),
        ]
        .into_iter()
        .flatten()
        {
            let _ = write!(
                bands,
                "place(dy: {}pt, rect(width: calc.max(gap, 0pt), height: {}pt, fill: {})); ",
                format_f64(top),
                format_f64(height),
                rgb(&color)
            );
        }
        bands
    }

    /// The markup of `text` on the grid of PowerPoint, as [`write_powerpoint_grid_run_content`]
    /// writes that of a run in one size.
    pub(super) fn powerpoint_grid_markup(&self, text: &str) -> String {
        let letters: Vec<(char, bool)> = text
            .chars()
            .map(|ch| (self.rule.capital(ch), self.rule.reduces(ch)))
            .collect();
        let quoted = |letter: char| format!("\"{}\"", escape_typst_string(&letter.to_string()));
        let size: String = self.size_markup(self.reduced_pt);
        let mut markup = String::new();
        let mut start: usize = 0;
        for (index, &(letter, _)) in letters.iter().enumerate() {
            if letter == ' ' {
                self.write_powerpoint_word(&mut markup, &letters[start..index]);
                let left: Option<&(char, bool)> = index.checked_sub(1).map(|left| &letters[left]);
                let right: Option<&(char, bool)> = letters.get(index + 1);
                let name = |letter: Option<&(char, bool)>| {
                    letter.map_or("\"\"".to_string(), |(letter, _)| quoted(*letter))
                };
                let left_size: String = match left {
                    Some((_, true)) => format!(", left-size: {size}"),
                    _ => String::new(),
                };
                let _ = write!(
                    markup,
                    "#o2p-pptx-space({}, {}{left_size})",
                    name(left),
                    name(right)
                );
                start = index + 1;
            } else if letter == '-' {
                self.write_powerpoint_word(&mut markup, &letters[start..=index]);
                if index + 1 < letters.len() {
                    markup.push_str("#box[]");
                }
                start = index + 1;
            }
        }
        self.write_powerpoint_word(&mut markup, &letters[start..]);
        markup
    }

    /// PowerPoint kerns two letters of different sizes in the size of the left one.
    fn write_powerpoint_word(&self, out: &mut String, letters: &[(char, bool)]) {
        if letters.is_empty() {
            return;
        }
        let size: String = self.size_markup(self.reduced_pt);
        let sized = |is_reduced: bool, content: String| {
            if is_reduced {
                format!("#text(size: {size})[{content}]")
            } else {
                format!("#[{content}]")
            }
        };
        let quoted = |letter: char| format!("\"{}\"", escape_typst_string(&letter.to_string()));
        out.push_str("#o2p-pptx-word([");
        let mut last: Option<(char, bool)> = None;
        for piece in letters.chunk_by(|(_, left), (_, right)| left == right) {
            let (first, is_reduced) = piece[0];
            if let Some((left, left_is_reduced)) = last {
                let kerning: String =
                    format!("#o2p-pptx-kerning({}, {})", quoted(left), quoted(first));
                out.push_str(&sized(left_is_reduced, kerning));
            }
            let text: String = piece.iter().map(|(letter, _)| letter).collect();
            out.push_str(&sized(is_reduced, escape_typst(&text)));
            last = piece.last().copied();
        }
        if letters.iter().all(|(_, is_reduced)| *is_reduced) {
            out.push_str(STRUT);
        }
        out.push_str("], (");
        for &(letter, is_reduced) in letters {
            if is_reduced {
                let _ = write!(out, "text(size: {size}, {}),", quoted(letter));
            } else {
                let _ = write!(out, "{},", quoted(letter));
            }
        }
        out.push_str("))");
    }
}

/// `runs` in the letters and sizes in which they are drawn, for everything that measures
/// their text. Each character stays one character, and no run has capitals left to make.
pub(crate) fn runs_as_drawn(runs: &[Run]) -> Cow<'_, [Run]> {
    let has_capitals =
        |run: &Run| run.style.all_caps == Some(true) || run.style.small_caps == Some(true);
    if !runs.iter().any(has_capitals) {
        return Cow::Borrowed(runs);
    }
    let mut drawn: Vec<Run> = Vec::new();
    for run in runs {
        if !has_capitals(run) {
            drawn.push(run.clone());
            continue;
        }
        let style = TextStyle {
            all_caps: None,
            small_caps: None,
            ..run.style.clone()
        };
        // An empty run may hold a picture or a note.
        let capitals = SmallCapitals::of(run).filter(|_| !run.text.is_empty());
        let Some(capitals) = capitals else {
            drawn.push(Run {
                text: all_capitals(&run.text),
                style,
                ..run.clone()
            });
            continue;
        };
        for piece in pieces(capitals.rule, &run.text) {
            let mut style: TextStyle = style.clone();
            if piece.is_reduced {
                style.font_size = style.font_size.map(|_| capitals.reduced_pt);
                style.vertical_align = None;
            }
            drawn.push(Run {
                text: piece.drawn,
                style,
                ..run.clone()
            });
        }
    }
    Cow::Owned(drawn)
}
