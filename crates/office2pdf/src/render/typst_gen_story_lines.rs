//! The lines of a header or footer paragraph: how many there are, which of them
//! hold inline pictures, and how high Word makes them (issue #2164).

use super::*;

/// One line of runs, as far as its height goes.
#[derive(Clone, Copy, Debug, Default, PartialEq)]
pub(super) struct RunLine {
    /// Height of the tallest inline picture on the line, in points; zero without one.
    pub(super) picture_pt: f64,
    /// Whether the line holds more than pictures and spaces. Lines that only a
    /// lack of width separates count as one here.
    pub(super) holds_text: bool,
}

/// The inline picture a run stands for. An equation is a box on its line as well,
/// but brings a line box of its own ([`hf_equation_line_box_pt`]).
pub(super) fn run_picture(run: &Run) -> Option<&InlineTextBox> {
    run.inline_box
        .as_deref()
        .filter(|_| text::run_equation(run).is_none())
}

/// The runs a header or footer paragraph lays out, pictures included, with a page
/// field as the digits it shapes as.
fn hf_paragraph_layout_runs(paragraph: &HeaderFooterParagraph) -> Vec<Run> {
    paragraph
        .elements
        .iter()
        .filter_map(hf_element_run)
        .collect()
}

pub(super) fn hf_element_run(element: &HFInline) -> Option<Run> {
    match element {
        HFInline::Run(run) => Some(run.clone()),
        HFInline::PageNumber(style) | HFInline::TotalPages(style) => Some(Run {
            text: "1".to_string(),
            style: style.clone(),
            href: None,
            footnote: None,
            inline_box: None,
        }),
        HFInline::Image(_) | HFInline::PositionedTab(_) => None,
    }
}

pub(super) fn hf_paragraph_holds_a_picture(paragraph: &HeaderFooterParagraph) -> bool {
    paragraph
        .elements
        .iter()
        .any(|element| matches!(element, HFInline::Run(run) if run_picture(run).is_some()))
}

fn run_shows_text(run: &Run) -> bool {
    text::run_equation(run).is_some() || !run.text.trim().is_empty()
}

/// The lines a header or footer paragraph takes in `width_pt`, as [`runs_lines`]
/// lays its runs out inside its indents.
pub(super) fn hf_paragraph_lines(paragraph: &HeaderFooterParagraph, width_pt: f64) -> Vec<RunLine> {
    if hf_paragraph_is_mark_line(paragraph) {
        return vec![RunLine::default()];
    }
    let available_pt: f64 = width_pt
        - paragraph.style.indent_left.unwrap_or(0.0)
        - paragraph.style.indent_right.unwrap_or(0.0);
    runs_lines(&hf_paragraph_layout_runs(paragraph), available_pt)
}

/// The lines a paragraph's runs take in `available_pt`.
///
/// Its words and pictures are laid greedily on their widths, as a line breaker
/// fills them, and a hard break starts a line. Kerning is ignored, which the
/// one-line-per-paragraph estimate this replaced ignored as well. A paragraph
/// that cannot be measured — a run without a face, a tab, a face that does
/// not resolve — has only the lines its hard breaks make, so the margin
/// never grows on a guess.
pub(super) fn runs_lines(runs: &[Run], available_pt: f64) -> Vec<RunLine> {
    let is_measurable: bool = available_pt > 0.0 && runs.iter().all(|run| !run.text.contains('\t'));
    let wrapped: Option<Vec<RunLine>> = is_measurable
        .then(|| fill_lines(runs, available_pt, measured_advance_pt))
        .flatten();
    wrapped.unwrap_or_else(|| {
        fill_lines(runs, f64::INFINITY, |_, _| Some(0.0))
            .unwrap_or_else(|| vec![RunLine::default()])
    })
}

/// The width of `text` in the face of `run`. `None` where the face is unknown.
fn measured_advance_pt(run: &Run, text: &str) -> Option<f64> {
    // A table cell's page field shapes as digits, as a story paragraph's
    // [`hf_element_run`] stands it in; its marker has no glyph to measure
    // (issue #2338).
    const FIELDS: [char; 2] = [PAGE_NUMBER_FIELD_CHAR, TOTAL_PAGES_FIELD_CHAR];
    let text: std::borrow::Cow<'_, str> = if text.contains(FIELDS) {
        text.replace(FIELDS, "1").into()
    } else {
        text.into()
    };
    if run.style.all_caps == Some(true) || run.style.small_caps == Some(true) {
        let run = Run {
            text: text.into_owned(),
            ..run.clone()
        };
        return runs_as_drawn(&[run])
            .iter()
            .map(|piece| measured_advance_pt(piece, &piece.text))
            .sum();
    }
    let family: &str = run.style.font_family.as_deref()?;
    let is_bold: bool = matches!(run.style.bold, Some(true));
    let font_size_pt: f64 =
        drawn_font_size_pt(run).unwrap_or(crate::defaults::TYPST_DEFAULT_FONT_SIZE_PT);
    let boxes_pt: f64 = text.matches(is_check_box).count() as f64 * check_box_side_pt(run);
    let text: String = text.replace(is_check_box, "");
    let text_em: f64 = crate::render::pdf::text_advance_em(family, is_bold, &text)?;
    Some(text_em * font_size_pt + boxes_pt)
}

const LINE_BREAKS: [char; 3] = ['\n', '\r', '\u{000B}'];

struct LineFiller {
    available_pt: f64,
    lines: Vec<RunLine>,
    /// Index of the line the last hard break started.
    paragraph_line: usize,
    line_width_pt: f64,
    pending_word_pt: f64,
}

impl LineFiller {
    fn place(&mut self, width_pt: f64, picture_pt: f64) {
        if width_pt > 0.0
            && self.line_width_pt > 0.0
            && self.line_width_pt + width_pt > self.available_pt
        {
            self.lines.push(RunLine::default());
            self.line_width_pt = 0.0;
        }
        self.line_width_pt += width_pt;
        if let Some(line) = self.lines.last_mut() {
            line.picture_pt = line.picture_pt.max(picture_pt);
        }
    }

    fn end_word(&mut self) {
        let word_pt: f64 = std::mem::take(&mut self.pending_word_pt);
        self.place(word_pt, 0.0);
    }

    fn end_line(&mut self, holds_text: bool) {
        self.end_word();
        for line in &mut self.lines[self.paragraph_line..] {
            line.holds_text = holds_text;
        }
    }

    fn break_line(&mut self, holds_text: bool) {
        self.end_line(holds_text);
        self.paragraph_line = self.lines.len();
        self.lines.push(RunLine::default());
        self.line_width_pt = 0.0;
    }
}

fn fill_lines(
    runs: &[Run],
    available_pt: f64,
    advance_pt: impl Fn(&Run, &str) -> Option<f64>,
) -> Option<Vec<RunLine>> {
    let mut filler = LineFiller {
        available_pt,
        lines: vec![RunLine::default()],
        paragraph_line: 0,
        line_width_pt: 0.0,
        pending_word_pt: 0.0,
    };
    let mut holds_text: bool = false;
    for run in runs {
        if let Some(picture) = run_picture(run) {
            // A line may break on either side of a picture.
            filler.end_word();
            filler.place(picture.width, picture.height);
            continue;
        }
        holds_text |= text::run_equation(run).is_some();
        // OOXML may split a word into runs even when its formatting is
        // unchanged. Only an actual space or hard break ends the word.
        for piece in run
            .text
            .split_inclusive(|c| c == ' ' || LINE_BREAKS.contains(&c))
        {
            let word: &str = piece.trim_end_matches(|c| c == ' ' || LINE_BREAKS.contains(&c));
            holds_text |= !word.trim().is_empty();
            filler.pending_word_pt += advance_pt(run, word)?;
            if piece.ends_with(' ') {
                filler.end_word();
                filler.line_width_pt += advance_pt(run, " ")?;
            } else if piece.ends_with(LINE_BREAKS) {
                filler.break_line(std::mem::take(&mut holds_text));
            }
        }
    }
    filler.end_line(holds_text);
    Some(filler.lines)
}

/// The ascent and descent, in points, Word gives one line of a header or footer
/// paragraph.
///
/// A picture stands on the baseline like a letter of its height. A line of
/// nothing but pictures and spaces is as high as the tallest of them, and no
/// lower than its face's natural line, all of it above the baseline. A
/// `w:lineRule="auto"` multiple scales that natural line, not the picture's height,
/// and what it adds or takes goes where it goes on a line of text
/// ([`hf_paragraph_line_box_pt`]). An at-least height is a floor under the whole
/// line, and an exact line stays as it is stated. All
/// measured in Word for Mac 16.118 (issue #2164).
pub(super) fn hf_line_box_pt(
    paragraph: &HeaderFooterParagraph,
    line: RunLine,
) -> Option<(f64, f64)> {
    if let Some(crate::ir::LineSpacing::Exact(line_pt)) = paragraph.style.line_spacing
        && line_pt > 0.0
    {
        return (!hf_paragraph_box_runs(paragraph).is_empty())
            .then(|| text::word_exact_line_box_pt(line_pt));
    }
    let (text_ascent_pt, text_descent_pt) = hf_paragraph_natural_line_box_pt(paragraph)?;
    let natural_pt: f64 = text_ascent_pt + text_descent_pt;
    let (ascent_pt, descent_pt) = if line.picture_pt <= 0.0 {
        (text_ascent_pt, text_descent_pt)
    } else if line.holds_text {
        (text_ascent_pt.max(line.picture_pt), text_descent_pt)
    } else {
        (natural_pt.max(line.picture_pt), 0.0)
    };
    match paragraph.style.line_spacing {
        Some(crate::ir::LineSpacing::Proportional(factor)) if factor > 0.0 => {
            let picture_extra_pt: f64 = ascent_pt + descent_pt - natural_pt;
            let line_pt: f64 = natural_pt * factor + picture_extra_pt;
            if factor >= 1.0 {
                Some((ascent_pt, line_pt - ascent_pt))
            } else {
                let scaled_descent_pt: f64 = descent_pt * factor;
                Some((line_pt - scaled_descent_pt, scaled_descent_pt))
            }
        }
        Some(crate::ir::LineSpacing::AtLeast(least_pt)) => {
            let extra_pt: f64 = (least_pt - ascent_pt - descent_pt).max(0.0);
            Some((ascent_pt + extra_pt, descent_pt))
        }
        _ => Some((ascent_pt, descent_pt)),
    }
}

/// The height of these lines of a header or footer paragraph in Word, without the
/// paragraph's rules, in points.
pub(super) fn hf_lines_height_pt(
    paragraph: &HeaderFooterParagraph,
    lines: &[RunLine],
) -> Option<f64> {
    lines.iter().try_fold(0.0, |total, line| {
        let (ascent_pt, descent_pt) = hf_line_box_pt(paragraph, *line)?;
        Some(total + (ascent_pt + descent_pt))
    })
}

/// The runs that give a paragraph without any text its face: those of its pictures.
pub(super) fn hf_picture_metric_runs(paragraph: &HeaderFooterParagraph) -> Vec<Run> {
    paragraph
        .elements
        .iter()
        .filter_map(|element| match element {
            HFInline::Run(run) if run_picture(run).is_some() => Some(Run {
                text: "M".to_string(),
                style: run.style.clone(),
                href: None,
                footnote: None,
                inline_box: None,
            }),
            _ => None,
        })
        .collect()
}

/// Whether the elements of a line are pictures and spaces alone, so that no text
/// gives the line a descent.
pub(super) fn hf_line_is_pictures_only(line: &[HFInline]) -> bool {
    let mut holds_a_picture: bool = false;
    for element in line {
        match element {
            HFInline::Run(run) if run_picture(run).is_some() => holds_a_picture = true,
            HFInline::Run(run) if !run_shows_text(run) => {}
            HFInline::PositionedTab(_) => {}
            _ => return false,
        }
    }
    holds_a_picture
}

/// Where the pictures of a line stand: in the line box Word gives them in this
/// paragraph, on a line with text or without.
#[derive(Clone, Copy)]
pub(super) struct PictureLine<'a> {
    pub(super) paragraph: &'a HeaderFooterParagraph,
    pub(super) holds_text: bool,
}

impl PictureLine<'_> {
    /// Write a picture in a box as high as the line it needs. The picture hangs out
    /// at the top of a line that is lower than it, and an exact line cuts it off.
    pub(super) fn write(
        self,
        out: &mut String,
        picture: &InlineTextBox,
        ctx: &mut GenCtx,
    ) -> Result<(), ConvertError> {
        let line = RunLine {
            picture_pt: picture.height,
            holds_text: self.holds_text,
        };
        let Some((ascent_pt, descent_pt)) = hf_line_box_pt(self.paragraph, line) else {
            return text::write_inline_text_box(out, picture, 0.0, None, ctx);
        };
        let is_clipped: bool = matches!(
            self.paragraph.style.line_spacing,
            Some(crate::ir::LineSpacing::Exact(line_pt)) if line_pt > 0.0
        ) && picture.height > ascent_pt;
        let _ = write!(
            out,
            "#box(width: {}pt, height: {}pt, baseline: {}pt{})[#place(bottom + left, dy: -{}pt)[",
            format_f64(picture.width),
            format_f64(ascent_pt + descent_pt),
            format_f64(descent_pt),
            if is_clipped { ", clip: true" } else { "" },
            format_f64(descent_pt),
        );
        text::write_inline_text_box(out, picture, 0.0, None, ctx)?;
        out.push_str("]]");
        Ok(())
    }
}
