//! The lines of a header or footer paragraph: how many there are, which of them
//! hold inline pictures, and how high Word makes them (issue #2164).

use super::*;
use crate::ir::text_counts_in_line_height;

/// One line of runs, as far as its height goes.
#[derive(Clone, Copy, Debug, Default, PartialEq)]
pub(super) struct RunLine {
    /// Height of the tallest inline picture on the line, in points; zero without one.
    pub(super) picture_pt: f64,
    /// Whether the line holds more than pictures and spaces. Lines that only a
    /// lack of width separates count as one here.
    pub(super) holds_text: bool,
    /// The natural ascent and descent of the runs on the line, in points, where the lines
    /// of the paragraph differ in it ([`hf_paragraph_mixes_line_boxes`]).
    pub(super) text_box_pt: Option<(f64, f64)>,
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

/// Whether a header or footer paragraph holds nothing but tabs, spaces and line breaks.
pub(super) fn hf_paragraph_shows_only_spaces(paragraph: &HeaderFooterParagraph) -> bool {
    !paragraph.elements.is_empty()
        && !paragraph
            .elements
            .iter()
            .any(HFInline::counts_in_line_height)
}

/// The natural ascent and descent of a line that holds nothing but the text of `run`, in
/// points. `None` for a picture, which has its own height ([`RunLine::picture_pt`]).
fn run_line_box_pt(run: &Run) -> Option<(f64, f64)> {
    if run.inline_box.is_some() {
        return None;
    }
    let edges_pt: (f64, f64) = text::word_header_line_box_pt(std::slice::from_ref(run))?;
    Some(text::raised_edges(
        text::line_raise_pt(run),
        edges_pt,
        edges_pt,
        text::RaisedLine::Open,
    ))
}

/// The run whose box Word gives a line without anything it counts in a line's height, such
/// as an empty one or one of tabs: the break that ends the line, or the paragraph mark
/// under the last one (measured in Word for Mac 16.118, issue #2328).
fn open_line_run(
    paragraph: &HeaderFooterParagraph,
    line: &[HFInline],
    line_break: Option<&HFInline>,
) -> Option<Run> {
    match line_break {
        Some(line_break) => hf_element_run(line_break),
        None => hf_mark_metric_run(paragraph, "M")
            .or_else(|| hf_element_run(line.last().or(paragraph.elements.last())?)),
    }
}

/// The lines of a header or footer paragraph between its hard breaks, each with the break
/// that ends it. The last one, which no break ends, may be empty.
pub(super) fn hf_hard_lines(
    paragraph: &HeaderFooterParagraph,
) -> impl Iterator<Item = (&[HFInline], Option<&HFInline>)> {
    let ends_with_a_break: bool = paragraph.elements.last().is_some_and(is_hf_line_break);
    paragraph
        .elements
        .split_inclusive(is_hf_line_break)
        .map(|line| match line.split_last() {
            Some((last, before)) if is_hf_line_break(last) => (before, Some(last)),
            _ => (line, None),
        })
        .chain(ends_with_a_break.then_some((&[][..], None)))
}

/// The [`hf_hard_lines`] of a header or footer paragraph that take the box of their
/// [`open_line_run`].
fn hf_open_lines(
    paragraph: &HeaderFooterParagraph,
) -> impl Iterator<Item = (&[HFInline], Option<&HFInline>)> {
    hf_hard_lines(paragraph).filter(|(line, _)| !line.iter().any(HFInline::counts_in_line_height))
}

fn hf_open_line_runs(paragraph: &HeaderFooterParagraph) -> impl Iterator<Item = Run> {
    hf_open_lines(paragraph)
        .filter_map(|(line, line_break)| open_line_run(paragraph, line, line_break))
}

/// The natural boxes that the lines of a header or footer paragraph take in Word or in the
/// flowed story, which gives spaces, and the tabs and breaks on an empty line, the room of
/// letters of their size.
pub(super) fn hf_paragraph_line_boxes_pt(paragraph: &HeaderFooterParagraph) -> Vec<(f64, f64)> {
    let glyph_runs = hf_paragraph_layout_runs(paragraph)
        .into_iter()
        .filter(|run| {
            run.text
                .chars()
                .any(|c| c != '\t' && !LINE_BREAKS.contains(&c))
        });
    let runs_of_open_lines = hf_open_lines(paragraph)
        .flat_map(|(line, line_break)| line.iter().chain(line_break.or(paragraph.elements.last())))
        .filter_map(hf_element_run);
    hf_paragraph_natural_line_box_pt(paragraph)
        .into_iter()
        .chain(
            glyph_runs
                .chain(runs_of_open_lines)
                .chain(hf_open_line_runs(paragraph))
                .filter_map(|run| run_line_box_pt(&run)),
        )
        .collect()
}

/// Whether Word gives the lines of a header or footer paragraph boxes that depend on the
/// runs on them, because its text and what holds its empty lines open have several faces
/// or sizes (issue #2328).
///
/// An exact line is as high as it is stated whatever it holds.
/// TODO(equations): each line of a paragraph with one takes the box of the largest run.
pub(super) fn hf_paragraph_mixes_line_boxes(paragraph: &HeaderFooterParagraph) -> bool {
    if matches!(
        paragraph.style.line_spacing,
        Some(crate::ir::LineSpacing::Exact(_))
    ) {
        return false;
    }
    let runs: Vec<Run> = hf_paragraph_layout_runs(paragraph);
    if runs.iter().any(|run| text::run_equation(run).is_some()) {
        return false;
    }
    // The box of the whole paragraph knows no raised text.
    if runs.iter().any(|run| text::line_raise_pt(run) != 0.0) {
        return true;
    }
    runs.into_iter()
        .filter(|run| run.inline_box.is_none() && run.counts_in_line_height())
        .chain(hf_open_line_runs(paragraph))
        .map(|run| run_line_box_pt(&run))
        .collect::<Option<Vec<(f64, f64)>>>()
        .is_some_and(line_boxes_differ)
}

/// Whether any two of these ascents and descents differ.
pub(super) fn line_boxes_differ(line_boxes_pt: impl IntoIterator<Item = (f64, f64)>) -> bool {
    const SAME_LINE_PT: f64 = 1e-6;
    let mut line_boxes_pt = line_boxes_pt.into_iter();
    line_boxes_pt
        .next()
        .is_some_and(|(first_ascent_pt, first_descent_pt)| {
            line_boxes_pt.any(|(ascent_pt, descent_pt)| {
                (ascent_pt - first_ascent_pt).abs() > SAME_LINE_PT
                    || (descent_pt - first_descent_pt).abs() > SAME_LINE_PT
            })
        })
}

/// The box that holds both of two boxes on one baseline.
fn joined_line_box_pt(left: Option<(f64, f64)>, right: Option<(f64, f64)>) -> Option<(f64, f64)> {
    match (left, right) {
        (Some(left), Some(right)) => Some((left.0.max(right.0), left.1.max(right.1))),
        (left, right) => left.or(right),
    }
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
    let runs: Vec<Run> = hf_paragraph_layout_runs(paragraph);
    if hf_paragraph_mixes_line_boxes(paragraph) {
        let last_box_pt: Option<(f64, f64)> = open_line_run(paragraph, &paragraph.elements, None)
            .and_then(|run| run_line_box_pt(&run));
        runs_lines_with_boxes(&runs, available_pt, run_line_box_pt, last_box_pt)
    } else {
        runs_lines(&runs, available_pt)
    }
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
    runs_lines_with_boxes(runs, available_pt, |_| None, None)
}

/// [`runs_lines`], with the box of each line from those that `box_pt` gives its runs.
/// `last_box_pt` is that of the last line where nothing on it has a box.
fn runs_lines_with_boxes(
    runs: &[Run],
    available_pt: f64,
    box_pt: impl Fn(&Run) -> Option<(f64, f64)>,
    last_box_pt: Option<(f64, f64)>,
) -> Vec<RunLine> {
    let is_measurable: bool = available_pt > 0.0 && runs.iter().all(|run| !run.text.contains('\t'));
    let wrapped: Option<Vec<RunLine>> = is_measurable
        .then(|| {
            fill_lines(
                runs,
                available_pt,
                measured_advance_pt,
                &box_pt,
                last_box_pt,
            )
        })
        .flatten();
    wrapped.unwrap_or_else(|| {
        fill_lines(runs, f64::INFINITY, |_, _| Some(0.0), &box_pt, last_box_pt)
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
    pending_word_box_pt: Option<(f64, f64)>,
}

impl LineFiller {
    fn place(&mut self, width_pt: f64, picture_pt: f64, text_box_pt: Option<(f64, f64)>) {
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
            line.text_box_pt = joined_line_box_pt(line.text_box_pt, text_box_pt);
        }
    }

    fn end_word(&mut self) {
        let word_pt: f64 = std::mem::take(&mut self.pending_word_pt);
        let word_box_pt: Option<(f64, f64)> = self.pending_word_box_pt.take();
        self.place(word_pt, 0.0, word_box_pt);
    }

    /// `open_box_pt` is the box of the line where nothing on it has one ([`open_line_run`]).
    fn end_line(&mut self, holds_text: bool, open_box_pt: Option<(f64, f64)>) {
        self.end_word();
        for line in &mut self.lines[self.paragraph_line..] {
            line.holds_text = holds_text;
            line.text_box_pt = line.text_box_pt.or(open_box_pt);
        }
    }

    fn break_line(&mut self, holds_text: bool, break_box_pt: Option<(f64, f64)>) {
        self.end_line(holds_text, break_box_pt);
        self.paragraph_line = self.lines.len();
        self.lines.push(RunLine::default());
        self.line_width_pt = 0.0;
    }
}

fn fill_lines(
    runs: &[Run],
    available_pt: f64,
    advance_pt: impl Fn(&Run, &str) -> Option<f64>,
    box_pt: impl Fn(&Run) -> Option<(f64, f64)>,
    last_box_pt: Option<(f64, f64)>,
) -> Option<Vec<RunLine>> {
    let mut filler = LineFiller {
        available_pt,
        lines: vec![RunLine::default()],
        paragraph_line: 0,
        line_width_pt: 0.0,
        pending_word_pt: 0.0,
        pending_word_box_pt: None,
    };
    let mut holds_text: bool = false;
    for run in runs {
        if let Some(picture) = run_picture(run) {
            // A line may break on either side of a picture.
            filler.end_word();
            filler.place(picture.width, picture.height, None);
            continue;
        }
        holds_text |= text::run_equation(run).is_some();
        let run_box_pt: Option<(f64, f64)> = box_pt(run);
        // OOXML may split a word into runs even when its formatting is
        // unchanged. Only an actual space or hard break ends the word.
        for piece in run
            .text
            .split_inclusive(|c| c == ' ' || LINE_BREAKS.contains(&c))
        {
            let word: &str = piece.trim_end_matches(|c| c == ' ' || LINE_BREAKS.contains(&c));
            holds_text |= !word.trim().is_empty();
            if text_counts_in_line_height(word) {
                filler.pending_word_box_pt =
                    joined_line_box_pt(filler.pending_word_box_pt, run_box_pt);
            }
            filler.pending_word_pt += advance_pt(run, word)?;
            if piece.ends_with(' ') {
                filler.end_word();
                filler.line_width_pt += advance_pt(run, " ")?;
            } else if piece.ends_with(LINE_BREAKS) {
                filler.break_line(std::mem::take(&mut holds_text), run_box_pt);
            }
        }
    }
    filler.end_line(holds_text, last_box_pt);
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
    let (text_ascent_pt, text_descent_pt) = line
        .text_box_pt
        .or_else(|| hf_paragraph_natural_line_box_pt(paragraph))?;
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

/// A line of a header or footer paragraph in a story drawn as Word's line boxes. Lines that
/// only a lack of width separates count as one.
#[derive(Clone, Copy)]
pub(super) struct BoxedLine<'a> {
    pub(super) paragraph: &'a HeaderFooterParagraph,
    /// Whether the line holds more than pictures and spaces.
    holds_text: bool,
    /// The natural box of the text on the line, in points, where each run states its own
    /// ([`hf_paragraph_mixes_line_boxes`]).
    text_box_pt: Option<(f64, f64)>,
}

impl<'a> BoxedLine<'a> {
    /// The line of these elements, and of the break that ends it where one does.
    /// `mixes_boxes` is [`hf_paragraph_mixes_line_boxes`] of the paragraph.
    pub(super) fn new(
        paragraph: &'a HeaderFooterParagraph,
        mixes_boxes: bool,
        line: &[HFInline],
        line_break: Option<&HFInline>,
    ) -> Self {
        let text_box_pt: Option<(f64, f64)> = line
            .iter()
            .filter(|element| element.counts_in_line_height())
            .filter_map(hf_element_run)
            .map(|run| run_line_box_pt(&run))
            .fold(None, joined_line_box_pt)
            .or_else(|| run_line_box_pt(&open_line_run(paragraph, line, line_break)?))
            .filter(|_| mixes_boxes);
        Self {
            paragraph,
            holds_text: !hf_line_is_pictures_only(line),
            text_box_pt,
        }
    }

    /// The text edges, in points, of a strut that holds the line open. `None` where those
    /// set for the paragraph do.
    pub(super) fn strut_edges_pt(self) -> Option<(f64, f64)> {
        self.box_of_text_pt(self.text_box_pt?)
    }

    /// The text edges, in points, of an element of a paragraph whose runs state their own.
    /// Typst makes the box of a line from those on it. `None` where the edges set for the
    /// paragraph hold.
    pub(super) fn text_edges_pt(self, element: &HFInline) -> Option<(f64, f64)> {
        let (line_ascent_pt, _) = self.strut_edges_pt()?;
        if !element.counts_in_line_height() {
            return None;
        }
        let run_box_pt: (f64, f64) = run_line_box_pt(&hf_element_run(element)?)?;
        let (ascent_pt, descent_pt) = self.box_of_text_pt(run_box_pt)?;
        // The floor under an at-least line counts the deepest descent on it, so a run with
        // a smaller one reaches no higher than the line does.
        Some((ascent_pt.min(line_ascent_pt), descent_pt))
    }

    /// The box of a line of this paragraph with text of this natural box and no picture.
    fn box_of_text_pt(self, text_box_pt: (f64, f64)) -> Option<(f64, f64)> {
        let line = RunLine {
            picture_pt: 0.0,
            holds_text: true,
            text_box_pt: Some(text_box_pt),
        };
        hf_line_box_pt(self.paragraph, line)
    }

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
            text_box_pt: self.text_box_pt,
        };
        let Some((ascent_pt, descent_pt)) = hf_line_box_pt(self.paragraph, line) else {
            return text::write_inline_text_box(
                out,
                picture,
                InlineBoxSeat::default(),
                InlineBoxLine::default(),
                ctx,
            );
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
        text::write_inline_text_box(
            out,
            picture,
            InlineBoxSeat::default(),
            InlineBoxLine::default(),
            ctx,
        )?;
        out.push_str("]]");
        Ok(())
    }
}
