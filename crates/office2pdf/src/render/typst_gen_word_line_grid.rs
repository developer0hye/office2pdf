//! The lines of a Word section with a line grid, a `w:docGrid` of the type `lines`,
//! `linesAndChars` or `snapToChars`.
//!
//! Word 16.118.1 for Mac, with grid lines 15.6 and 18pt apart (issue #2972), rounds the
//! natural height of a line, whatever its script, up to whole grid lines. A spacing
//! multiple makes the line at least that many grid lines high. The text stands in the
//! middle of that height, and what `atLeast` adds to it goes above. An exact height
//! ignores the grid, and so does an `atLeast` of 0. The PDFs that Word for Windows made of
//! public documents have the same steps.
//!
//! Which stories and paragraphs follow the grid is decided by the caller's pitch and by
//! `w:snapToGrid`: headers, footers and, without `w:adjustLineHeightInTable`, cells do not.
//!
//! TODO(notes on the grid): in Word footnotes follow the grid too. Their lines do not come
//! here; they keep the height that Typst gives them.
//!
//! TODO(last line of a page): in Word a line stays on the page if its natural height fits
//! there. The rest of its grid lines may reach past the bottom of the text; here the line
//! moves to the next page.

use super::*;
use crate::render::font_subst::{
    TextScript, normalized_lookup_key, text_script, typographic_family,
};

/// How far a line may reach past a grid line, as a share of the pitch, without taking
/// one more.
const PASSED_GRID_LINE_TOLERANCE: f64 = 1e-6;

/// How far the heights of two lines may differ and still count as the same.
const SAME_HEIGHT_TOLERANCE_PT: f64 = 0.01;

/// What a line takes above and below its baseline off the grid.
#[derive(Clone, Copy)]
struct NaturalLine {
    ascent_pt: f64,
    descent_pt: f64,
}

impl NaturalLine {
    /// The line of `runs`, which share a face and a size.
    fn of_face(runs: &[Run], style: &ParagraphStyle) -> Option<Self> {
        let family: &str = word_paragraph_metric_family(runs, style)?;
        let office_face_em: Option<(f64, f64)> = office_east_asian_face_em(family);
        let is_east_asian: bool = office_face_em.is_some()
            || line_takes_east_asian_metrics(runs)
            || text_script(family) != TextScript::Latin;
        let (ascender_em, descender_em) = match office_face_em {
            Some(face_em) => face_em,
            None => {
                let (ascender_em, descender_em, _) = word_line_metrics_em(family, is_east_asian)?;
                (ascender_em, descender_em)
            }
        };
        let metric_em: f64 = ascender_em + descender_em;
        let font_size_pt: f64 = paragraph_font_size_pt(runs);
        if metric_em <= 0.0 || font_size_pt <= 0.0 {
            return None;
        }
        let half_excess_em: f64 = if is_east_asian {
            EAST_ASIAN_ASCENT_EXCESS * metric_em
        } else {
            0.0
        };
        Some(Self {
            ascent_pt: (ascender_em + half_excess_em) * font_size_pt,
            descent_pt: (descender_em + half_excess_em) * font_size_pt,
        })
    }

    fn of_run(run: &Run, style: &ParagraphStyle) -> Option<Self> {
        let line: Self = Self::of_face(std::slice::from_ref(run), style)?;
        let raise_pt: f64 = line_raise_pt(run);
        Some(Self {
            ascent_pt: (line.ascent_pt + raise_pt).max(0.0),
            descent_pt: (line.descent_pt - raise_pt).max(0.0),
        })
    }

    /// The line that holds all of `runs`, without those whose face has no known metrics.
    fn of_runs(runs: &[Run], style: &ParagraphStyle) -> Option<Self> {
        if !runs.iter().any(sets_line_height) {
            return Self::of_face(runs, style);
        }
        runs.iter()
            .filter(|run| sets_line_height(run))
            .filter_map(|run| Self::of_run(run, style))
            .reduce(Self::joined)
    }

    fn joined(self, other: Self) -> Self {
        Self {
            ascent_pt: self.ascent_pt.max(other.ascent_pt),
            descent_pt: self.descent_pt.max(other.descent_pt),
        }
    }

    /// What the line takes above and below its baseline on a grid of `pitch_pt`.
    fn on_grid_pt(self, spacing: Option<LineSpacing>, pitch_pt: f64) -> (f64, f64) {
        let natural_pt: f64 = self.ascent_pt + self.descent_pt;
        let grid_lines: f64 = (natural_pt / pitch_pt - PASSED_GRID_LINE_TOLERANCE)
            .ceil()
            .max(1.0);
        let snapped_pt: f64 = grid_lines * pitch_pt;
        let (height_pt, least_extra_pt) = match spacing {
            Some(LineSpacing::Proportional(factor)) => (snapped_pt.max(factor * pitch_pt), 0.0),
            Some(LineSpacing::AtLeast(least_pt)) => (snapped_pt, (least_pt - snapped_pt).max(0.0)),
            Some(LineSpacing::Exact(_)) | None => (snapped_pt, 0.0),
        };
        let half_extra_pt: f64 = (height_pt - natural_pt) / 2.0;
        (
            self.ascent_pt + half_extra_pt + least_extra_pt,
            self.descent_pt + half_extra_pt,
        )
    }
}

/// The `hhea` ascent and descent, in em, of an East Asian face of Office or Windows, read
/// from the fonts of Word 16.118.1 for Mac.
///
/// The lines take them whether or not this host has the face. A substitute such as Noto
/// Sans CJK is 1.45em high, and a line of 10.5pt would be two grid lines high where Word
/// needs one.
///
/// TODO(lines off the grid): [`line_takes_east_asian_metrics`] knows fewer of these faces
/// by name, so Latin letters in Yu Mincho or SimHei take a Latin line there.
fn office_east_asian_face_em(family: &str) -> Option<(f64, f64)> {
    let units = |ascender: f64, descender: f64, units_per_em: f64| {
        Some((ascender / units_per_em, descender / units_per_em))
    };
    match normalized_lookup_key(typographic_family(family)).as_str() {
        "simsun" | "nsimsun" | "新宋体" | "simhei" | "黑体" | "kaiti" | "楷体" | "fangsong"
        | "仿宋" | "ms gothic" | "ms pgothic" | "ms ui gothic" | "ms mincho" | "ms pmincho" => {
            units(220.0, 36.0, 256.0)
        }
        "gulim" | "dotum" | "batang" | "gungsuh" => units(879.0, 145.0, 1024.0),
        "mingliu" | "細明體" | "pmingliu" | "新細明體" => units(820.0, 204.0, 1024.0),
        "dengxian" | "等线" => units(1659.0, 475.0, 2048.0),
        "yu gothic" | "yu mincho" => units(1802.0, 455.0, 2048.0),
        "microsoft yahei" => units(2167.0, 536.0, 2048.0),
        "microsoft jhenghei" | "微軟正黑體" => units(2203.0, 521.0, 2048.0),
        "malgun gothic" => units(2229.0, 495.0, 2048.0),
        "meiryo" => units(2171.0, 901.0, 2048.0),
        _ => None,
    }
}

/// The pitch that the lines of a paragraph in `style` follow, if they follow one.
fn followed_pitch_pt(style: &ParagraphStyle, line_grid_pitch: Option<f64>) -> Option<f64> {
    let leaves_grid: bool = match style.line_spacing {
        Some(LineSpacing::Exact(points)) => points > 0.0,
        Some(LineSpacing::AtLeast(points)) => points <= 0.0,
        Some(LineSpacing::Proportional(_)) | None => false,
    };
    line_grid_pitch.filter(|pitch_pt| {
        *pitch_pt > 0.0
            && !leaves_grid
            && style.snap_to_grid != Some(false)
            && style.line_box.is_none()
    })
}

fn sets_line_height(run: &Run) -> bool {
    run.footnote.is_none() && !run.text.is_empty() && run.style.line_box.is_none()
}

/// What each line of a paragraph takes above and below its baseline on the grid, as high
/// as a line that holds all of `runs`. `None` where the paragraph follows no grid or the
/// metrics of its faces are unknown.
pub(in super::super) fn word_grid_line_box_pt(
    runs: &[Run],
    style: &ParagraphStyle,
    line_grid_pitch: Option<f64>,
) -> Option<(f64, f64)> {
    let pitch_pt: f64 = followed_pitch_pt(style, line_grid_pitch)?;
    Some(NaturalLine::of_runs(runs, style)?.on_grid_pt(style.line_spacing, pitch_pt))
}

/// `runs` with the line that each takes on the grid, where they need not all take the line
/// of [`word_grid_line_box_pt`].
///
/// The runs between two hard breaks whose lines are equally high get the same edges. With
/// edges of its own, a run would add its room above to another's room below, and the line
/// would be higher than its grid lines.
///
/// TODO(lines that wrap): where the runs between two hard breaks fill several lines, a line
/// with only the smaller letters stands as low as one with the larger ones of the same
/// height, up to about a point too low. Where two runs need one grid line each and two
/// together, all these lines take two.
pub(in super::super) fn runs_on_word_grid_lines(
    runs: &[Run],
    style: &ParagraphStyle,
    line_grid_pitch: Option<f64>,
) -> Option<Vec<Run>> {
    let pitch_pt: f64 = followed_pitch_pt(style, line_grid_pitch)?;
    let paragraph_edges_pt: (f64, f64) =
        word_grid_line_box_pt(runs, style, Some(pitch_pt)).filter(|_| runs.len() > 1)?;
    let mut takes_other_edges: bool = false;
    let mut runs: Vec<Run> = runs.to_vec();
    for between_breaks in runs.chunk_by_mut(|run, next| !separated_by_hard_break(run, next)) {
        let mut lines: Vec<(f64, NaturalLine, Vec<usize>)> = Vec::new();
        for (index, run) in between_breaks.iter().enumerate() {
            let natural: Option<NaturalLine> = sets_line_height(run)
                .then(|| NaturalLine::of_run(run, style))
                .flatten();
            let Some(natural) = natural else { continue };
            let height_pt: f64 = height_pt(natural.on_grid_pt(style.line_spacing, pitch_pt));
            match lines
                .iter_mut()
                .find(|(other_pt, ..)| same_height(*other_pt, height_pt))
            {
                Some((_, line, members)) => {
                    *line = line.joined(natural);
                    members.push(index);
                }
                None => lines.push((height_pt, natural, vec![index])),
            }
        }
        lines.sort_by(|(a_pt, ..), (b_pt, ..)| a_pt.total_cmp(b_pt));
        let mut lower_lines: Option<NaturalLine> = None;
        for (line_pt, line, members) in lines {
            // The text of the lower lines may stand on this one and reach below raised text.
            let joined: NaturalLine = lower_lines.map_or(line, |lower| lower.joined(line));
            lower_lines = Some(joined);
            let joined_edges_pt: (f64, f64) = joined.on_grid_pt(style.line_spacing, pitch_pt);
            let edges_pt: (f64, f64) = if same_height(height_pt(joined_edges_pt), line_pt) {
                joined_edges_pt
            } else {
                line.on_grid_pt(style.line_spacing, pitch_pt)
            };
            takes_other_edges |= !same_height(edges_pt.0, paragraph_edges_pt.0)
                || !same_height(edges_pt.1, paragraph_edges_pt.1);
            for index in members {
                set_line_edges(&mut between_breaks[index], edges_pt);
            }
        }
    }
    takes_other_edges.then_some(runs)
}

/// How the lines without letters stand on the grid: one with a picture is as many grid lines
/// high as the picture and the text below its baseline need, and stands in their middle. One
/// of nothing but spaces is as high as the mark or the break that ends it needs (Word
/// 16.118.1).
///
/// TODO(low text): where the text beside a picture needs more room below the baseline than
/// is left there, the line is up to a few points higher than its grid lines.
#[derive(Clone, Copy)]
pub(in super::super) struct GridPictureLine {
    pitch_pt: f64,
    spacing: Option<LineSpacing>,
    text: Option<NaturalLine>,
    has_pictures: bool,
}

impl GridPictureLine {
    /// The lines of the paragraph that holds `runs`, if it follows the grid.
    pub(in super::super) fn of(
        runs: &[Run],
        style: &ParagraphStyle,
        line_grid_pitch: Option<f64>,
    ) -> Option<Self> {
        let pitch_pt: f64 = followed_pitch_pt(style, line_grid_pitch)?;
        let text: Option<NaturalLine> = runs
            .iter()
            .any(sets_line_height)
            .then(|| NaturalLine::of_runs(runs, style))
            .flatten();
        Some(Self {
            pitch_pt,
            spacing: style.line_spacing,
            text,
            has_pictures: runs.iter().any(|run| {
                run.inline_box
                    .as_ref()
                    .is_some_and(|inline_box| !inline_box.is_paragraph_mark())
            }),
        })
    }

    /// What `mark` holds free above and below the baseline of its line of spaces. It is
    /// `None` in a paragraph with a picture or another inline box, as a picture sets the
    /// height of its line there.
    ///
    /// TODO(spaces between pictures): a line of spaces in such a paragraph has no height.
    pub(in super::super) fn mark_edges_pt(self, mark: &Run) -> Option<(f64, f64)> {
        if self.has_pictures {
            return None;
        }
        let natural = NaturalLine::of_face(std::slice::from_ref(mark), &ParagraphStyle::default())?;
        Some(natural.on_grid_pt(self.spacing, self.pitch_pt))
    }

    /// What the line of a picture that reaches `top_pt` above the baseline takes above and
    /// below it.
    pub(in super::super) fn edges_pt(self, top_pt: f64) -> (f64, f64) {
        let picture = NaturalLine {
            ascent_pt: top_pt,
            descent_pt: 0.0,
        };
        self.text
            .map_or(picture, |text| text.joined(picture))
            .on_grid_pt(self.spacing, self.pitch_pt)
    }
}

fn separated_by_hard_break(run: &Run, next: &Run) -> bool {
    run.text.ends_with('\n') || next.text.starts_with('\n')
}

fn height_pt((top_pt, bottom_pt): (f64, f64)) -> f64 {
    top_pt + bottom_pt
}

fn same_height(first_pt: f64, second_pt: f64) -> bool {
    (first_pt - second_pt).abs() < SAME_HEIGHT_TOLERANCE_PT
}

fn set_line_edges(run: &mut Run, (top_pt, bottom_pt): (f64, f64)) {
    let font_size_pt: f64 = paragraph_font_size_pt(std::slice::from_ref(run));
    run.style.line_box = Some(LineBox {
        ascent_em: top_pt / font_size_pt,
        descent_em: bottom_pt / font_size_pt,
    });
}

/// `list` with the lines of its items on the grid, and the lowest of them, where its lines
/// differ; else the edges of the first item serve them all. An item that leaves the grid
/// keeps its own line.
pub(in super::super) fn list_on_word_grid_lines(
    list: &List,
    line_grid_pitch: Option<f64>,
) -> Option<(List, (f64, f64))> {
    let paragraphs = || list.items.iter().flat_map(|item| &item.content);
    if !paragraphs().any(|paragraph| followed_pitch_pt(&paragraph.style, line_grid_pitch).is_some())
    {
        return None;
    }
    let edges_pt: Vec<Option<(f64, f64)>> = paragraphs()
        .map(|paragraph| {
            word_grid_line_box_pt(&paragraph.runs, &paragraph.style, line_grid_pitch)
                .or_else(|| line_box_off_grid_pt(&paragraph.runs, &paragraph.style))
        })
        .collect();
    let lowest_pt: (f64, f64) = edges_pt
        .iter()
        .flatten()
        .copied()
        .min_by(|a, b| height_pt(*a).total_cmp(&height_pt(*b)))?;
    let mixes_runs: bool = paragraphs().any(|paragraph| {
        runs_on_word_grid_lines(&paragraph.runs, &paragraph.style, line_grid_pitch).is_some()
    });
    if !mixes_runs
        && edges_pt
            .iter()
            .flatten()
            .all(|edges_pt| same_height(height_pt(*edges_pt), height_pt(lowest_pt)))
    {
        return None;
    }
    let mut list: List = list.clone();
    for (paragraph, edges_pt) in list
        .items
        .iter_mut()
        .flat_map(|item| &mut item.content)
        .zip(edges_pt)
    {
        match (
            runs_on_word_grid_lines(&paragraph.runs, &paragraph.style, line_grid_pitch),
            edges_pt,
        ) {
            (Some(runs), _) => paragraph.runs = runs,
            (None, Some(edges_pt)) => paragraph
                .runs
                .iter_mut()
                .for_each(|run| set_line_edges(run, edges_pt)),
            (None, None) => {}
        }
    }
    Some((list, lowest_pt))
}

fn line_box_off_grid_pt(runs: &[Run], style: &ParagraphStyle) -> Option<(f64, f64)> {
    let (top_em, bottom_em) = word_line_box_em(runs, style, None)?;
    let font_size_pt: f64 = paragraph_font_size_pt(runs);
    Some((top_em * font_size_pt, bottom_em * font_size_pt))
}
