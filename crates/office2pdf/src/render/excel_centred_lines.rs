//! The whole-point seats of a centred cell's lines, applied to the completed
//! sheet frames (issue #1738).
//!
//! Excel for Mac centres the lines of a wrapped cell as one block. The widest
//! line starts on the whole sheet point a single line of its width would, and
//! each narrower line starts half of what it lacks further right, rounded up:
//!
//! ```text
//! block = floor((column - widest + 1) / 2)
//! line  = block + ceil((widest - width) / 2)
//! ```
//!
//! A width is the sum of the line's glyph advances, each rounded to a whole
//! sheet point, without the spaces the line ends in. The rule was measured in
//! Excel for Mac 16.118 on lines ended by line feeds and on lines Excel broke
//! itself between words, after hyphens, within words and between Hangul
//! syllables, in Arial 10 and 12, Cambria 10 and Malgun Gothic 10, at full size
//! and at 78%.
//!
//! Typst centres every line on its own and on fractional points. Codegen can
//! foresee the seat of a cell that holds one line and moves that cell itself
//! (`centered_sheet_line_start_shift_pt`). Line breaks in other cells are
//! known only after layout. Codegen marks eligible left-to-right blocks for
//! this pass. Mixed-direction lines keep their relative run positions (#3206).

use typst::foundations::Label;
use typst::layout::{Abs, Em, Frame, FrameItem, GroupItem, Point};
use typst::text::TextItem;

/// The label codegen gives the block of a centred cell's lines, with the
/// printed width of its column, gridline to gridline, appended in points.
pub(super) const CENTRED_LINES_LABEL_PREFIX: &str = "o2p-excel-centred-";

/// Positions closer together than this are the same point.
const EPSILON_PT: f64 = 1e-3;

/// One text run as Typst placed it, from the left edge of the marked block.
struct Run {
    left_pt: f64,
    right_pt: f64,
    glyphs: Vec<Glyph>,
}

/// A glyph's advance on Excel's grid, in whole sheet points.
#[derive(Clone, Copy)]
struct Glyph {
    advance_sheet_pt: f64,
    is_space: bool,
}

/// Where a run goes: how far to the right, and the printed advance of each
/// glyph up to the spaces that end its line.
struct Seat {
    shift_pt: f64,
    advances_pt: Vec<f64>,
}

/// Seat the lines of `block` where Excel starts them, if codegen marked it as a
/// centred cell's. `scale` is the print scale of the sheet.
///
/// A block with a line wider than its column stays as Typst set it: Excel breaks
/// such a word, Typst does not.
pub(super) fn seat_centred_lines(block: &mut GroupItem, scale: f64) {
    let Some(column_pt) = block.label.and_then(marked_column_pt) else {
        return;
    };
    // The block fills the cell between two equal insets.
    let inset_sheet_pt: f64 = (column_pt - block.frame.width().to_pt()) / 2.0 / scale;
    let mut runs: Vec<Run> = Vec::new();
    if collect_runs(&block.frame, 0.0, scale, &mut runs).is_none() {
        return;
    }
    let lines: Vec<&[Run]> = runs
        // Every line crosses the middle of the block, so the next one starts
        // left of where this one ends.
        .chunk_by(|run, next| next.left_pt >= run.right_pt - EPSILON_PT)
        .collect();
    let widths: Vec<f64> = lines.iter().map(|line| line_width_sheet_pt(line)).collect();
    let widest: f64 = widths.iter().copied().fold(0.0, f64::max);
    let column_sheet_pt: f64 = column_pt / scale;
    if widest > column_sheet_pt + EPSILON_PT {
        return;
    }
    let block_start: f64 = ((column_sheet_pt - widest + 1.0) / 2.0 + EPSILON_PT).floor();

    let mut seats: Vec<Seat> = Vec::with_capacity(runs.len());
    for (line, width) in lines.iter().zip(&widths) {
        let mut pen: f64 = block_start + ((widest - width) / 2.0).ceil();
        let line_end: f64 = pen + width;
        for run in *line {
            let mut advances_pt: Vec<f64> = Vec::with_capacity(run.glyphs.len());
            let left_pt: f64 = (pen - inset_sheet_pt) * scale;
            for glyph in &run.glyphs {
                if pen >= line_end {
                    break;
                }
                pen += glyph.advance_sheet_pt;
                advances_pt.push(glyph.advance_sheet_pt * scale);
            }
            seats.push(Seat {
                shift_pt: left_pt - run.left_pt,
                advances_pt,
            });
        }
    }
    move_runs(&mut block.frame, &mut seats.into_iter(), &mut 0.0);
}

fn marked_column_pt(label: Label) -> Option<f64> {
    label
        .resolve()
        .strip_prefix(CENTRED_LINES_LABEL_PREFIX)?
        .parse()
        .ok()
}

/// The width Excel centres a line by.
fn line_width_sheet_pt(line: &[Run]) -> f64 {
    line.iter()
        .rev()
        .flat_map(|run| run.glyphs.iter().rev())
        .skip_while(|glyph| glyph.is_space)
        .map(|glyph| glyph.advance_sheet_pt)
        .sum()
}

/// Collect the text runs of `frame` in logical order. Codegen only marks blocks
/// where runs on each line progress from left to right. Return `None` when the
/// block holds something that has no place on the grid.
fn collect_runs(frame: &Frame, left_pt: f64, scale: f64, runs: &mut Vec<Run>) -> Option<()> {
    for (position, item) in frame.items() {
        let item_left_pt: f64 = left_pt + position.x.to_pt();
        match item {
            FrameItem::Group(group) => {
                if !group.transform.is_identity() {
                    return None;
                }
                collect_runs(&group.frame, item_left_pt, scale, runs)?;
            }
            FrameItem::Text(text) => runs.push(Run {
                left_pt: item_left_pt,
                right_pt: item_left_pt + text.width().to_pt(),
                glyphs: sheet_glyphs(text, scale)?,
            }),
            _ => {}
        }
    }
    Some(())
}

fn sheet_glyphs(text: &TextItem, scale: f64) -> Option<Vec<Glyph>> {
    text.glyphs
        .iter()
        .map(|glyph| {
            if glyph.y_advance != Em::zero() {
                return None;
            }
            let natural_pt: f64 = text.font.x_advance(glyph.id)?.at(text.size).to_pt();
            Some(Glyph {
                advance_sheet_pt: (natural_pt / scale).round(),
                is_space: &text.text[glyph.range()] == " ",
            })
        })
        .collect()
}

/// Move every run to its seat, and the lines drawn under or through it with it:
/// Typst pushes those after their run. `shift_pt` is the last run's.
fn move_runs(frame: &mut Frame, seats: &mut impl Iterator<Item = Seat>, shift_pt: &mut f64) {
    let mut items: Vec<(Point, FrameItem)> = frame.items().cloned().collect();
    for (position, item) in &mut items {
        match item {
            FrameItem::Group(group) => {
                move_runs(&mut group.frame, seats, shift_pt);
                continue;
            }
            FrameItem::Text(text) => {
                let Some(seat) = seats.next() else {
                    continue;
                };
                *shift_pt = seat.shift_pt;
                let size: Abs = text.size;
                for (glyph, advance_pt) in text.glyphs.iter_mut().zip(seat.advances_pt) {
                    glyph.x_advance = Em::from_abs(Abs::pt(advance_pt), size);
                    // Half of a kern pair, or the blank half of a full-width
                    // bracket that Typst trims at the start of a line. Excel
                    // keeps both. A mark has no advance and keeps its place.
                    if advance_pt > 0.0 {
                        glyph.x_offset = Em::zero();
                    }
                }
            }
            FrameItem::Tag(_) => continue,
            _ => {}
        }
        position.x += Abs::pt(*shift_pt);
    }
    frame.clear();
    frame.push_multiple(items);
}

// The tests read a completed frame through `pdf.rs`'s compile helpers, which
// are themselves native-only.
#[cfg(all(test, not(target_arch = "wasm32")))]
#[path = "excel_centred_lines_tests.rs"]
mod tests;
