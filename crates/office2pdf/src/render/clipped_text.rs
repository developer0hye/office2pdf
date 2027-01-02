//! Omit wholly hidden runs from the searchable text of print tiles and
//! fixed-height Word text boxes (issues #1736 and #2964).
//!
//! Width pagination clips a chart that crosses a horizontal print tile to
//! each tile's window (issue #1598). The clip hides the runs outside it, but
//! the PDF still carries their glyphs under the clip, selectable and
//! searchable on a tile that does not show them. Excel's export writes each
//! tile only the chart text visible on it: on the public #982 workbook printed
//! unscaled, the first tile's category axis reads `Jan`…`Sep` and the second
//! tile's `Oct` `Nov` `Dec`, with no value-axis labels or legend entries on
//! the second.
//!
//! In Word a fixed text box can cut through the middle of a line. Keep the
//! whole run when any ink remains. Its clip still hides the rest of the ink.
//! Only the two labelled clips participate in this pass.

use typst::layout::{Abs, Frame, FrameItem, Point, Size, Transform};
use typst::text::TextItem;
use typst_layout::Page;

/// The label codegen gives the clip box of a chart printed on a page-column
/// window.
pub(super) const SHEET_CHART_WINDOW_LABEL: &str = "o2p-sheet-chart-window";

pub(super) const WORD_TEXT_BOX_LABEL: &str = "o2p-word-text-box";

#[derive(Clone, Copy)]
enum Window {
    Chart(Size),
    TextBox(Abs),
}

pub(super) fn drop_text_outside_windows(pages: &mut [Page]) {
    let mut dropped: usize = 0;
    for page in pages.iter_mut() {
        if contains_window(&page.frame) {
            dropped += drop_in_windows(&mut page.frame);
        }
    }
    if dropped > 0 {
        tracing::debug!(dropped, "removed text hidden by chart or text box clips");
    }
}

fn text_window(item: &FrameItem) -> Option<Window> {
    let FrameItem::Group(group) = item else {
        return None;
    };
    match group.label?.resolve().as_str() {
        SHEET_CHART_WINDOW_LABEL => Some(Window::Chart(group.frame.size())),
        WORD_TEXT_BOX_LABEL => Some(Window::TextBox(group.frame.size().y)),
        _ => None,
    }
}

/// Whether any window sits in `frame`, read before anything is copied: most
/// pages have none, and rebuilding their frames would cost a clone of every
/// item on them.
fn contains_window(frame: &Frame) -> bool {
    frame.items().any(|(_, item)| {
        text_window(item).is_some()
            || matches!(item, FrameItem::Group(group) if contains_window(&group.frame))
    })
}

/// Find each window under `frame` and drop the text it hides; returns the
/// number of runs dropped.
fn drop_in_windows(frame: &mut Frame) -> usize {
    let mut items: Vec<(Point, FrameItem)> = frame.items().cloned().collect();
    let mut dropped: usize = 0;
    for (_, item) in items.iter_mut() {
        let window = text_window(item);
        let FrameItem::Group(group) = item else {
            continue;
        };
        // Apply each inner clip in its own coordinates. The enclosing clip
        // can still hide runs that survived inside the child.
        if contains_window(&group.frame) {
            dropped += drop_in_windows(&mut group.frame);
        }
        if let Some(window) = window {
            dropped += drop_outside(&mut group.frame, Transform::identity(), window);
        }
    }
    if dropped > 0 {
        frame.clear();
        frame.push_multiple(items);
    }
    dropped
}

/// Map each run into the clip's coordinates. Drop ink outside the chart
/// rectangle or wholly below a Word text box's bottom inset.
///
/// Transforms are accumulated in full because a fitted sheet scales the
/// chart inside the window (issue #1069).
fn drop_outside(frame: &mut Frame, transform: Transform, window: Window) -> usize {
    let mut items: Vec<(Point, FrameItem)> = frame.items().cloned().collect();
    let mut dropped: usize = 0;
    items.retain_mut(|(position, item)| {
        let at: Transform = transform.pre_concat(Transform::translate(position.x, position.y));
        match item {
            FrameItem::Group(group) => {
                dropped += drop_outside(&mut group.frame, at.pre_concat(group.transform), window);
                true
            }
            FrameItem::Text(text) if !inked_inside(text, at, window) => {
                dropped += 1;
                false
            }
            _ => true,
        }
    });
    if dropped > 0 {
        frame.clear();
        frame.push_multiple(items);
    }
    dropped
}

/// Chart ink must overlap the tile on both axes. Word text needs only
/// some ink above the cut. Measure spaces by their advance on the baseline.
fn inked_inside(text: &TextItem, transform: Transform, window: Window) -> bool {
    let ink = text.bbox();
    let (min, max): (Point, Point) = if ink.min.x.to_pt().is_finite() {
        (ink.min, ink.max)
    } else {
        (Point::zero(), Point::with_x(text.width()))
    };
    let corners: [Point; 4] = [min, Point::new(max.x, min.y), Point::new(min.x, max.y), max]
        .map(|corner| corner.transform(transform));
    let span = |axis: fn(Point) -> f64| {
        corners
            .iter()
            .fold((f64::INFINITY, f64::NEG_INFINITY), |(low, high), corner| {
                (low.min(axis(*corner)), high.max(axis(*corner)))
            })
    };
    let (top, bottom) = span(|point| point.y.to_pt());
    match window {
        Window::Chart(size) => {
            let (left, right) = span(|point| point.x.to_pt());
            right > 0.0 && left < size.x.to_pt() && bottom >= 0.0 && top <= size.y.to_pt()
        }
        Window::TextBox(height) => top < height.to_pt(),
    }
}
