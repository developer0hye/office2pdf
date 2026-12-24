//! Leave out worksheet pages that print nothing (issue #2524).
//!
//! Excel prints every page of a sheet's printed range, blank ones included:
//! in the issue #2524 probe, Excel for Microsoft 365 on Windows printed a
//! value in `A1` and another in `XFD1` (Letter, default widths) on 1,821
//! pages, two of which carry ink, where LibreOffice 26.2 prints those two.
//! `ConvertOptions::skip_empty_pages` drops the blank ones. A page is blank
//! once laid out, so the decision is made on the compiled frames: a blank band
//! of rows inside a page-column only becomes a blank page where Typst breaks
//! the grid.
//!
//! Codegen marks the pages this pass may drop. With the option on, every
//! sheet page carries a [`SHEET_PAGE_LABEL`] marker in its foreground, and
//! its header and footer sit between [`MARGINAL_START_LABEL`] and
//! [`MARGINAL_END_LABEL`] markers. A marked page whose only text, shapes and
//! images are between the marginal markers is blank. Pages without the
//! marker (every page of a DOCX or PPTX, and every page with the option off)
//! are never dropped, nor is the first page when every page is blank.

use typst::introspection::Tag;
use typst::layout::{Abs, Frame, FrameItem};
use typst::visualize::Geometry;
use typst_layout::Page;

/// Label of the zero-size marker that opens a sheet header or footer.
pub(super) const MARGINAL_START_LABEL: &str = "o2p-sheet-marginal-start";
/// Label of the zero-size marker that closes a sheet header or footer.
pub(super) const MARGINAL_END_LABEL: &str = "o2p-sheet-marginal-end";
/// Label of the zero-size marker in every sheet page's foreground.
pub(super) const SHEET_PAGE_LABEL: &str = "o2p-sheet-page";
/// The markup of the sheet-page marker.
pub(super) const SHEET_PAGE_MARKUP: &str = "#metadata(none)<o2p-sheet-page>";
/// The markup of the opening marker.
pub(super) const MARGINAL_START_MARKUP: &str = "#metadata(none)<o2p-sheet-marginal-start>";
/// The markup of the closing marker.
pub(super) const MARGINAL_END_MARKUP: &str = "#metadata(none)<o2p-sheet-marginal-end>";

/// Drop every marked page that carries no ink outside its header and footer.
pub(super) fn drop_blank_sheet_pages(pages: &mut Vec<Page>) {
    let blank: Vec<bool> = pages
        .iter()
        .map(|page| is_blank_sheet_page(&page.frame))
        .collect();
    let blank_count: usize = blank.iter().filter(|is_blank| **is_blank).count();
    if blank_count == 0 {
        return;
    }
    // A PDF needs a page: keep the first one when nothing prints at all.
    let keep_first: bool = blank_count == pages.len();
    let mut index: usize = 0;
    pages.retain(|_| {
        let keep: bool = !blank[index] || (keep_first && index == 0);
        index += 1;
        keep
    });
    tracing::debug!(
        dropped = blank_count - usize::from(keep_first),
        "dropped blank sheet pages"
    );
}

/// Whether a page frame is a marked sheet page with nothing printed outside
/// its header and footer.
pub(super) fn is_blank_sheet_page(frame: &Frame) -> bool {
    let mut scan = InkScan::default();
    scan.visit(frame);
    scan.marked && !scan.inked
}

#[derive(Default)]
struct InkScan {
    /// How many header or footer spans the walk is inside.
    marginal_depth: usize,
    /// Whether the sheet-page marker was seen.
    marked: bool,
    /// Whether ink was found outside every header and footer.
    inked: bool,
}

impl InkScan {
    /// Walk the frame's items in paint order, which is the order Typst
    /// placed them in, so the markers bracket the header's and the footer's
    /// items whether or not their frames were inlined into the page.
    fn visit(&mut self, frame: &Frame) {
        for (_, item) in frame.items() {
            if self.inked {
                return;
            }
            match item {
                FrameItem::Group(group) => self.visit(&group.frame),
                FrameItem::Tag(Tag::Start(content, _)) => {
                    let Some(label) = content.label() else {
                        continue;
                    };
                    let label = label.resolve();
                    if label.as_str() == SHEET_PAGE_LABEL {
                        self.marked = true;
                    } else if label.as_str() == MARGINAL_START_LABEL {
                        self.marginal_depth += 1;
                    } else if label.as_str() == MARGINAL_END_LABEL {
                        self.marginal_depth = self.marginal_depth.saturating_sub(1);
                    }
                }
                _ if self.marginal_depth > 0 => {}
                FrameItem::Text(text) => {
                    if !text.text.trim().is_empty() {
                        self.inked = true;
                    }
                }
                FrameItem::Shape(shape, _) => {
                    let paints: bool = shape.fill.is_some() || shape.stroke.is_some();
                    let has_extent: bool = match &shape.geometry {
                        Geometry::Line(point) => point.x != Abs::zero() || point.y != Abs::zero(),
                        Geometry::Rect(size) => size.x != Abs::zero() || size.y != Abs::zero(),
                        Geometry::Curve(_) => true,
                    };
                    if paints && has_extent {
                        self.inked = true;
                    }
                }
                FrameItem::Image(..) => self.inked = true,
                FrameItem::Link(..) | FrameItem::Tag(_) => {}
            }
        }
    }
}

#[cfg(test)]
#[path = "sheet_blank_pages_tests.rs"]
mod tests;
