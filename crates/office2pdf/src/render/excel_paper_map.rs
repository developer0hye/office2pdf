//! Excel's "Scale content for A4 or 8.5 x 11" paper sizes" (`MapPaperSize`),
//! applied to completed sheet pages.
//!
//! With the option on, which is the default in US English Office, Excel
//! printing to a Letter printer puts a sheet that declares A4 on Letter
//! paper. It keeps the A4 layout, page breaks included, and shrinks what
//! lies between the margins onto the Letter page. The XLSX parser decides
//! which pages map (`SheetPage::paper_map`); codegen works out where they go
//! ([`mapping`]) and marks them in their background, and this pass shrinks
//! them once Typst has laid them out.
//!
//! The geometry is measured, not documented: native exports from Excel for
//! Microsoft 365 on Windows of one-factor fixtures, each sheet printed once
//! on A4 (mapped onto Letter) and once on A4 Small, the same size but left
//! alone (issue #2515).
//!
//! - The margins keep their size. Along the long side the shrunk area starts
//!   at its margin (the top in portrait, the left in landscape); across the
//!   short side it is centred between the margins, unequal ones included.
//! - The scale is a whole percentage that falls as the margins along the
//!   long side grow; the parser works it out (`PaperMap::scale`).
//! - The header and footer shrink with the page but stay at their own
//!   margins from the paper's edges ([`MarginalShift`]).

use typst::foundations::Value;
use typst::introspection::{MetadataElem, Tag};
use typst::layout::{Abs, FrameItem, Ratio, Size, Transform};
use typst_layout::Page;

use crate::ir::Margins;

/// Prefix of the metadata value codegen puts in a mapped sheet page's
/// background: `office2pdf-paper-map <width> <height> <scale> <dx> <dy>`,
/// the paper in points and where the page goes on it ([`Mapping`]).
pub(super) const PAPER_MAP_MARKER: &str = "office2pdf-paper-map";

/// How Excel puts a mapped page on its paper: a point of the page at `(x,
/// y)` lands at `(dx + scale * x, dy + scale * y)`.
#[derive(Debug, Clone, Copy, PartialEq)]
pub(super) struct Mapping {
    pub(super) scale: f64,
    pub(super) dx: f64,
    pub(super) dy: f64,
}

impl Mapping {
    fn transform(self) -> Transform {
        Transform::translate(Abs::pt(self.dx), Abs::pt(self.dy)).pre_concat(Transform::scale(
            Ratio::new(self.scale),
            Ratio::new(self.scale),
        ))
    }
}

/// Where Excel puts a page of `source` size with `margins` on `target` paper
/// at `scale` (`PaperMap::scale`, which the parser works out).
pub(super) fn mapping(
    source: (f64, f64),
    target: (f64, f64),
    margins: &Margins,
    scale: f64,
) -> Mapping {
    if target.0 <= target.1 {
        Mapping {
            scale,
            dx: centred_start(source.0, target.0, margins.left, margins.right, scale),
            dy: margins.top * (1.0 - scale),
        }
    } else {
        Mapping {
            scale,
            dx: margins.left * (1.0 - scale),
            dy: centred_start(source.1, target.1, margins.top, margins.bottom, scale),
        }
    }
}

/// The offset that centres the shrunk printable length of a `source` side
/// between the same margins on a `target` side.
fn centred_start(source: f64, target: f64, start: f64, end: f64, scale: f64) -> f64 {
    let spare = (target - start - end) - scale * (source - start - end);
    start + spare / 2.0 - scale * start
}

/// Shrink every page whose frame carries the marker onto the paper it names.
pub(super) fn map_marked_pages(pages: &mut [Page]) {
    for page in pages.iter_mut() {
        let Some(((width, height), mapping)) = marked_paper(&page.frame) else {
            continue;
        };
        page.frame.transform(mapping.transform());
        page.frame
            .set_size(Size::new(Abs::pt(width), Abs::pt(height)));
    }
}

/// How codegen moves a mapped page's header and footer so that, once the
/// page is shrunk, they land where Excel prints them. In the page's own
/// (unshrunk) points.
///
/// Excel shrinks their text with the page but does not move them with it:
/// the header hangs from the paper's top edge and the footer stands on its
/// bottom edge at their own margins, and the right section keeps its right
/// margin from the paper's right edge. Only the left section moves with the
/// page. This held for Arial at 6, 10 and 20pt, Times New Roman, Calibri,
/// header margins of 0.1 to 1in and both orientations (issue #2515).
#[derive(Debug, Clone, Copy, PartialEq)]
pub(super) struct MarginalShift {
    /// Added to the header's and footer's width: the right edge moves by
    /// this, the centre by half of it, the left edge not at all.
    pub(super) extra_width: f64,
    /// Down the page for the header.
    pub(super) header_dy: f64,
    /// Down the page for the footer.
    pub(super) footer_dy: f64,
}

/// The [`MarginalShift`] for a page of `source` size put on `target` paper
/// by `mapping`, with the page's right margin and header and footer margins.
pub(super) fn marginal_shift(
    mapping: Mapping,
    source: (f64, f64),
    target: (f64, f64),
    right_margin: f64,
    header_margin: f64,
    footer_margin: f64,
) -> MarginalShift {
    let Mapping { scale: s, dx, dy } = mapping;
    // Each solves `d + s * (x + shift) = anchor + s * (x - own anchor)`: the
    // shrunk page puts `x + shift` where Excel shrinks about the anchor.
    MarginalShift {
        extra_width: ((target.0 - right_margin) - s * (source.0 - right_margin) - dx) / s,
        header_dy: (header_margin * (1.0 - s) - dy) / s,
        footer_dy: ((target.1 - footer_margin) - s * (source.1 - footer_margin) - dy) / s,
    }
}

/// The paper and mapping a page's marker names, searching the page's own
/// groups (the background is one of them).
fn marked_paper(frame: &typst::layout::Frame) -> Option<((f64, f64), Mapping)> {
    for (_, item) in frame.items() {
        match item {
            FrameItem::Tag(Tag::Start(content, _)) => {
                let Some(element) = content.to_packed::<MetadataElem>() else {
                    continue;
                };
                if let Value::Str(text) = &element.value
                    && let Some(rest) = text.as_str().strip_prefix(PAPER_MAP_MARKER)
                {
                    let parts: Vec<f64> = rest
                        .split_whitespace()
                        .filter_map(|part| part.parse::<f64>().ok())
                        .collect();
                    if let [width, height, scale, dx, dy] = parts[..] {
                        return Some(((width, height), Mapping { scale, dx, dy }));
                    }
                }
            }
            FrameItem::Group(group) => {
                if let Some(found) = marked_paper(&group.frame) {
                    return Some(found);
                }
            }
            _ => {}
        }
    }
    None
}

#[cfg(test)]
#[path = "excel_paper_map_tests.rs"]
mod tests;
