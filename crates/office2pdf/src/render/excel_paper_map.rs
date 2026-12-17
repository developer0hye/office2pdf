//! Excel's "Scale content for A4 or 8.5 x 11" paper sizes" (`MapPaperSize`),
//! applied to completed sheet pages.
//!
//! With the option on, which is the default in US English Office, Excel
//! printing to a Letter printer puts a sheet that declares A4 on Letter
//! paper. It keeps the A4 layout, page breaks included, and shrinks each
//! whole page onto the Letter sheet. Codegen marks such pages in their
//! background; this pass shrinks them once Typst has laid them out.
//!
//! The geometry is measured, not documented. Excel 365 on Windows exported
//! 467 public workbooks declaring A4 twice, once to a Letter and once to an A4
//! "Microsoft Print to PDF" printer. Fitting each Letter page's glyph origins
//! to the A4 page's over 225 sheets printed at their own scale gave a median
//! scale of 0.918-0.919 on both axes (106 of them round to 0.92, Excel's
//! whole-percent zoom). The shrunk page sits centred across its short side
//! (32.1pt in portrait, against 32.3pt for centring) and a quarter of the
//! spare length down its long side (4.6pt portrait, 4.0pt landscape, against
//! 4.35pt).
//!
//! TODO(fit to page): a sheet that fits itself to pages is laid out again on
//! Letter rather than shrunk; it is still shrunk here.

use typst::foundations::Value;
use typst::introspection::{MetadataElem, Tag};
use typst::layout::{Abs, FrameItem, Ratio, Size, Transform};
use typst_layout::Page;

/// Prefix of the metadata value codegen puts in a mapped sheet page's
/// background: `office2pdf-paper-map <width> <height>`, the paper in points.
pub(super) const PAPER_MAP_MARKER: &str = "office2pdf-paper-map";

/// Excel's zoom when it maps A4 onto Letter.
pub(super) const MAPPED_SCALE: f64 = 0.92;

/// The share of the spare length the page is moved down its long side.
const LONG_SIDE_SHARE: f64 = 0.25;

/// Shrink every page whose frame carries the marker onto the paper it names.
pub(super) fn map_marked_pages(pages: &mut [Page]) {
    for page in pages.iter_mut() {
        let Some((width, height)) = marked_paper(&page.frame) else {
            continue;
        };
        let source = page.frame.size();
        let transform = mapping_transform((source.x.to_pt(), source.y.to_pt()), (width, height));
        page.frame.transform(transform);
        page.frame
            .set_size(Size::new(Abs::pt(width), Abs::pt(height)));
    }
}

/// Where Excel puts a page of size `source` on paper of size `target`.
pub(super) fn mapping_transform(source: (f64, f64), target: (f64, f64)) -> Transform {
    let (w, h) = (source.0 * MAPPED_SCALE, source.1 * MAPPED_SCALE);
    let (spare_x, spare_y) = (target.0 - w, target.1 - h);
    let (dx, dy) = if target.0 <= target.1 {
        (spare_x / 2.0, spare_y * LONG_SIDE_SHARE)
    } else {
        (spare_x * LONG_SIDE_SHARE, spare_y / 2.0)
    };
    Transform::translate(Abs::pt(dx), Abs::pt(dy)).pre_concat(Transform::scale(
        Ratio::new(MAPPED_SCALE),
        Ratio::new(MAPPED_SCALE),
    ))
}

/// The paper a page's marker names, searching the page's own groups (the
/// background is one of them).
fn marked_paper(frame: &typst::layout::Frame) -> Option<(f64, f64)> {
    for (_, item) in frame.items() {
        match item {
            FrameItem::Tag(Tag::Start(content, _)) => {
                let Some(element) = content.to_packed::<MetadataElem>() else {
                    continue;
                };
                if let Value::Str(text) = &element.value
                    && let Some(rest) = text.as_str().strip_prefix(PAPER_MAP_MARKER)
                {
                    let mut parts = rest.split_whitespace().map(str::parse::<f64>);
                    if let (Some(Ok(w)), Some(Ok(h))) = (parts.next(), parts.next()) {
                        return Some((w, h));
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

/// The paper a sheet page of `size` maps onto, when the caller asked for
/// Excel's paper mapping: an A4 page (either orientation) on a Letter
/// application paper goes onto Letter in the same orientation.
pub(crate) fn mapped_paper(
    size: &crate::ir::PageSize,
    options: &crate::config::ConvertOptions,
) -> Option<(f64, f64)> {
    use crate::config::PaperSize;
    if !options.map_paper_size || options.paper_size.is_some() {
        return None;
    }
    if !matches!(options.default_paper_size, Some(PaperSize::Letter)) {
        return None;
    }
    let (short, long) = if size.width <= size.height {
        (size.width, size.height)
    } else {
        (size.height, size.width)
    };
    // Excel's A4 box is the whole-point 595 x 842 (issue #1730); the exact
    // millimetre conversion is accepted too.
    let is_a4 = (short - 595.0).abs() < 0.5 && (long - 842.0).abs() < 0.5;
    if !is_a4 {
        return None;
    }
    Some(if size.width <= size.height {
        (612.0, 792.0)
    } else {
        (792.0, 612.0)
    })
}

#[cfg(test)]
#[path = "excel_paper_map_tests.rs"]
mod tests;
