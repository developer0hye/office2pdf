//! The data bars of a sheet's cells.
//!
//! Excel does not fill the cell with a data bar: native exports of Excel for
//! Mac print the bar on whole points, with its own clearance from each side of
//! the cell, whatever the text inset is.

use std::fmt::Write;

use super::{Insets, format_f64, format_geometry, rgb};
use crate::ir::DataBarInfo;

/// Clearance above and below the bar. A 14pt row prints a 10pt bar.
const VERTICAL_INSET_PT: f64 = 2.0;

/// Floor for rows shorter than the inset, so a bar never vanishes or inverts.
const MIN_HEIGHT_PT: f64 = 1.0;

/// Clearance at the edge a bar starts from and at the opposite one.
///
/// With the 3pt of the text inset on each side instead, the track was 3pt too
/// narrow and started 1pt too far right (issue #655).
const START_INSET_PT: f64 = 2.0;
const END_INSET_PT: f64 = 1.0;

/// The width of the axis and of the outline of a bar.
const LINE_WIDTH_PT: f64 = 1.0;

/// How far before its exact place the axis is cut down to a whole point.
///
/// Read off an export of 25 columns, 42 to 138pt wide, with the axis at 8, 35,
/// 50 and 75 percent of the bars' track. An axis that lies exactly a quarter
/// point beyond a whole one can still come out one point beside Excel's.
const AXIS_ROUNDING_PT: f64 = 0.25;

/// Where a bar and its axis lie along the cell, measured from its left edge.
#[derive(Debug, PartialEq)]
struct Extent {
    bar: Option<(f64, f64)>,
    axis: Option<f64>,
}

/// Lay out a bar in a cell `width` points wide.
fn extent(bar: &DataBarInfo, width: f64) -> Extent {
    let track: f64 = (width - START_INSET_PT - END_INSET_PT).max(0.0);
    let (first, last) = (START_INSET_PT, START_INSET_PT + track);
    let length: f64 = (track * bar.fill_pct.clamp(0.0, 100.0) / 100.0).round();
    let axis: Option<f64> = bar.axis.as_ref().map(|axis| {
        (first + track * axis.position_pct / 100.0 - AXIS_ROUNDING_PT)
            .floor()
            .max(first)
    });
    let (start, end) = match axis {
        Some(axis) if bar.is_reversed => ((axis - length).max(first), axis),
        Some(axis) => (
            axis + LINE_WIDTH_PT,
            (axis + LINE_WIDTH_PT + length).min(last),
        ),
        None if bar.is_reversed => (last - length, last),
        None => (first, first + length),
    };
    // Everything is mirrored within the track where bars run to the left, so
    // the wider clearance stays on the left of the cell.
    let mirrored = |start: f64, end: f64| {
        if bar.is_right_to_left {
            (first + last - end, first + last - start)
        } else {
            (start, end)
        }
    };
    Extent {
        bar: (length > 0.0 && end > start).then(|| mirrored(start, end)),
        axis: axis.map(|axis| mirrored(axis, axis + LINE_WIDTH_PT).0),
    }
}

/// Paint a bar behind the value of its cell.
///
/// `#place` keeps it out of layout, so that the value stays where it is. The
/// height has to be concrete: in a row of automatic height a relative one has
/// no cell frame to resolve against and blows up to the page height, smearing
/// over neighbouring rows (issue #362).
pub(super) fn write_data_bar(
    out: &mut String,
    bar: &DataBarInfo,
    cell_inset: Insets,
    content_width: Option<f64>,
    row_height: Option<f64>,
) {
    let bar_height: String = match row_height {
        Some(height) => {
            let inset_height = (height - 2.0 * VERTICAL_INSET_PT).max(MIN_HEIGHT_PT);
            format!("{}pt", format_f64(inset_height))
        }
        // Excel sizes default rows to the font's line box; 1.2em tracks
        // that for single-line numeric cells, less the same inset.
        None => format!("1.2em - {}pt", format_f64(2.0 * VERTICAL_INSET_PT)),
    };
    let Some(content_width) = content_width else {
        // Without a width there is nothing to place an axis against.
        let width: String = format!("{}%", format_f64(bar.fill_pct.clamp(0.0, 100.0)));
        write_box(out, bar, 0.0, &width, &bar_height);
        return;
    };
    let extent: Extent = extent(bar, content_width + cell_inset.left + cell_inset.right);
    if let Some((start, end)) = extent.bar {
        let width: String = format!("{}pt", format_f64(end - start));
        write_box(out, bar, start - cell_inset.left, &width, &bar_height);
    }
    if let (Some(at), Some(color)) = (
        extent.axis,
        bar.axis.as_ref().and_then(|axis| axis.color.as_ref()),
    ) {
        let height: String = row_height.map_or("1.2em".to_string(), |height| {
            format!("{}pt", format_f64(height))
        });
        let _ = write!(
            out,
            "#place(left + horizon, dx: {}pt, line(angle: 90deg, length: {height}, stroke: (paint: {}, thickness: {}pt, dash: (3pt, 1pt))))",
            format_geometry(at + LINE_WIDTH_PT / 2.0 - cell_inset.left),
            rgb(color),
            format_f64(LINE_WIDTH_PT),
        );
    }
}

fn write_box(out: &mut String, bar: &DataBarInfo, dx: f64, width: &str, height: &str) {
    // Where Excel's fade ends was read off its own export of
    // `06_sales_dashboard_en` rather than picked (issue #654). Sampling along
    // two bars and fitting gives a straight ramp to 0.84 of the way to white,
    // worst residual under 1.2%.
    //
    // 83 rather than 84 because the fit is of the *rendered* page, and our own
    // rendering reads a little light: the 70% this replaced measured 0.706
    // back. 84% was tried and landed about three levels past Excel at the
    // bar's tail; 83% reproduces every sampled pixel on both bars to within
    // one level.
    let color: String = rgb(&bar.color);
    let fill: String = match (bar.is_gradient, bar.is_reversed != bar.is_right_to_left) {
        (false, _) => color,
        (true, false) => {
            format!("gradient.linear({color}, {color}.lighten(83%), space: rgb)")
        }
        (true, true) => {
            format!("gradient.linear({color}.lighten(83%), {color}, space: rgb)")
        }
    };
    // The outline lies within the bar's own box.
    let outline: String = bar.border_color.as_ref().map_or(String::new(), |border| {
        format!(
            ", place(top + left, dx: {half}pt, dy: {half}pt, rect(width: 100% - {full}pt, height: 100% - {full}pt, stroke: {full}pt + {}))",
            rgb(border),
            half = format_f64(LINE_WIDTH_PT / 2.0),
            full = format_f64(LINE_WIDTH_PT),
        )
    });
    let _ = write!(
        out,
        "#place(left + horizon, dx: {}pt, box(width: {width}, height: {height}, fill: {fill}{outline}))",
        format_geometry(dx),
    );
}

#[cfg(test)]
#[path = "typst_gen_data_bars_tests.rs"]
mod tests;
