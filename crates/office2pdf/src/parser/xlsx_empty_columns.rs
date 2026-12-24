//! Collapse runs of empty columns before a sheet is laid out (issue #2524).
//!
//! Excel prints every column of a sheet's printed range: a value in `A1` and
//! another in `AZ1` print six pages, four of them blank. With
//! `ConvertOptions::skip_empty_columns`, each run of columns that is empty on
//! every row of the sheet and at least one printable width wide (at the
//! sheet's declared print percentage) prints at zero width, so the far value
//! lands next to the rest. Shorter gaps stay: they are part of the sheet's
//! layout, not the blank space between two areas of it.
//!
//! The decision is made once per sheet, before rows, drawings and the
//! streaming chunks are built, so every page of the sheet shares one grid.
//! Drawings anchored to the right of a collapsed run move with their columns,
//! since their offsets are summed from the same column widths.
//!
//! A column counts as empty only when nothing could paint in it: no value or
//! formula, fill, border, table-style paint, conditional fill, data bar, icon
//! or sparkline, no merged range across it, no text spilling into it (taken
//! either way, whatever the alignment, so the estimate can only keep columns),
//! and no drawing over it. What hidden rows and columns hold does not print,
//! so it does not count either. A drawing whose offset reaches past its anchor
//! column (an `absoluteAnchor`) does not move with the columns, so nothing to
//! its left collapses. A sheet printing its row and column headings keeps
//! every column, so the printed column letters stay in sequence.

use super::xlsx_cells::{SheetContext, cell_line_width_pt};
use super::xlsx_style::{extract_cell_background, extract_cell_borders};

const EMU_PER_PT: f64 = 12_700.0;

/// Where one drawing sits along the columns, as its anchor states it.
pub(super) struct DrawingColumns {
    /// Zero-based anchor column.
    pub(super) from_col: u32,
    pub(super) from_col_off_emu: i64,
    /// Zero-based end column and its offset, for a two-cell anchor.
    pub(super) to: Option<(u32, i64)>,
    /// Width for a one-cell or absolute anchor.
    pub(super) ext_cx_emu: Option<i64>,
}

/// Give every collapsible run of empty columns zero width.
///
/// `printable_width_pt` is the page's width between its side margins: a run
/// at least that wide would print as a blank page-column on its own.
/// Returns how many columns were collapsed.
pub(super) fn collapse_empty_column_runs(
    ctx: &mut SheetContext,
    sheet: &umya_spreadsheet::Worksheet,
    drawings: &[DrawingColumns],
    printable_width_pt: f64,
) -> usize {
    if ctx.column_widths.is_empty() || printable_width_pt <= 0.0 {
        return 0;
    }
    let keep: Vec<bool> = columns_to_keep(ctx, sheet, drawings);
    let mut collapsed: usize = 0;
    let mut index: usize = 0;
    while index < keep.len() {
        if keep[index] {
            index += 1;
            continue;
        }
        let run_start: usize = index;
        while index < keep.len() && !keep[index] {
            index += 1;
        }
        let run_width: f64 = ctx.column_widths[run_start..index].iter().sum();
        if run_width >= printable_width_pt {
            for width in &mut ctx.column_widths[run_start..index] {
                *width = 0.0;
            }
            collapsed += index - run_start;
        }
    }
    collapsed
}

/// Whether each printed column (from `ctx.col_start`) must keep its width.
fn columns_to_keep(
    ctx: &SheetContext,
    sheet: &umya_spreadsheet::Worksheet,
    drawings: &[DrawingColumns],
) -> Vec<bool> {
    let count: usize = ctx.column_widths.len();
    let mut keep: Vec<bool> = vec![false; count];
    // Column number (1-based) to index, when printed.
    let index_of = |col: u32| -> Option<usize> {
        (col >= ctx.col_start && col <= ctx.col_end).then(|| (col - ctx.col_start) as usize)
    };
    let mark = |keep: &mut Vec<bool>, first: u32, last: u32| {
        for col in first.max(ctx.col_start)..=last.min(ctx.col_end) {
            if let Some(index) = index_of(col) {
                keep[index] = true;
            }
        }
    };
    let theme = ctx.theme.as_ref();

    let mut text_cells: Vec<(u32, f64)> = Vec::new();
    for cell in sheet.get_cell_collection() {
        let col: u32 = *cell.get_coordinate().get_col_num();
        let row: u32 = *cell.get_coordinate().get_row_num();
        if ctx.leaves_out_cell(col, row) {
            continue;
        }
        let value = cell.get_cell_value();
        let has_value: bool = !value.get_raw_value().is_empty() || value.is_formula();
        if has_value
            || extract_cell_background(cell, theme).is_some()
            || extract_cell_borders(cell, theme).is_some()
        {
            mark(&mut keep, col, col);
        }
        if has_value {
            if let Some(width) = cell_line_width_pt(cell, ctx, col, row) {
                let own: f64 = index_of(col)
                    .and_then(|index| ctx.column_widths.get(index).copied())
                    .unwrap_or(ctx.default_column_width_pt);
                if width > own {
                    text_cells.push((col, width - own));
                }
            }
        }
    }
    // Spilled text: cover the overflow on both sides of the cell.
    for (col, overflow) in text_cells {
        let Some(home) = index_of(col) else {
            continue;
        };
        let mut covered: f64 = 0.0;
        let mut right: usize = home;
        while covered < overflow && right + 1 < count {
            right += 1;
            covered += ctx.column_widths[right];
            keep[right] = true;
        }
        covered = 0.0;
        let mut left: usize = home;
        while covered < overflow && left > 0 {
            left -= 1;
            covered += ctx.column_widths[left];
            keep[left] = true;
        }
    }

    for style in &ctx.table_styles {
        if let Some((first, last)) = style.painted_col_range()
            && style.paints_where(|_| true, |row| !ctx.hidden.rows.contains(&row))
        {
            mark(&mut keep, first, last);
        }
    }
    for (&(col, row), paint) in &ctx.cond_fmt_overrides {
        if !ctx.leaves_out_cell(col, row)
            && (paint.background.is_some() || paint.data_bar.is_some() || paint.icon_text.is_some())
        {
            mark(&mut keep, col, col);
        }
    }
    for &(col, row) in ctx.sparklines.keys() {
        if !ctx.leaves_out_cell(col, row) {
            mark(&mut keep, col, col);
        }
    }
    for range in sheet.get_merge_cells() {
        if let (Some(first), Some(last), Some(top)) = (
            range.get_coordinate_start_col(),
            range.get_coordinate_end_col(),
            range.get_coordinate_start_row(),
        ) && !ctx.leaves_out_cell(*first.get_num(), *top.get_num())
        {
            mark(&mut keep, *first.get_num(), *last.get_num());
        }
    }

    // Column left edges in sheet points, for the drawings.
    let width_at = |col_zero_based: u32| -> f64 { ctx.column_width_pt(col_zero_based + 1) };
    for drawing in drawings {
        let from_off_pt: f64 = drawing.from_col_off_emu as f64 / EMU_PER_PT;
        let absolute: bool = from_off_pt > width_at(drawing.from_col);
        let last_col: u32 = match (drawing.to, drawing.ext_cx_emu) {
            (Some((to_col, _)), _) => to_col,
            (None, Some(cx)) => {
                // Walk the columns the extent covers from the anchor point.
                let mut remaining: f64 = from_off_pt + cx as f64 / EMU_PER_PT;
                let mut col: u32 = drawing.from_col;
                while remaining > width_at(col) && col < ctx.col_end + 1 {
                    remaining -= width_at(col);
                    col += 1;
                }
                col
            }
            (None, None) => drawing.from_col,
        };
        let first: u32 = if absolute { 0 } else { drawing.from_col };
        // Anchor columns are zero-based; printed columns are 1-based.
        mark(&mut keep, first + 1, last_col + 1);
    }

    // A hidden column has no width to keep, and must not split a run.
    for &col in &ctx.hidden.columns {
        if let Some(index) = index_of(col) {
            keep[index] = false;
        }
    }

    keep
}

/// Which columns a sheet's anchored drawings cover.
pub(super) fn drawing_columns<'a>(
    geometries: impl Iterator<Item = (u32, i64, Option<(u32, i64)>, Option<i64>)> + 'a,
) -> Vec<DrawingColumns> {
    geometries
        .map(
            |(from_col, from_col_off_emu, to, ext_cx_emu)| DrawingColumns {
                from_col,
                from_col_off_emu,
                to,
                ext_cx_emu,
            },
        )
        .collect()
}
