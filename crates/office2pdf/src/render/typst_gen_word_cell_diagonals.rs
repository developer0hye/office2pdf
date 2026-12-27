//! What codegen says about the diagonal rules of Word table cells to
//! [`crate::render::word_cell_diagonals`], which paints them.
//!
//! Measured in exports of Word 16.118 for Mac (issue #2167): a diagonal runs from the lower
//! end of the rule above the row, the widest one of the row, and the inner edge of the rule
//! at the left to the boundaries at the right and below. Dashes have the same length at any
//! width.

use super::{
    BorderLineStyle, BorderSide, ConvertError, GenCtx, TableCell, WORD_PDF_GRAPHICS_GRID_PT,
    WordCellRules, format_f64, rgb,
};
use std::fmt::Write;

/// The diagonals of the cells of one table.
#[derive(Default)]
pub(super) struct WordCellDiagonals {
    /// Whether the rows being written are repeated on each page.
    pub(super) rows_repeat: bool,
    specs: String,
}

impl WordCellDiagonals {
    /// The fill that marks `cell`, or `None` when it has no diagonals.
    pub(super) fn marker_fill(
        &mut self,
        cell: &TableCell,
        rules: WordCellRules,
        left_rule_pt: f64,
        ctx: &mut GenCtx,
    ) -> Result<Option<String>, ConvertError> {
        let Some(diagonals) = cell.diagonals.as_deref() else {
            return Ok(None);
        };
        let mut lines = String::new();
        for (is_rising, side) in [(false, &diagonals.falling), (true, &diagonals.rising)] {
            if let Some(side) = side {
                write_line(&mut lines, is_rising, side);
            }
        }
        if lines.is_empty() {
            return Ok(None);
        }
        let id: u32 = ctx
            .next_word_cell_diagonals_marker
            .checked_add(1)
            .filter(|id| *id <= 0x00ff_ffff)
            .ok_or_else(|| ConvertError::Render("too many cells with diagonals".into()))?;
        ctx.next_word_cell_diagonals_marker = id;
        // Linear RGB keeps each alpha exact, unlike the 8-bit equality of `rgb`.
        let linear = |channel: u8| -> f64 {
            let value: f64 = f64::from(channel) / 255.0;
            if value <= 0.04045 {
                value / 12.92
            } else {
                ((value + 0.055) / 1.055).powf(2.4)
            }
        };
        let [red, green, blue] = cell
            .background
            .map_or([1.0; 3], |color| [color.r, color.g, color.b].map(linear));
        let marker = format!(
            "color.linear-rgb({red} * 100%, {green} * 100%, {blue} * 100%, {id} / 16777216 * 100%)"
        );
        // Word leaves the later parts of a merged cell without diagonals.
        // TODO(merged cells whose own text continues on the next page): there Word draws the
        // diagonals that the last cell under the merged one states.
        let is_first_part_only: bool = cell.row_span > 1
            && !self.rows_repeat
            && ctx.table_rows_may_split
            && ctx.table_depth == 1;
        let _ = write!(
            self.specs,
            "({marker}, {}, {}pt, {}pt, {}pt, {is_first_part_only}, ({lines})),",
            cell.background
                .map_or_else(|| "none".to_string(), |color| rgb(&color)),
            format_f64(left_rule_pt),
            format_f64(rules.above_pt + diagonals.top_inset_pt),
            format_f64(rules.below_pt),
        );
        Ok(Some(marker))
    }

    /// Write what the pass reads, after the table.
    pub(super) fn write_metadata(&self, out: &mut String) {
        if !self.specs.is_empty() {
            let _ = writeln!(
                out,
                "#metadata((\"{}\", ({})))",
                crate::render::word_cell_diagonals::MARKER,
                self.specs
            );
        }
    }
}

fn write_line(out: &mut String, is_rising: bool, side: &BorderSide) {
    let dash_steps: &[u32] = match side.style {
        BorderLineStyle::Dotted => &[3, 3],
        BorderLineStyle::Dashed => &[18, 6],
        BorderLineStyle::DashDot => &[9, 6, 3, 6],
        BorderLineStyle::DashDotDot => &[9, 3, 3, 3, 3, 3],
        _ => &[],
    };
    let dash: String = if dash_steps.is_empty() {
        "none".to_string()
    } else {
        let lengths: String = dash_steps
            .iter()
            .map(|steps| {
                let length_pt: f64 = f64::from(*steps) * WORD_PDF_GRAPHICS_GRID_PT;
                format!("{}pt, ", format_f64(length_pt))
            })
            .collect();
        format!("({lengths})")
    };
    let _ = write!(
        out,
        "({is_rising}, (paint: {}, thickness: {}pt, dash: {dash})),",
        rgb(&side.color),
        format_f64(side.width),
    );
}
