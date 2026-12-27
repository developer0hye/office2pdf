//! The room that horizontal rules take in the rows of a Word table.
//!
//! Word paints a rule from the boundary of two rows downwards and adds its whole width
//! to the row below: every cell of that row starts its text below the widest rule on the
//! boundary, whichever cell states it, and the row is as high as its content or its
//! least height and the rule. An exact row has the rule within its height. The rule
//! below the last row comes on top of all rows (measured in Word for Mac 16.118 with
//! rules of 0.5, 1.5, 3 and 6pt, issue #3061).

use super::{BorderLineStyle, BorderSide, CellBorder, Insets, TableRow, table_cell_placements};

/// The widest rule on each boundary of a table.
pub(super) struct WordRowRules {
    /// In points; the first one lies above the first row, the last one below the last.
    boundaries_pt: Vec<f64>,
}

/// The rules that a cell makes room for, in points.
#[derive(Debug, Clone, Copy, Default, PartialEq)]
pub(super) struct WordCellRules {
    /// Above its first row.
    pub(super) above_pt: f64,
    /// Below its last row, where that is the last one of the table.
    pub(super) below_pt: f64,
}

impl WordRowRules {
    /// `painted_borders` holds the sides that each cell paints.
    pub(super) fn new(
        rows: &[TableRow],
        painted_borders: &[Vec<Option<CellBorder>>],
        num_cols: usize,
    ) -> Self {
        let mut boundaries_pt: Vec<f64> = vec![0.0; rows.len() + 1];
        for placement in table_cell_placements(rows, num_cols) {
            let Some(border) = &painted_borders[placement.row_index][placement.cell_index] else {
                continue;
            };
            let end: usize = (placement.row_index + placement.row_span).min(rows.len());
            for (boundary, side) in [(placement.row_index, &border.top), (end, &border.bottom)] {
                let extent_pt: f64 = side.as_ref().map_or(0.0, rule_extent_pt);
                boundaries_pt[boundary] = boundaries_pt[boundary].max(extent_pt);
            }
        }
        Self { boundaries_pt }
    }

    pub(super) fn below_table_pt(&self) -> f64 {
        self.boundaries_pt.last().copied().unwrap_or(0.0)
    }

    pub(super) fn of_cell(&self, row_index: usize, row_span: usize) -> WordCellRules {
        let end: usize = row_index + row_span.max(1);
        let ends_the_table: bool = end + 1 >= self.boundaries_pt.len();
        WordCellRules {
            above_pt: self.boundaries_pt[row_index],
            below_pt: if ends_the_table {
                self.below_table_pt()
            } else {
                0.0
            },
        }
    }
}

impl WordCellRules {
    pub(super) fn add_to(self, padding: Insets) -> Insets {
        Insets {
            top: padding.top + self.above_pt,
            bottom: padding.bottom + self.below_pt,
            ..padding
        }
    }
}

/// The height of a rule. The two lines of a double one stand as far apart as each is wide.
pub(super) fn rule_extent_pt(side: &BorderSide) -> f64 {
    match side.style {
        BorderLineStyle::Double => side.width * 3.0,
        _ => side.width,
    }
}
