//! Which conditional regions of a table style (`w:tblStylePr`) cover a cell, and where the
//! outline of each lies.
//!
//! ECMA-376 leaves much of this open. Measured in Word 16.118 for Mac with 89 tables whose
//! fills and rules each have a colour of their own (issues #2263, #2264 and #2376):
//!
//! - The first row is the whole repeated heading. In a table of one row or one column the
//!   first row or column wins over the last one, and rows win over columns.
//! - The horizontal bands count the rows below the heading, and end above the last row,
//!   where the style has these regions and `w:tblLook` turns them on. A region without a
//!   single property is none. The vertical bands count the cells of a row in the same way.
//! - Without `w:tblStyleRowBandSize` or `w:tblStyleColBandSize`, or with 0, there are no
//!   bands in that direction.
//! - A region states `w:top`, `w:bottom`, `w:left` and `w:right` for its outline, and
//!   `w:insideH` and `w:insideV` for the rules inside. A column reaches from the first row
//!   of the table to the last one, whatever other regions lie over it.

use std::ops::Range;

use super::TableLook;

/// A conditional region of a table style, from the weakest to the strongest.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub(super) enum TableRegion {
    Band1Horizontal,
    Band2Horizontal,
    Band1Vertical,
    Band2Vertical,
    LastColumn,
    FirstColumn,
    LastRow,
    FirstRow,
    LastRowLastCell,
    LastRowFirstCell,
    FirstRowLastCell,
    FirstRowFirstCell,
}

impl TableRegion {
    /// The region that `w:tblStylePr/@w:type` names. `wholeTable` is not known.
    pub(super) fn parse(value: &str) -> Option<Self> {
        Some(match value {
            "band1Horz" => Self::Band1Horizontal,
            "band2Horz" => Self::Band2Horizontal,
            "band1Vert" => Self::Band1Vertical,
            "band2Vert" => Self::Band2Vertical,
            "lastCol" => Self::LastColumn,
            "firstCol" => Self::FirstColumn,
            "lastRow" => Self::LastRow,
            "firstRow" => Self::FirstRow,
            "seCell" => Self::LastRowLastCell,
            "swCell" => Self::LastRowFirstCell,
            "neCell" => Self::FirstRowLastCell,
            "nwCell" => Self::FirstRowFirstCell,
            _ => return None,
        })
    }
}

/// Where a cell stands in its table.
#[derive(Debug, Clone, Copy)]
pub(in super::super::super) struct TableCellPlace {
    pub(in super::super::super) row: usize,
    pub(in super::super::super) row_count: usize,
    /// How many rows at the top of the table are marked `w:tblHeader`.
    pub(in super::super::super) heading_rows: usize,
    pub(in super::super::super) column: usize,
    pub(in super::super::super) column_span: usize,
    pub(in super::super::super) column_count: usize,
    /// The number of the cell among the `cell_count` cells of its row.
    pub(in super::super::super) cell: usize,
    pub(in super::super::super) cell_count: usize,
}

/// The sides of a cell that lie on the outline of a region.
#[derive(Debug, Clone, Copy, PartialEq)]
pub(super) struct RegionOutline {
    pub(super) top: bool,
    pub(super) bottom: bool,
    pub(super) left: bool,
    pub(super) right: bool,
}

/// How many rows and cells make a band.
#[derive(Debug, Clone, Copy)]
pub(super) struct BandSizes {
    pub(super) rows: usize,
    pub(super) cells: usize,
}

/// The band of `size` that `index` belongs to, and whether it is a second one.
fn band_of(index: usize, banded: Range<usize>, size: usize) -> Option<(bool, Range<usize>)> {
    if size == 0 || !banded.contains(&index) {
        return None;
    }
    let number: usize = (index - banded.start) / size;
    let start: usize = banded.start + number * size;
    let end: usize = start.saturating_add(size).min(banded.end);
    Some((number % 2 == 1, start..end))
}

impl TableCellPlace {
    pub(super) fn is_in_first_column(&self) -> bool {
        self.column == 0
    }

    pub(super) fn is_in_last_column(&self) -> bool {
        self.column + self.column_span >= self.column_count
    }

    pub(super) fn is_in_last_row(&self) -> bool {
        self.row + 1 >= self.row_count
    }

    /// The regions that cover the cell, from the weakest to the strongest. `has` says
    /// which ones the style has.
    pub(super) fn regions(
        &self,
        look: TableLook,
        bands: BandSizes,
        has: impl Fn(TableRegion) -> bool,
    ) -> impl Iterator<Item = (TableRegion, RegionOutline)> {
        let in_rows = |rows: Range<usize>, left: bool, right: bool| RegionOutline {
            top: self.row == rows.start,
            bottom: self.row + 1 == rows.end,
            left,
            right,
        };
        let all_rows: Range<usize> = 0..self.row_count;
        let last_row: Range<usize> = self.row_count.saturating_sub(1)..self.row_count;
        let first_rows: Range<usize> = 0..self.heading_rows.max(1).min(self.row_count);
        let is_first_row: bool = look.first_row && first_rows.contains(&self.row);
        let is_last_row: bool = look.last_row && self.is_in_last_row();
        let is_first_column: bool = look.first_column && self.is_in_first_column();
        let is_last_column: bool = look.last_column && self.is_in_last_column();
        let at_left: bool = self.is_in_first_column();
        let at_right: bool = self.is_in_last_column();

        // Paragraphs and borders resolve at different times. Keep both passes
        // allocation-free even when every cell belongs to a band.
        let mut horizontal = None;
        if look.horizontal_banding {
            let start: usize = match (has(TableRegion::FirstRow), look.first_row) {
                (false, _) => 0,
                (true, true) => first_rows.end,
                (true, false) => self.heading_rows.min(self.row_count),
            };
            let end: usize =
                self.row_count - usize::from(look.last_row && has(TableRegion::LastRow));
            let band = if self.row < start && !look.first_row {
                // Word gives a heading that is no first row to the second band.
                (bands.rows > 0).then_some((true, 0..start))
            } else {
                band_of(self.row, start..end, bands.rows)
            };
            if let Some((is_second, rows)) = band {
                let region = if is_second {
                    TableRegion::Band2Horizontal
                } else {
                    TableRegion::Band1Horizontal
                };
                horizontal = Some((region, in_rows(rows, at_left, at_right)));
            }
        }
        let mut vertical = None;
        if look.vertical_banding {
            let start: usize = usize::from(look.first_column && has(TableRegion::FirstColumn));
            let end: usize = self.cell_count.saturating_sub(usize::from(
                look.last_column && has(TableRegion::LastColumn),
            ));
            if let Some((is_second, cells)) = band_of(self.cell, start..end, bands.cells) {
                let region = if is_second {
                    TableRegion::Band2Vertical
                } else {
                    TableRegion::Band1Vertical
                };
                let outline: RegionOutline = in_rows(
                    all_rows.clone(),
                    self.cell == cells.start,
                    self.cell + 1 == cells.end,
                );
                vertical = Some((region, outline));
            }
        }
        let edges = [
            (
                is_last_column,
                TableRegion::LastColumn,
                in_rows(all_rows.clone(), true, true),
            ),
            (
                is_first_column,
                TableRegion::FirstColumn,
                in_rows(all_rows, true, true),
            ),
            (
                is_last_row,
                TableRegion::LastRow,
                in_rows(last_row.clone(), at_left, at_right),
            ),
            (
                is_first_row,
                TableRegion::FirstRow,
                in_rows(first_rows.clone(), at_left, at_right),
            ),
            (
                is_last_row && is_last_column,
                TableRegion::LastRowLastCell,
                in_rows(last_row.clone(), true, true),
            ),
            (
                is_last_row && is_first_column,
                TableRegion::LastRowFirstCell,
                in_rows(last_row, true, true),
            ),
            (
                is_first_row && is_last_column,
                TableRegion::FirstRowLastCell,
                in_rows(first_rows.clone(), true, true),
            ),
            (
                is_first_row && is_first_column,
                TableRegion::FirstRowFirstCell,
                in_rows(first_rows, true, true),
            ),
        ];
        horizontal
            .into_iter()
            .chain(vertical)
            .chain(
                edges
                    .into_iter()
                    .filter_map(|(covered, region, outline)| covered.then_some((region, outline))),
            )
            .filter(move |&(region, _)| has(region))
    }
}
