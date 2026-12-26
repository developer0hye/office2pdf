//! Which line stands on each edge of a table.
//!
//! Measured in PowerPoint for Mac 16.118 (issue #2974). A table starts as a black 1pt
//! grid, or with no lines if it names a style that we have no definition of. The regions
//! of its style paint over it in order, each stating lines of its outline and of its
//! inside. A cell's own lines come last, and an edge between two cells has one owner.

use std::ops::Range;

use super::table_styles::TableCellRegionStyle;
use crate::ir::{BorderLineStyle, BorderSide, CellBorder, Color, LineCap, LineJoin, Table};

/// What a style region or a cell says about one line: nothing (`None`), that there is no
/// line (`Some(None)`), or which one.
pub(super) type StatedLine = Option<Option<BorderSide>>;

/// The lines that a cell states for its own sides (`a:lnL` and the like).
#[derive(Debug, Clone, Default)]
pub(super) struct CellLines {
    pub(super) left: StatedLine,
    pub(super) right: StatedLine,
    pub(super) top: StatedLine,
    pub(super) bottom: StatedLine,
}

/// The cells that a region of a table style covers.
#[derive(Debug, Clone)]
pub(super) struct RegionArea<'a> {
    pub(super) style: &'a TableCellRegionStyle,
    pub(super) rows: Range<usize>,
    pub(super) columns: Range<usize>,
}

/// The line on every unit edge of the grid.
struct LineGrid {
    /// `[row edge][column]`
    horizontal: Vec<Vec<Option<BorderSide>>>,
    /// `[row][column edge]`
    vertical: Vec<Vec<Option<BorderSide>>>,
}

impl LineGrid {
    fn new(rows: usize, columns: usize, line: Option<BorderSide>) -> Self {
        Self {
            horizontal: vec![vec![line.clone(); columns]; rows + 1],
            vertical: vec![vec![line; columns + 1]; rows],
        }
    }

    fn paint(&mut self, area: &RegionArea<'_>) {
        let (rows, columns) = (&area.rows, &area.columns);
        let lines = &area.style.borders;
        for (edge, places) in self.horizontal[rows.start..=rows.end]
            .iter_mut()
            .enumerate()
        {
            if let Some(line) =
                line_of_edge(edge, rows.len(), &lines.top, &lines.inside_h, &lines.bottom)
            {
                places[columns.clone()].fill(line.clone());
            }
        }
        for row in &mut self.vertical[rows.clone()] {
            for (edge, place) in row[columns.start..=columns.end].iter_mut().enumerate() {
                if let Some(line) = line_of_edge(
                    edge,
                    columns.len(),
                    &lines.left,
                    &lines.inside_v,
                    &lines.right,
                ) {
                    *place = line.clone();
                }
            }
        }
    }
}

/// The line that a region states for one of its edges, of which there is one more than
/// it has rows or columns.
fn line_of_edge<'a>(
    edge: usize,
    last: usize,
    first_line: &'a StatedLine,
    inner_line: &'a StatedLine,
    last_line: &'a StatedLine,
) -> &'a StatedLine {
    match edge {
        0 => first_line,
        _ if edge == last => last_line,
        _ => inner_line,
    }
}

/// The black line of a table that nothing else styles.
pub(super) fn unstyled_line() -> BorderSide {
    BorderSide {
        width: 1.0,
        color: Color::black(),
        style: BorderLineStyle::Solid,
        join: LineJoin::Round,
        cap: LineCap::Flat,
    }
}

/// Give every cell of `table` the lines on its sides.
///
/// `areas` are the regions of the style in the order they paint, `base` is the line that
/// stands where none of them states one.
pub(super) fn apply_table_lines(
    table: &mut Table,
    areas: &[RegionArea<'_>],
    cell_lines: &[Vec<CellLines>],
    base: Option<BorderSide>,
) {
    let rows: usize = table.rows.len();
    let columns: usize = grid_column_count(table);
    let mut grid = LineGrid::new(rows, columns, base);
    for area in areas {
        if !area.rows.is_empty() && !area.columns.is_empty() {
            grid.paint(area);
        }
    }

    let origins: Vec<Vec<(usize, usize)>> = cell_origins(table, columns);
    let nothing = CellLines::default();
    let lines_of = |(row, column): (usize, usize)| -> &CellLines {
        cell_lines
            .get(row)
            .and_then(|cells| cells.get(column))
            .unwrap_or(&nothing)
    };
    for row in 0..rows {
        for edge in 0..=columns {
            let before: Option<(usize, usize)> = (edge > 0).then(|| origins[row][edge - 1]);
            let after: Option<(usize, usize)> = (edge < columns).then(|| origins[row][edge]);
            // The same two cells share one line, however many rows they share it on.
            if row > 0
                && before == (edge > 0).then(|| origins[row - 1][edge - 1])
                && after == (edge < columns).then(|| origins[row - 1][edge])
            {
                grid.vertical[row][edge] = grid.vertical[row - 1][edge].clone();
                continue;
            }
            let line: &mut Option<BorderSide> = &mut grid.vertical[row][edge];
            if before == after {
                *line = None;
                continue;
            }
            let stated: &StatedLine = match (before, after) {
                (Some(before), after) if after.is_none() || before.0 == row => {
                    &lines_of(before).right
                }
                (_, Some(after)) => &lines_of(after).left,
                (_, None) => &None,
            };
            if let Some(stated) = stated {
                *line = stated.clone();
            }
        }
    }
    for edge in 0..=rows {
        for column in 0..columns {
            let above: Option<(usize, usize)> = (edge > 0).then(|| origins[edge - 1][column]);
            let below: Option<(usize, usize)> = (edge < rows).then(|| origins[edge][column]);
            if column > 0
                && above == (edge > 0).then(|| origins[edge - 1][column - 1])
                && below == (edge < rows).then(|| origins[edge][column - 1])
            {
                grid.horizontal[edge][column] = grid.horizontal[edge][column - 1].clone();
                continue;
            }
            let line: &mut Option<BorderSide> = &mut grid.horizontal[edge][column];
            if above == below {
                *line = None;
                continue;
            }
            let stated: &StatedLine = match (above, below) {
                (Some(above), below) if below.is_none() || above.1 == column => {
                    &lines_of(above).bottom
                }
                (_, Some(below)) => &lines_of(below).top,
                (_, None) => &None,
            };
            if let Some(stated) = stated {
                *line = stated.clone();
            }
        }
    }

    for (row, table_row) in table.rows.iter_mut().enumerate() {
        for (column, cell) in table_row.cells.iter_mut().enumerate() {
            cell.border = None;
            if column >= columns || origins[row][column] != (row, column) {
                continue;
            }
            let last_row: usize = (row + cell.row_span.max(1) as usize).min(rows);
            let last_column: usize = (column + cell.col_span.max(1) as usize).min(columns);
            let border = CellBorder {
                left: side_line(
                    (row..last_row).map(|r| &grid.vertical[r][column]),
                    column == 0,
                ),
                right: side_line(
                    (row..last_row).map(|r| &grid.vertical[r][last_column]),
                    last_column == columns,
                ),
                top: side_line(grid.horizontal[row][column..last_column].iter(), row == 0),
                bottom: side_line(
                    grid.horizontal[last_row][column..last_column].iter(),
                    last_row == rows,
                ),
            };
            let has_line: bool = [&border.left, &border.right, &border.top, &border.bottom]
                .into_iter()
                .any(Option::is_some);
            cell.border = has_line.then_some(border);
        }
    }
}

/// The columns of the table, counting those that only a row has.
pub(super) fn grid_column_count(table: &Table) -> usize {
    table
        .rows
        .iter()
        .map(|row| row.cells.len())
        .max()
        .unwrap_or(0)
        .max(table.column_widths.len())
}

/// The cell that covers each place of the grid. DrawingML keeps an `a:tc` at the places
/// that a merged cell covers, so the index of a cell is its column.
fn cell_origins(table: &Table, columns: usize) -> Vec<Vec<(usize, usize)>> {
    let rows: usize = table.rows.len();
    let mut origins: Vec<Vec<(usize, usize)>> = (0..rows)
        .map(|row| (0..columns).map(|column| (row, column)).collect())
        .collect();
    for (row, table_row) in table.rows.iter().enumerate() {
        for (column, cell) in table_row.cells.iter().enumerate() {
            let last_row: usize = (row + cell.row_span as usize).min(rows);
            let last_column: usize = (column + cell.col_span as usize).min(columns);
            for covered in &mut origins[row..last_row.max(row)] {
                covered[column..last_column.max(column)].fill((row, column));
            }
        }
    }
    origins
}

/// The line along a whole side of a cell. A merged cell can have different lines along one
/// side. Between two cells it then states none and leaves them to the cells
/// across the edge; a piece that faces only merged cells with mixed lines is lost. On the outside of the table its first place decides, as in PowerPoint.
fn side_line<'a>(
    mut lines: impl Iterator<Item = &'a Option<BorderSide>>,
    is_outside: bool,
) -> Option<BorderSide> {
    let first: &Option<BorderSide> = lines.next()?;
    (is_outside || lines.all(|line| line == first)).then(|| first.clone())?
}
