//! The spaces at the end of a cell's lines (issues #1761 and #1774).
//!
//! Excel places a centred or right-aligned line by its width. In an unwrapped
//! cell the spaces at the end of the text count in that width although they
//! paint nothing, so the text keeps them for the renderer to lay out. In a
//! wrapped cell they hang: `Total `, with one space or two, prints where
//! `Total` does and never wraps for the space, before a line feed as well. In
//! an unwrapped cell the spaces of rich text hang too, once a part of the text
//! states a font of its own. All of it was measured with Excel for Mac 16.118.

use crate::ir::Run;

use super::xlsx_cells::cell_wraps_text;

/// Leave out the spaces that hang at the end of the lines of `runs`, the text
/// of a centred or right-aligned cell. Text without a visible character stays.
///
/// TODO(rich text in an unwrapped, centred cell): Excel centres the line with
/// its spaces and moves it half of them to the right, rounded down. Without
/// them the line starts there or one point further right.
pub(super) fn drop_hanging_line_end_spaces(
    runs: &mut Vec<Run>,
    umya_cell: Option<&umya_spreadsheet::Cell>,
) {
    let is_blank: bool = runs.iter().all(|run| run.text.trim().is_empty());
    if is_blank || !(cell_wraps_text(umya_cell) || cell_states_run_fonts(umya_cell)) {
        return;
    }
    let mut line_ends_here: bool = true;
    for run in runs.iter_mut().rev() {
        let mut lines: Vec<&str> = run.text.split('\n').collect();
        let last: usize = lines.len() - 1;
        for (index, line) in lines.iter_mut().enumerate() {
            if index < last || line_ends_here {
                *line = line.trim_end_matches(' ');
            }
        }
        // What stands before this run ends a line if nothing is left of the
        // run's own first line.
        line_ends_here = lines[0].is_empty() && (last > 0 || line_ends_here);
        run.text = lines.join("\n");
    }
    runs.retain(|run| !run.text.is_empty());
}

/// Whether the cell holds rich text with a font stated for a part of it.
fn cell_states_run_fonts(umya_cell: Option<&umya_spreadsheet::Cell>) -> bool {
    umya_cell
        .and_then(|cell| cell.get_cell_value().get_raw_value().get_rich_text())
        .is_some_and(|text| {
            text.get_rich_text_elements()
                .iter()
                .any(|element| element.get_run_properties().is_some())
        })
}

#[cfg(test)]
#[path = "xlsx_line_end_spaces_tests.rs"]
mod tests;
