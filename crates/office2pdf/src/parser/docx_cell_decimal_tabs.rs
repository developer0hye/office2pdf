//! Numbers in a table cell line up at a decimal stop without a tab character.
//!
//! Word sets each line of a cell's paragraph as if a tab to the decimal stop
//! stood before it when that stop is the only one of the paragraph and lies past
//! the start of the line. A second stop of any kind, also after the decimal one,
//! turns this off. A centred line is centred with the width of the tab (measured
//! in Word 16.118.1 for Mac, issue #2949).
//!
//! TODO(wrapped lines): Word does the same to a line that the paragraph reaches
//! by wrapping. Here only the start of the paragraph and the text after a line
//! break get the tab.
//!
//! TODO(right to left): Word also lines up a number in a right-to-left
//! paragraph. Such a paragraph, and one with an inline list number, is left as
//! it is.

use crate::ir::{Block, Paragraph, ParagraphStyle, TabAlignment, TabStop, TextDirection};

/// Write the tabs that Word leaves out into the paragraphs of a cell.
pub(super) fn write_implied_decimal_tabs(cell: &mut [Block]) {
    for block in cell {
        if let Block::Paragraph(paragraph) = block
            && let Some(tabs) = ImpliedTabs::of(&paragraph.style)
        {
            tabs.write(paragraph);
        }
    }
}

/// The tabs that lead to the decimal stop.
struct ImpliedTabs {
    first_line: &'static str,
    other_lines: &'static str,
}

impl ImpliedTabs {
    fn of(style: &ParagraphStyle) -> Option<Self> {
        let Some(
            [
                TabStop {
                    position,
                    alignment: TabAlignment::Decimal,
                    ..
                },
            ],
        ) = style.tab_stops.as_deref()
        else {
            return None;
        };
        if style.direction == Some(TextDirection::Rtl) || style.has_inline_list_number {
            return None;
        }
        let left: f64 = style.indent_left.unwrap_or(0.0);
        let first: f64 = left + style.indent_first_line.unwrap_or(0.0);
        let other_lines: &str = if *position > left { "\t" } else { "" };
        let first_line: &str = if *position <= first {
            ""
        } else if first < left && left < *position {
            // The indent of the other lines is a stop, too. An empty tab field
            // takes it.
            "\t\t"
        } else {
            "\t"
        };
        Some(Self {
            first_line,
            other_lines,
        })
    }

    fn write(&self, paragraph: &mut Paragraph) {
        let mut line_start: Option<&str> = Some(self.first_line);
        for run in &mut paragraph.runs {
            if run.footnote.is_some() || run.inline_box.is_some() || run.text.is_empty() {
                continue;
            }
            let mut text = String::with_capacity(run.text.len() + self.first_line.len());
            for character in run.text.chars() {
                if character == '\n' {
                    line_start = Some(self.other_lines);
                } else if let Some(tabs) = line_start.take() {
                    text.push_str(tabs);
                }
                text.push(character);
            }
            run.text = text;
        }
    }
}

#[cfg(test)]
#[path = "docx_cell_decimal_tabs_tests.rs"]
mod tests;
