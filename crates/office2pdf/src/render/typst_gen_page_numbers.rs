//! The page number and page count fields of headers, footers and page layers,
//! and the restarts of `w:pgNumType w:start` they follow.

use std::fmt::Write;

use super::format_f64;
use crate::ir::{Document, Page, PageNumberFormat};

/// The label of the `#metadata` that records where a section restarts its page
/// numbers: a pair of its first number and, for a continuous section, the
/// height at which its first line opens a page.
///
/// Typst lays a page's background and header out before the page's body, so a
/// page counter drawn there misses a `counter(page).update` on that same page.
/// The fields read the restart from this record instead (issues #2338, #2912).
const RESTART_LABEL: &str = "o2p-page-restart";

/// The label at the end of a document whose page numbers restart.
const DOCUMENT_END_LABEL: &str = "o2p-document-end";

/// How the page fields of a story are written.
#[derive(Clone, Copy)]
pub(super) struct PageFields {
    /// The numerals of the section the story belongs to.
    pub(super) format: PageNumberFormat,
    /// Whether a section of the document restarts the page numbers.
    pub(super) numbers_restart: bool,
}

impl PageFields {
    /// Code for the number of the current page.
    pub(super) fn number_expression(self) -> &'static str {
        if self.numbers_restart {
            "o2p-page-number()"
        } else {
            "counter(page).get().first()"
        }
    }

    pub(super) const fn new() -> Self {
        Self {
            format: PageNumberFormat::Decimal,
            numbers_restart: false,
        }
    }

    /// A `PAGE` field.
    pub(super) fn number_markup(self) -> String {
        let pattern: &str = self.format.typst_pattern();
        if self.numbers_restart {
            format!(
                "#context numbering(\"{pattern}\", {})",
                self.number_expression()
            )
        } else {
            format!("#context counter(page).display(\"{pattern}\")")
        }
    }

    /// A `NUMPAGES` field: the number of pages, whatever number the last one
    /// has (issue #2913).
    pub(super) fn count_markup(self) -> String {
        if self.numbers_restart {
            format!("#context locate(<{DOCUMENT_END_LABEL}>).page()")
        } else {
            "#context counter(page).final().first()".to_string()
        }
    }
}

/// Whether a section of `doc` restarts the page numbers.
pub(super) fn document_restarts_page_numbers(doc: &Document) -> bool {
    doc.pages.iter().any(|page| match page {
        Page::Flow(flow) | Page::FlowContinuous(flow) => flow
            .page_numbering
            .is_some_and(|numbering| numbering.start.is_some()),
        _ => false,
    })
}

/// The number of the current page. A page belongs to the section that opens
/// it, so one that a continuous section joins further down keeps its number:
/// Word shows the restart from the next page on.
pub(super) fn write_page_number_helper(out: &mut String) {
    let _ = writeln!(
        out,
        "#let o2p-page-number() = {{ \
         let restart = query(<{RESTART_LABEL}>)\
         .find(restart => restart.location().page() == here().page()); \
         if restart == none {{ return counter(page).get().first() }}; \
         let (number, top) = restart.value; \
         if top == none or restart.location().position().y <= top {{ number }} \
         else {{ counter(page).at(restart.location()).first() }} }}"
    );
}

/// Restart the page numbers at `number`. `continuous_top_pt` is the top of the
/// body where the section can start in the middle of a page.
pub(super) fn write_page_number_restart(
    out: &mut String,
    number: u32,
    continuous_top_pt: Option<f64>,
) {
    let top: String = continuous_top_pt.map_or_else(
        || "none".to_string(),
        |top_pt| format!("{}pt", format_f64(top_pt + 0.01)),
    );
    // The record stands before the update, so that the counter at its place
    // still has the number the page had.
    let _ = writeln!(out, "#metadata(({number}, {top})) <{RESTART_LABEL}>");
    let _ = writeln!(out, "#counter(page).update({number})");
}

/// Mark the end of the document for [`PageFields::count_markup`].
pub(super) fn write_document_end(out: &mut String) {
    let _ = writeln!(out, "\n#metadata(none) <{DOCUMENT_END_LABEL}>");
}
