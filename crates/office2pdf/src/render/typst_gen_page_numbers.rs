//! The page number and page count fields of headers, footers and page layers,
//! the restarts of `w:pgNumType w:start` they follow, and the breaks to an odd
//! or even number with the empty pages they leave.

use std::fmt::Write;

use super::{BodyTop, ImageAsset, format_f64};
use crate::ir::{Document, FlowPage, Page, PageNumberFormat, PageParity, PageSize};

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

/// The virtual file through which the markup of a part reads its [`OutputPart`].
const OUTPUT_PART_FILE: &str = "o2p-output-part.json";

/// Where a document that Typst lays out on its own stands in the output it is a
/// part of. Its page counter sees only its own pages (issue #2841).
///
/// The page fields read it from a file, not from the markup. A header belongs to
/// the page style, on which every cached layout of the page depends: with the
/// numbers in it, Typst would lay out and keep each chunk of a sheet twice, once
/// to count its pages and once for the PDF.
// Only streaming, which needs the PDF merge, lays an output out in parts.
#[cfg_attr(not(feature = "pdf-ops"), allow(dead_code))]
#[derive(Clone, Copy, Debug, Default)]
pub(crate) struct OutputPart {
    /// How many pages of the output stand before the first one of the part.
    pub(crate) pages_before: u32,
    /// How many pages the whole output has.
    pub(crate) page_total: u32,
}

impl OutputPart {
    /// The file the page fields read.
    pub(super) fn asset(self) -> ImageAsset {
        ImageAsset {
            path: OUTPUT_PART_FILE.to_string(),
            data: format!(
                "{{\"before\": {}, \"total\": {}}}",
                self.pages_before, self.page_total
            )
            .into_bytes(),
        }
    }
}

/// How the page fields of a story are written.
#[derive(Clone, Copy)]
pub(super) struct PageFields {
    /// The numerals of the section the story belongs to.
    pub(super) format: PageNumberFormat,
    /// Whether a section of the document restarts the page numbers.
    pub(super) numbers_restart: bool,
    /// Whether the document is only an [`OutputPart`]. Only worksheets are, and
    /// they restart no numbers.
    pub(super) in_part: bool,
    /// Difference between an Excel `&P` label and its physical page number.
    pub(super) sheet_page_offset: i64,
}

impl PageFields {
    /// Code for the number of the current page.
    pub(super) fn number_expression(self) -> String {
        if self.numbers_restart {
            "o2p-page-number()".to_string()
        } else if self.in_part {
            // A `counter(page).update` would come too late for the header of
            // the first page (see [`RESTART_LABEL`]).
            format!("counter(page).get().first() + json(\"{OUTPUT_PART_FILE}\").at(\"before\")")
        } else {
            "counter(page).get().first()".to_string()
        }
    }

    pub(super) const fn new() -> Self {
        Self {
            format: PageNumberFormat::Decimal,
            numbers_restart: false,
            in_part: false,
            sheet_page_offset: 0,
        }
    }

    /// A `PAGE` or worksheet `&P` field.
    pub(super) fn number_markup(self) -> String {
        if self.sheet_page_offset != 0 {
            // Excel allows negative labels. Typst's numbering() takes
            // unsigned integers and str() uses U+2212 for their signed
            // counterparts. Keep the same hyphen-minus as numeric cells.
            return format!(
                r#"#context str({} + {}).replace("−", "-")"#,
                self.number_expression(),
                self.sheet_page_offset,
            );
        }
        let pattern: &str = self.format.typst_pattern();
        if self.numbers_restart || self.in_part {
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
        } else if self.in_part {
            // `context` leaves the reading of the file to the layout. Outside
            // it, the number would become part of the page style.
            format!("#context json(\"{OUTPUT_PART_FILE}\").at(\"total\")")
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

/// How the parity of the page numbers relates to that of the pages' places in
/// the document, which is all Typst can break a page to.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub(super) enum NumberPhase {
    /// The 1st, 3rd, 5th… page of the document has a number of this parity.
    OddPlaces(PageParity),
    /// A restart took the next page as it was, so only the layout tells.
    Measured,
}

impl NumberPhase {
    pub(super) const fn new() -> Self {
        Self::OddPlaces(PageParity::Odd)
    }

    /// The phase after `page` restarted the numbers at `start`.
    pub(super) fn after_restart(self, page: &FlowPage, start: u32, opens_document: bool) -> Self {
        if opens_document {
            Self::OddPlaces(PageParity::of(start))
        } else if page.even_pages.is_some() {
            // Such a document keeps even and odd numbers alternating.
            self
        } else {
            Self::Measured
        }
    }
}

/// Break to a page whose number has the parity `wanted`, over an empty page of
/// the size of the next section where that takes one (issue #2916).
///
/// `pagebreak(to:)` settles the empty page while it lays out the pages, so a
/// book of many `oddPage` chapters needs no more iterations than any other. After
/// a [`NumberPhase::Measured`] restart the break reads the layout, so each one
/// that follows a further restart can take another iteration.
pub(super) fn write_break_to_parity(
    out: &mut String,
    size: &PageSize,
    wanted: PageParity,
    phase: NumberPhase,
) {
    let place = |parity: PageParity| match parity {
        PageParity::Even => "\"even\"",
        PageParity::Odd => "\"odd\"",
    };
    let _ = writeln!(
        out,
        "#set page(width: {}pt, height: {}pt, header: none, footer: none, \
         background: none, foreground: none)",
        format_f64(size.width),
        format_f64(size.height),
    );
    match phase {
        NumberPhase::OddPlaces(odd_places) => {
            let to: PageParity = if odd_places == PageParity::Odd {
                wanted
            } else {
                wanted.opposite()
            };
            let _ = writeln!(out, "#pagebreak(weak: true, to: {})", place(to));
        }
        NumberPhase::Measured => {
            let _ = writeln!(
                out,
                "#context pagebreak(weak: true, to: \
                 if calc.even(counter(page).get().first() - here().page()) {{ {} }} \
                 else {{ {} }})",
                place(wanted),
                place(wanted.opposite()),
            );
        }
    }
}

/// Restart the page numbers at `number`. `continuous_top` is the top of the
/// body where the section can start in the middle of a page.
///
/// The page after such a start has the next number. `alternating` is the phase
/// of a document that tells even pages from odd ones: there the page after it
/// takes `number` itself where the next one would break the alternation.
///
/// TODO(#2923): where a continuous section in such a document opens a page and
/// its number does not fit there, Word leaves an empty page first. Only the
/// layout knows that it opens one, and the empty page would move it.
pub(super) fn write_page_number_restart(
    out: &mut String,
    number: u32,
    continuous_top: Option<BodyTop>,
    alternating: Option<NumberPhase>,
) {
    let top: Option<String> = continuous_top.map(BodyTop::limit_expression);
    // The record stands before the update, so that the counter at its place
    // still has the number the page had.
    let record: String = format!(
        "#metadata(({number}, {})) <{RESTART_LABEL}>",
        top.as_deref().unwrap_or("none")
    );
    if continuous_top.is_some_and(|top| top.first_page.is_some()) {
        let _ = writeln!(out, "#context [{record}]");
    } else {
        let _ = writeln!(out, "{record}");
    }
    match (top, alternating) {
        (Some(top), Some(NumberPhase::OddPlaces(odd_places))) => {
            let fits: &str = if PageParity::of(number) == odd_places {
                "calc.odd"
            } else {
                "calc.even"
            };
            let _ = writeln!(
                out,
                "#context counter(page).update(\
                 if here().position().y <= {top} or {fits}(here().page()) \
                 {{ {number} }} else {{ {} }})",
                number.saturating_sub(1),
            );
        }
        _ => {
            let _ = writeln!(out, "#counter(page).update({number})");
        }
    }
}

/// Mark the end of the document for [`PageFields::count_markup`].
pub(super) fn write_document_end(out: &mut String) {
    let _ = writeln!(out, "\n#metadata(none) <{DOCUMENT_END_LABEL}>");
}
