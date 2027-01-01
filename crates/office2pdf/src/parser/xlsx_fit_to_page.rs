use std::collections::HashMap;

use quick_xml::Reader;
use quick_xml::events::{BytesStart, Event};

use crate::parser::xml_util::get_attr_str;

use super::cond_fmt_raw::{
    parse_relationships, parse_sheet_relationships, read_zip_text, worksheet_path,
};

/// ECMA-376's default for `<pageSetup fitToWidth>` and `<pageSetup
/// fitToHeight>`, used when either attribute is absent (§18.3.1.63).
///
/// Excel omits `fitToWidth` from a sheet that fits onto one page wide, which
/// is the most common shape of all (issue #850). A sheet that omits
/// `fitToHeight` is asking for the same bound in the row direction, and Excel
/// honours it: the reported college-budget workbook names neither attribute
/// and its native export is one A3 page (issue #1181).
const DEFAULT_FIT_TO_PAGES: u32 = 1;

/// Percentages `<pageSetup scale>` is allowed to name (ECMA-376 §18.3.1.63).
///
/// Excel's Page Setup dialog clamps the box to this range, and a file naming
/// anything outside it — including the `0` umya reports for an absent
/// attribute — is asking for no scaling rather than for a degenerate one.
pub(super) const PRINT_PERCENTAGE_RANGE: std::ops::RangeInclusive<u32> = 10..=400;

/// The percentage that prints a sheet at its declared size.
const UNSCALED_PRINT_PERCENTAGE: u32 = 100;

/// Worksheet print scaling, page numbering and printer policy.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) struct SheetPrintSetup {
    /// Whether fit-to-page overrides an explicit print percentage.
    pub(crate) fits_to_page: bool,
    /// Active `fitToWidth`, defaulting to [`DEFAULT_FIT_TO_PAGES`] when omitted.
    /// Zero leaves width unconstrained, including when fit-to-page is disabled.
    pub(crate) pages_wide: u32,
    /// Active `fitToHeight`, defaulting to [`DEFAULT_FIT_TO_PAGES`] when omitted.
    /// Zero leaves height unconstrained, including when fit-to-page is disabled.
    pub(crate) pages_tall: u32,
    /// `<pageSetup scale>` when it asks for a size other than 100%, which is
    /// what Excel's "Adjust to: N% normal size" writes. `None` covers an
    /// absent attribute, an out-of-range one, and a declared 100 — none of
    /// which changes a printed dimension.
    pub(crate) print_percentage: Option<u32>,
    /// The enabled `firstPageNumber` of this sheet. Only the first printed
    /// sheet supplies the starting number of a workbook export (issue #2993).
    pub(crate) first_page_number: Option<i32>,
    /// `headerFooter/@scaleWithDoc`, which defaults to `1` — Excel shrinks the
    /// header and footer with the sheet unless the file opts out
    /// (ECMA-376 §18.3.1.46, issue #940).
    pub(crate) header_footer_scales_with_doc: bool,
    /// `<pageSetup usePrinterDefaults="0">`. Excel lays such a sheet out
    /// afresh on the printer's paper rather than shrinking an A4 page onto
    /// Letter (`SheetPage::paper_map`, issue #2515).
    pub(crate) declines_printer_defaults: bool,
}

/// What each sheet's page setup asks for, keyed by sheet name.
///
/// Every worksheet appears so explicit percentage scaling also preserves
/// `headerFooter/@scaleWithDoc`. Fit bounds are active only when
/// `<sheetPr><pageSetUpPr fitToPage="1"/>` selects fit-to-page (issue #530).
///
/// umya-spreadsheet models `<pageSetup>` but not `<sheetPr>`, and it cannot
/// tell an absent `fitToWidth`, `fitToHeight` or `scale` from an explicit zero
/// — all read back as 0 — so all four are read from the archive directly.
/// The package also supplies the first page number and its enable flag,
/// and `scaleWithDoc` on `<headerFooter>`. The header/footer model in umya
/// carries only the section strings.
pub(crate) fn sheets_print_setup(data: &[u8]) -> HashMap<String, SheetPrintSetup> {
    let mut setups: HashMap<String, SheetPrintSetup> = HashMap::new();
    let Ok(mut archive) = crate::parser::open_zip(data) else {
        return setups;
    };
    let Some(workbook_xml) = read_zip_text(&mut archive, "xl/workbook.xml") else {
        return setups;
    };
    let Some(relationships_xml) = read_zip_text(&mut archive, "xl/_rels/workbook.xml.rels") else {
        return setups;
    };

    let relationships = parse_relationships(&relationships_xml);
    for (sheet_name, relationship_id) in parse_sheet_relationships(&workbook_xml) {
        let Some(target) = relationships.get(&relationship_id) else {
            continue;
        };
        let Some(worksheet_xml) = read_zip_text(&mut archive, &worksheet_path(target)) else {
            continue;
        };
        setups.insert(sheet_name, worksheet_print_setup(&worksheet_xml));
    }
    setups
}

/// `pageSetUpPr` comes before the cells and `pageSetup` and `headerFooter`
/// follow them. Read all three in one pass through the worksheet. Only
/// direct children supply the latter two, since saved views can carry
/// their own print settings (issues #940, #1817 and #2993).
fn worksheet_print_setup(xml: &str) -> SheetPrintSetup {
    let mut reader = Reader::from_str(xml);
    let mut depth: usize = 0;
    let mut fits_to_page = false;
    let mut page_setup = None;
    let mut header_footer_scales_with_doc = true;
    loop {
        let (level, element) = match reader.read_event() {
            Ok(Event::Start(element)) => {
                depth += 1;
                (depth, element)
            }
            Ok(Event::Empty(element)) => (depth + 1, element),
            Ok(Event::End(_)) => {
                depth = depth.saturating_sub(1);
                continue;
            }
            Ok(Event::Eof) | Err(_) => break,
            _ => continue,
        };
        match (level, element.local_name().as_ref()) {
            (3, b"pageSetUpPr") => {
                fits_to_page = get_attr_str(&element, b"fitToPage")
                    .is_some_and(|value| matches!(value.trim(), "1" | "true"));
            }
            (2, b"pageSetup") => page_setup = Some(element),
            (2, b"headerFooter") => {
                header_footer_scales_with_doc = scales_with_doc(&element);
            }
            _ => {}
        }
    }

    let setup = page_setup.as_ref();
    let fit_bound = |name: &[u8]| {
        if fits_to_page {
            setup
                .and_then(|element| unsigned_setup_attribute(element, name))
                .unwrap_or(DEFAULT_FIT_TO_PAGES)
        } else {
            0
        }
    };
    SheetPrintSetup {
        fits_to_page,
        pages_wide: fit_bound(b"fitToWidth"),
        pages_tall: fit_bound(b"fitToHeight"),
        print_percentage: setup.and_then(print_percentage),
        first_page_number: setup.and_then(first_page_number),
        header_footer_scales_with_doc,
        declines_printer_defaults: setup
            .and_then(|element| get_attr_str(element, b"usePrinterDefaults"))
            .is_some_and(|value| matches!(value.trim(), "0" | "false")),
    }
}

/// The sheet's explicit print percentage, or `None` when it prints unscaled.
fn print_percentage(setup: &BytesStart<'_>) -> Option<u32> {
    unsigned_setup_attribute(setup, b"scale").filter(|percentage| {
        PRINT_PERCENTAGE_RANGE.contains(percentage) && *percentage != UNSCALED_PRINT_PERCENTAGE
    })
}

/// Excel stores signed starts in an unsigned XML attribute. MS-OE376,
/// Part 4 §3.3.1.61(e) limits the magnitude to 32767. The enable flag
/// defaults to false, so a stored number alone does not activate it.
fn first_page_number(setup: &BytesStart<'_>) -> Option<i32> {
    let enabled = get_attr_str(setup, b"useFirstPageNumber")?;
    if !matches!(enabled.trim(), "1" | "true") {
        return None;
    }
    let number = unsigned_setup_attribute(setup, b"firstPageNumber")?.cast_signed();
    (-32767..=32767).contains(&number).then_some(number)
}

/// Keep absence distinct from zero. An omitted fit bound asks for one
/// page, whereas a zero bound leaves that direction unconstrained.
fn unsigned_setup_attribute(element: &BytesStart<'_>, name: &[u8]) -> Option<u32> {
    get_attr_str(element, name)?.trim().parse().ok()
}

/// `scaleWithDoc` on a `<headerFooter>` element: true unless explicitly false.
fn scales_with_doc(element: &BytesStart<'_>) -> bool {
    !element.attributes().flatten().any(|attribute| {
        attribute.key.local_name().as_ref() == b"scaleWithDoc"
            && matches!(attribute.value.as_ref(), b"0" | b"false")
    })
}

#[cfg(test)]
#[path = "xlsx_fit_to_page_tests.rs"]
mod tests;
