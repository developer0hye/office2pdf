//! Which paragraphs start a page through `w:pageBreakBefore`, stated by themselves or by their
//! style (issue #2903).
//!
//! What Word for Mac 16.118 does with the property is up to where the paragraph stands: it
//! opens a page only in the body's own flow, and not when the paragraph is at a page top
//! already, as the first of a section on a new page or right after a page break. In a text
//! box, header or footer it does nothing.

use super::paragraph_cursor::ParagraphCursor;
use super::paragraph_flag::scan_paragraph_flag;

pub(in super::super) struct PageBreakBeforeContext {
    values: ParagraphCursor<bool>,
}

impl PageBreakBeforeContext {
    pub(in super::super) fn from_xml(xml: Option<&str>, styles_xml: Option<&str>) -> Self {
        Self {
            values: ParagraphCursor::new(
                "w:pageBreakBefore",
                xml.map(|xml| scan_paragraph_flag(xml, styles_xml, b"pageBreakBefore"))
                    .unwrap_or_default(),
            ),
        }
    }

    /// Whether the next paragraph has the property, `None` when the scan does not know it. Must
    /// be called exactly once per converted `w:p`, with that paragraph's `w:pStyle`.
    pub(in super::super) fn next_starts_page(&self, style_id: Option<&str>) -> Option<bool> {
        self.values
            .next(style_id)
            .map(|(_, starts_page)| *starts_page)
    }
}
