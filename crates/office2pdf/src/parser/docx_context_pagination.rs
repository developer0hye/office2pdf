//! Body paragraph pagination, including explicit off overrides that
//! docx-rs drops. The scan counts cells and text boxes to stay in step
//! with conversion. Only body paragraphs apply these constraints.
//!
//! Word for Mac 16.118 starts no extra page for pageBreakBefore at a
//! section's page top or just after a page break (#2903).

use super::paragraph_cursor::ParagraphCursor;
use super::paragraph_flag::scan_paragraph_flags;
use crate::ir::ParagraphPagination;

pub(in super::super) struct PaginationContext {
    values: ParagraphCursor<(bool, ParagraphPagination)>,
}

impl PaginationContext {
    pub(in super::super) fn from_xml(xml: Option<&str>, styles_xml: Option<&str>) -> Self {
        let values = xml
            .map(|xml| {
                scan_paragraph_flags(
                    xml,
                    styles_xml,
                    [
                        b"pageBreakBefore",
                        b"keepNext",
                        b"keepLines",
                        b"widowControl",
                    ],
                    |[before, next, lines, widow]| {
                        (
                            before.unwrap_or(false),
                            ParagraphPagination {
                                keep_next: next.unwrap_or(false),
                                keep_lines: lines.unwrap_or(false),
                                allow_single_lines: widow == Some(false),
                            },
                        )
                    },
                )
            })
            .unwrap_or_default();
        Self {
            values: ParagraphCursor::new("paragraph pagination", values),
        }
    }

    /// Advance once per converted paragraph, even outside the body flow.
    pub(in super::super) fn next(
        &self,
        style_id: Option<&str>,
    ) -> Option<(bool, ParagraphPagination)> {
        self.values.next(style_id).map(|(_, value)| *value)
    }
}
