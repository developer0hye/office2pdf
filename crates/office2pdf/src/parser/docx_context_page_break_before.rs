//! Which paragraphs start a page through `w:pageBreakBefore`, stated by themselves or by their
//! style (issue #2903).
//!
//! What Word for Mac 16.118 does with the property is up to where the paragraph stands: it
//! opens a page only in the body's own flow, and not when the paragraph is at a page top
//! already, as the first of a section on a new page or right after a page break. In a text
//! box, header or footer it does nothing.

use super::paragraph_cursor::{ParagraphCursor, ScannedParagraph, scan_body_paragraphs};
use super::paragraph_flag::{ParagraphFlagStyles, on_off_value};

pub(in super::super) struct PageBreakBeforeContext {
    values: ParagraphCursor<bool>,
}

impl PageBreakBeforeContext {
    pub(in super::super) fn from_xml(xml: Option<&str>, styles_xml: Option<&str>) -> Self {
        Self {
            values: ParagraphCursor::new(
                "w:pageBreakBefore",
                xml.map(|xml| Self::scan(xml, styles_xml))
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

    fn scan(xml: &str, styles_xml: Option<&str>) -> Vec<ScannedParagraph<bool>> {
        const PROPERTY: &[u8] = b"pageBreakBefore";
        let styles: ParagraphFlagStyles = styles_xml
            .map(|styles_xml| ParagraphFlagStyles::scan(styles_xml, PROPERTY))
            .unwrap_or_default();
        scan_body_paragraphs(xml, |reader, element, own: &mut Option<bool>| {
            if element.local_name().as_ref() == PROPERTY {
                *own = Some(on_off_value(reader, element));
            }
        })
        .into_iter()
        .map(|paragraph| ScannedParagraph {
            value: styles.resolve(paragraph.style_id.as_deref(), paragraph.value),
            style_id: paragraph.style_id,
        })
        .collect()
    }
}
