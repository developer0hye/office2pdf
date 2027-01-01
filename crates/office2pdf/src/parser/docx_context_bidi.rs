//! Which paragraphs `w:bidi` makes right-to-left, recovered from the raw XML.
//!
//! The flag can be switched off with `w:val`, and a paragraph that does not state it takes it
//! from its style's `w:basedOn` chain or from `w:pPrDefault`. LibreOffice Writer often states
//! `<w:bidi w:val="0"/>` in the paragraphs it saves. The `w:bidi` of a `w:sectPr` lays out the
//! section, not the paragraph that holds it.
//!
//! The scan counts the paragraph sequence of [`super::paragraph_cursor`], so
//! neither a text box's `mc:Fallback` copy nor an empty `<w:p/>` can shift the
//! direction onto another paragraph (issue #1689).

use quick_xml::Reader;
use quick_xml::events::Event;

use super::paragraph_cursor::{ParagraphCursor, attribute_value, is_skipped_subtree};
use super::paragraph_flag::{ParagraphFlagStyles, on_off_value, scan_paragraph_flags};

const PROPERTY: &[u8] = b"bidi";

pub(in super::super) struct BidiContext {
    directions: ParagraphCursor<bool>,
}

impl BidiContext {
    pub(in super::super) fn from_xml(xml: Option<&str>, styles_xml: Option<&str>) -> Self {
        Self {
            directions: ParagraphCursor::new(
                "w:bidi",
                xml.map(|xml| {
                    scan_paragraph_flags(xml, styles_xml, [PROPERTY], |[value]| {
                        value.unwrap_or(false)
                    })
                })
                .unwrap_or_default(),
            ),
        }
    }

    /// Whether the next paragraph is right-to-left. Must be called exactly
    /// once per converted `w:p`, with that paragraph's `w:pStyle`.
    pub(in super::super) fn next_is_bidi(&self, style_id: Option<&str>) -> bool {
        self.directions
            .next(style_id)
            .is_some_and(|(_, is_bidi)| *is_bidi)
    }
}

/// What `styles.xml` says about `w:bidi`, read once for all headers and footers.
pub(in super::super) struct BidiStyles(ParagraphFlagStyles);

impl BidiStyles {
    pub(in super::super) fn scan(styles_xml: Option<&str>) -> Self {
        Self(
            styles_xml
                .map(|styles_xml| ParagraphFlagStyles::scan(styles_xml, PROPERTY))
                .unwrap_or_default(),
        )
    }
}

/// Whether each of a header's or footer's own paragraphs is right-to-left. The paragraphs of its
/// tables and text boxes are not among them.
pub(in super::super) fn scan_story_bidi_paragraphs(
    xml: &str,
    BidiStyles(styles): &BidiStyles,
) -> Vec<bool> {
    let mut reader = Reader::from_str(xml);
    let mut paragraphs: Vec<bool> = Vec::new();
    // Inside a table, a text box or another subtree that holds none of the story's own
    // paragraphs.
    let mut skipped_depth: usize = 0;
    let mut in_paragraph_properties = false;
    let mut style_id: Option<String> = None;
    let mut own: Option<bool> = None;
    let is_skipped = |name: &[u8]| is_skipped_subtree(name) || matches!(name, b"tbl" | b"drawing");
    loop {
        let (element, is_empty) = match reader.read_event() {
            Ok(Event::Start(element)) => (element, false),
            Ok(Event::Empty(element)) => (element, true),
            Ok(Event::End(element)) => {
                let name = element.local_name();
                if skipped_depth > 0 {
                    skipped_depth -= usize::from(is_skipped(name.as_ref()));
                } else if name.as_ref() == b"pPr" {
                    in_paragraph_properties = false;
                } else if name.as_ref() == b"p" {
                    paragraphs.push(styles.resolve(style_id.take().as_deref(), own.take()));
                }
                continue;
            }
            Ok(Event::Eof) | Err(_) => break,
            _ => continue,
        };
        let name = element.local_name();
        if skipped_depth > 0 || is_skipped(name.as_ref()) {
            skipped_depth += usize::from(!is_empty && is_skipped(name.as_ref()));
            continue;
        }
        match name.as_ref() {
            b"p" if is_empty => paragraphs.push(styles.resolve(None, None)),
            b"pPr" => in_paragraph_properties = !is_empty,
            b"pStyle" if in_paragraph_properties => {
                style_id = attribute_value(&reader, &element, b"val");
            }
            PROPERTY if in_paragraph_properties => own = Some(on_off_value(&reader, &element)),
            _ => {}
        }
    }
    paragraphs
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn reads_the_direction_of_each_paragraph_in_order() {
        let xml = r#"<w:document xmlns:w="urn:w"><w:body>
          <w:p/>
          <w:p><w:pPr><w:bidi/></w:pPr></w:p>
          <w:p><w:pPr/></w:p>
        </w:body></w:document>"#;
        let context = BidiContext::from_xml(Some(xml), None);

        assert!(!context.next_is_bidi(None), "the empty paragraph");
        assert!(context.next_is_bidi(None), "the bidi paragraph");
        assert!(!context.next_is_bidi(None), "the plain paragraph");
    }

    /// A text box's own paragraph converts, so it takes a slot; the VML copy
    /// of it under `mc:Fallback` does not (issue #1689).
    #[test]
    fn skips_the_fallback_copy_of_a_text_box() {
        let xml = r#"<w:document xmlns:w="urn:w" xmlns:mc="urn:mc" xmlns:v="urn:v"><w:body>
          <w:p><w:r><mc:AlternateContent>
            <mc:Choice Requires="wps"><w:txbxContent><w:p/></w:txbxContent></mc:Choice>
            <mc:Fallback><w:pict><v:textbox><w:txbxContent><w:p/></w:txbxContent></v:textbox></w:pict></mc:Fallback>
          </mc:AlternateContent></w:r></w:p>
          <w:p><w:pPr><w:bidi/></w:pPr></w:p>
        </w:body></w:document>"#;
        let context = BidiContext::from_xml(Some(xml), None);

        assert!(!context.next_is_bidi(None), "the anchor paragraph");
        assert!(!context.next_is_bidi(None), "the text box's own");
        assert!(context.next_is_bidi(None), "the bidi paragraph itself");
    }
}
