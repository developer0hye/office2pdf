//! On/off paragraph properties that styles pass on, resolved from the raw style XML.
//!
//! docx-rs keeps such a property only when it is on, and leaves some out, so a paragraph that
//! turns off what its style turns on looks like one that says nothing. The value here comes
//! from the paragraph itself, else its style's `w:basedOn` chain, else `w:pPrDefault`.

use std::collections::{HashMap, HashSet};

use quick_xml::Reader;
use quick_xml::events::{BytesStart, Event};

use super::paragraph_cursor::{
    ScannedParagraph, attribute_value, is_skipped_subtree, scan_body_paragraphs,
};

/// The element's ST_OnOff value; an absent `w:val` means on.
pub(super) fn on_off_value(reader: &Reader<&[u8]>, element: &BytesStart<'_>) -> bool {
    !matches!(
        attribute_value(reader, element, b"val").as_deref(),
        Some("0" | "false" | "off")
    )
}

/// One paragraph style's own link in the property's `w:basedOn` chain.
#[derive(Default)]
struct ParagraphStyleDefinition {
    based_on: Option<String>,
    own: Option<bool>,
}

/// What `styles.xml` contributes to one on/off paragraph property: each style's value, and
/// which style a paragraph effectively has.
#[derive(Default)]
pub(super) struct ParagraphFlagStyles {
    styles: HashMap<String, ParagraphStyleDefinition>,
    default_style_id: Option<String>,
    /// `w:docDefaults/w:pPrDefault`'s value, where every chain ends.
    document_default: Option<bool>,
}

impl ParagraphFlagStyles {
    /// Read the property whose element has the local name `property`.
    pub(super) fn scan(xml: &str, property: &[u8]) -> Self {
        let mut reader = Reader::from_str(xml);
        reader.config_mut().trim_text(true);
        let mut sheet = Self::default();
        let mut current_style: Option<(String, ParagraphStyleDefinition)> = None;
        let mut in_paragraph_defaults = false;
        let mut in_paragraph_properties = false;
        let mut skipped_depth: usize = 0;

        loop {
            let (element, is_empty) = match reader.read_event() {
                Ok(Event::Start(element)) => (element, false),
                Ok(Event::Empty(element)) => (element, true),
                Ok(Event::End(element)) => {
                    let name = element.local_name();
                    if skipped_depth > 0 {
                        skipped_depth -= usize::from(is_skipped_subtree(name.as_ref()));
                        continue;
                    }
                    match name.as_ref() {
                        b"style" => {
                            if let Some((style_id, definition)) = current_style.take() {
                                sheet.styles.insert(style_id, definition);
                            }
                        }
                        b"pPrDefault" => in_paragraph_defaults = false,
                        b"pPr" => in_paragraph_properties = false,
                        _ => {}
                    }
                    continue;
                }
                Ok(Event::Eof) | Err(_) => break,
                _ => continue,
            };
            let name = element.local_name();
            if skipped_depth > 0 || is_skipped_subtree(name.as_ref()) {
                skipped_depth += usize::from(!is_empty && is_skipped_subtree(name.as_ref()));
                continue;
            }
            match name.as_ref() {
                b"style" => {
                    // Paragraph styles only: `w:pStyle` cannot name any other
                    // type, and a character style's property would be noise.
                    let is_paragraph_style =
                        attribute_value(&reader, &element, b"type").as_deref() == Some("paragraph");
                    let style_id = attribute_value(&reader, &element, b"styleId")
                        .filter(|_| is_paragraph_style);
                    let is_default = matches!(
                        attribute_value(&reader, &element, b"default").as_deref(),
                        Some("1" | "true")
                    );
                    if let Some(style_id) = style_id {
                        // The first default wins, as it does for the style map.
                        if is_default && sheet.default_style_id.is_none() {
                            sheet.default_style_id = Some(style_id.clone());
                        }
                        if is_empty {
                            sheet
                                .styles
                                .insert(style_id, ParagraphStyleDefinition::default());
                        } else {
                            current_style = Some((style_id, ParagraphStyleDefinition::default()));
                        }
                    }
                }
                b"basedOn" if !in_paragraph_properties => {
                    if let Some((_, definition)) = current_style.as_mut() {
                        definition.based_on = attribute_value(&reader, &element, b"val");
                    }
                }
                b"pPrDefault" if !is_empty => in_paragraph_defaults = true,
                b"pPr" if !is_empty => in_paragraph_properties = true,
                name if name == property && in_paragraph_properties => {
                    let value = on_off_value(&reader, &element);
                    if let Some((_, definition)) = current_style.as_mut() {
                        definition.own = Some(value);
                    } else if in_paragraph_defaults {
                        sheet.document_default = Some(value);
                    }
                }
                _ => {}
            }
        }

        sheet
    }

    /// The style a paragraph takes its formatting from: its `w:pStyle` when
    /// that names a defined paragraph style, else the default style (`None`
    /// when the document defines none, which every bare paragraph shares).
    pub(super) fn effective_style_id<'a>(&'a self, style_id: Option<&'a str>) -> Option<&'a str> {
        match style_id {
            Some(style_id) if self.styles.contains_key(style_id) => Some(style_id),
            _ => self.default_style_id.as_deref(),
        }
    }

    /// The value a style's `w:basedOn` chain states, nearest link first. A
    /// cycle drops the parents, as it does for the style map (issue #1453).
    fn style_value(&self, style_id: &str) -> Option<bool> {
        let mut chain: Vec<&ParagraphStyleDefinition> = Vec::new();
        let mut seen: HashSet<&str> = HashSet::new();
        let mut current: Option<&str> = Some(style_id);
        while let Some(id) = current {
            let Some(definition) = self.styles.get(id) else {
                break;
            };
            if !seen.insert(id) {
                chain.truncate(1);
                break;
            }
            chain.push(definition);
            current = definition.based_on.as_deref();
        }
        chain.iter().find_map(|definition| definition.own)
    }

    /// The value of a paragraph that states `own` itself and names `style_id`.
    pub(super) fn resolve(&self, style_id: Option<&str>, own: Option<bool>) -> bool {
        own.or_else(|| {
            self.effective_style_id(style_id)
                .and_then(|style_id| self.style_value(style_id))
        })
        .or(self.document_default)
        .unwrap_or(false)
    }
}

/// The value of the on/off property with the local name `property` for each paragraph of the
/// document's body.
pub(super) fn scan_paragraph_flag(
    xml: &str,
    styles_xml: Option<&str>,
    property: &[u8],
) -> Vec<ScannedParagraph<bool>> {
    let paragraphs: Vec<ScannedParagraph<Option<bool>>> =
        scan_body_paragraphs(xml, |reader, element, _owner, own: &mut Option<bool>| {
            if element.local_name().as_ref() == property {
                *own = Some(on_off_value(reader, element));
            }
        });
    // A header or footer has no body, so its context need not read the styles.
    if paragraphs.is_empty() {
        return Vec::new();
    }
    let styles: ParagraphFlagStyles = styles_xml
        .map(|styles_xml| ParagraphFlagStyles::scan(styles_xml, property))
        .unwrap_or_default();
    paragraphs
        .into_iter()
        .map(|paragraph| ScannedParagraph {
            value: styles.resolve(paragraph.style_id.as_deref(), paragraph.value),
            style_id: paragraph.style_id,
        })
        .collect()
}
