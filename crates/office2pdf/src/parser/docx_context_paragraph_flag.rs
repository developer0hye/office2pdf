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

type Flags<const N: usize> = [Option<bool>; N];

/// One paragraph style's own link in the property's `w:basedOn` chain.
#[derive(Default)]
struct ParagraphStyleDefinition<T> {
    based_on: Option<String>,
    own: T,
}

/// A group of on/off properties shares one style scan and one walk up each style chain.
#[derive(Default)]
pub(super) struct ParagraphFlagStyles<T = Flags<1>> {
    styles: HashMap<String, ParagraphStyleDefinition<T>>,
    default_style_id: Option<String>,
    /// `w:docDefaults/w:pPrDefault`'s value, where every chain ends.
    document_default: T,
}

impl ParagraphFlagStyles {
    pub(super) fn scan(xml: &str, property: &[u8]) -> Self {
        Self::scan_many(xml, [property])
    }

    pub(super) fn resolve(&self, style_id: Option<&str>, own: Option<bool>) -> bool {
        self.resolve_many(style_id, [own])[0].unwrap_or(false)
    }
}

impl<const N: usize> ParagraphFlagStyles<Flags<N>>
where
    Flags<N>: Default,
{
    fn scan_many(xml: &str, properties: [&[u8]; N]) -> Self {
        let mut reader = Reader::from_str(xml);
        reader.config_mut().trim_text(true);
        let mut sheet = Self::default();
        let mut current_style: Option<(String, ParagraphStyleDefinition<Flags<N>>)> = None;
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
                name if in_paragraph_properties => {
                    let Some(index) = properties.iter().position(|&property| property == name)
                    else {
                        continue;
                    };
                    let value = on_off_value(&reader, &element);
                    if let Some((_, definition)) = current_style.as_mut() {
                        definition.own[index] = Some(value);
                    } else if in_paragraph_defaults {
                        sheet.document_default[index] = Some(value);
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

    /// Direct values win independently. A cycle drops all parents, as it
    /// does for the style map (issue #1453). Leave unspecified flags unset
    /// until the caller applies the property's own default.
    fn resolve_many(&self, style_id: Option<&str>, own: Flags<N>) -> Flags<N> {
        if own.iter().all(Option::is_some) {
            return own;
        }
        let mut chain = Vec::new();
        let mut seen = HashSet::new();
        let mut current = self.effective_style_id(style_id);
        while let Some(id) = current {
            let Some(definition) = self.styles.get(id) else {
                break;
            };
            if !seen.insert(id) {
                chain.truncate(1);
                break;
            }
            chain.push(&definition.own);
            current = definition.based_on.as_deref();
        }
        std::array::from_fn(|i| {
            own[i]
                .or_else(|| chain.iter().find_map(|flags| flags[i]))
                .or(self.document_default[i])
        })
    }
}

/// Resolve related paragraph properties in the same XML and style traversal.
pub(super) fn scan_paragraph_flags<const N: usize, T>(
    xml: &str,
    styles_xml: Option<&str>,
    properties: [&[u8]; N],
    finish: impl Fn(Flags<N>) -> T,
) -> Vec<ScannedParagraph<T>>
where
    Flags<N>: Default,
{
    let paragraphs = scan_body_paragraphs(xml, |reader, element, _owner, own: &mut Flags<N>| {
        if let Some(i) = properties
            .iter()
            .position(|&name| name == element.local_name().as_ref())
        {
            own[i] = Some(on_off_value(reader, element));
        }
    });
    // A header or footer has no body, so its context need not read the styles.
    if paragraphs.is_empty() {
        return Vec::new();
    }
    let styles = styles_xml
        .map(|xml| ParagraphFlagStyles::scan_many(xml, properties))
        .unwrap_or_default();
    paragraphs
        .into_iter()
        .map(|paragraph| ScannedParagraph {
            value: finish(styles.resolve_many(paragraph.style_id.as_deref(), paragraph.value)),
            style_id: paragraph.style_id,
        })
        .collect()
}
