use crate::parser::xml_util::OOXML_XML_VERSION;
use std::cell::Cell;
use std::collections::{HashMap, HashSet};
use std::io::{Read, Seek};

use super::super::media::inline_picture_box;
use super::super::sections::build_part_image_map;
use super::super::shading::shading_color;
#[cfg(test)]
use super::super::text::parse_theme_fonts;
use super::super::text::{
    RunFontFamilies, ThemeFonts, parse_vertical_align, resolve_highlight_color,
};
use super::super::{ImageMap, extract_run_text};
use super::picture::source_rectangle;
use crate::error::ConvertWarning;
use crate::ir::{
    DrawingDescription, ImageCrop, ImageData, InlineTextBox, NOTE_NUMBER_CHAR, TextStyle,
};
use crate::parser::docx_small_capitals;
use crate::parser::drawing_description::read_property;
use crate::parser::units::{emu_to_pt, half_points_to_pt, twips_to_pt};
use crate::parser::xml_util::{event_text, parse_hex_color};

// ── Footnote / Endnote support ──────────────────────────────────────────

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(super) enum NoteKind {
    Footnote,
    Endnote,
}

/// The note a `w:footnoteReference` or `w:endnoteReference` names.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(in super::super) struct NoteReference {
    kind: NoteKind,
    id: usize,
}

impl NoteReference {
    /// The reference `element` makes, or `None` for any other element and for
    /// one without a usable `w:id`.
    pub(super) fn from_element(element: &quick_xml::events::BytesStart) -> Option<Self> {
        let kind: NoteKind = match element.local_name().as_ref() {
            b"footnoteReference" => NoteKind::Footnote,
            b"endnoteReference" => NoteKind::Endnote,
            _ => return None,
        };
        let id: usize = reference_attribute(element, b"id")?.parse().ok()?;
        Some(Self { kind, id })
    }
}

fn reference_attribute(element: &quick_xml::events::BytesStart, name: &[u8]) -> Option<String> {
    element
        .attributes()
        .flatten()
        .find(|attribute| attribute.key.local_name().as_ref() == name)?
        .normalized_value(OOXML_XML_VERSION)
        .ok()
        .map(|value| value.to_string())
}

/// A reference in the order of the document.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
struct CountedReference {
    reference: NoteReference,
    /// `w:customMarkFollows`: the text after the reference is the mark of the note.
    has_custom_mark: bool,
    /// The number of the note. One with a mark of its own is not counted, but Word prints
    /// the next number for a `w:footnoteRef` in its text.
    number: usize,
}

/// One run of a note's text, or one of its inline pictures, with only what its own `w:rPr`
/// states.
///
/// The style it resolves against is not known here: notes are read from the
/// archive before the stylesheet is, so the cascade runs at reference time.
#[derive(Debug, Clone, Default)]
pub(in super::super) struct NoteRun {
    pub(in super::super) text: String,
    pub(in super::super) explicit: TextStyle,
    /// The character style the run names (`w:rStyle`).
    pub(in super::super) character_style_id: Option<String>,
    /// `w:vertAlign w:val="baseline"`, against a style that raises or lowers the text.
    pub(in super::super) is_set_on_baseline: bool,
    /// `w:color w:val="auto"`, against a style that colors the text.
    pub(in super::super) states_automatic_color: bool,
    /// The picture that stands in the line in place of any text.
    pub(in super::super) inline_box: Option<Box<InlineTextBox>>,
}

/// What a `wp:inline` in a note states, as far as it has been read.
#[derive(Default)]
struct NotePicture {
    width_pt: Option<f64>,
    height_pt: Option<f64>,
    /// Whether the drawing is one picture, and no group, shape or chart.
    is_single: bool,
    relationship_id: Option<String>,
    crop: Option<ImageCrop>,
    /// From its `wp:docPr`.
    description: DrawingDescription,
}

impl NotePicture {
    /// The box the picture takes in its line, or `None` where it cannot be drawn.
    fn boxed(self, images: &ImageMap) -> Option<InlineTextBox> {
        let (width, height) = (self.width_pt?, self.height_pt?);
        let asset = images.get(&self.relationship_id.filter(|_| self.is_single)?)?;
        let image = ImageData {
            data: asset.data.clone(),
            format: asset.format,
            width: Some(width),
            height: Some(height),
            crop: self.crop,
            rotation_deg: None,
            flip_h: false,
            flip_v: false,
            stroke: None,
            stroke_outline: None,
            alignment: None,
            clip_shape: None,
            fill_rect: None,
            shadow: None,
            paragraph_spacing: None,
            paragraph_indent: None,
            description: self.description,
        };
        Some(inline_picture_box(image, width, height))
    }
}

/// An attribute of a `wp:extent` in points. An extent of nothing draws nothing.
fn extent_pt(value: Option<String>) -> Option<f64> {
    let emu: i64 = value?.trim().parse().ok()?;
    (emu > 0).then(|| emu_to_pt(emu))
}

/// A note's content: the paragraph style it names, and its runs.
#[derive(Debug, Clone, Default)]
pub(in super::super) struct NoteContent {
    pub(in super::super) style_id: Option<String>,
    pub(in super::super) runs: Vec<NoteRun>,
}

/// A note with what its reference says of it.
#[derive(Debug, Clone)]
pub(in super::super) struct ReferencedNote {
    pub(in super::super) content: NoteContent,
    pub(in super::super) has_custom_mark: bool,
    pub(in super::super) number: String,
}

/// Context for resolving footnote/endnote references during parsing.
/// The `cursor` stands behind the last reference that was converted.
pub(in super::super) struct NoteContext {
    footnote_content: HashMap<usize, NoteContent>,
    endnote_content: HashMap<usize, NoteContent>,
    note_refs: Vec<CountedReference>,
    cursor: Cell<usize>,
    note_style_ids: HashSet<String>,
}

impl NoteContext {
    pub(in super::super) fn empty() -> Self {
        let note_style_ids: HashSet<String> = ["FootnoteReference", "EndnoteReference"]
            .iter()
            .map(|style_id| (*style_id).to_string())
            .collect();
        Self {
            footnote_content: HashMap::new(),
            endnote_content: HashMap::new(),
            note_refs: Vec::new(),
            cursor: Cell::new(0),
            note_style_ids,
        }
    }

    /// The note the next reference in document order names, for a reference
    /// run the run scan cannot vouch for.
    pub(in super::super) fn consume_next(&self) -> Option<ReferencedNote> {
        self.consume(self.note_refs.get(self.cursor.get())?.reference)
    }

    /// The note `reference` names. The references in front of it count as
    /// converted too, so [`Self::consume_next`] goes on behind it.
    pub(in super::super) fn consume(&self, reference: NoteReference) -> Option<ReferencedNote> {
        let start: usize = self.cursor.get();
        let place = |references: &[CountedReference]| {
            references
                .iter()
                .position(|candidate| candidate.reference == reference)
        };
        let index: usize = match place(&self.note_refs[start..]) {
            Some(offset) => {
                self.cursor.set(start + offset + 1);
                start + offset
            }
            None => place(&self.note_refs)?,
        };
        let counted: CountedReference = self.note_refs[index];
        Some(ReferencedNote {
            content: self.content(reference)?.clone(),
            has_custom_mark: counted.has_custom_mark,
            number: counted.number.to_string(),
        })
    }

    fn content(&self, reference: NoteReference) -> Option<&NoteContent> {
        match reference.kind {
            NoteKind::Footnote => self.footnote_content.get(&reference.id),
            NoteKind::Endnote => self.endnote_content.get(&reference.id),
        }
    }

    /// The references of the document part `xml` that name a note, without those that a
    /// tracked change has removed.
    fn scan_references(&self, xml: &str) -> Vec<CountedReference> {
        let mut references: Vec<CountedReference> = Vec::new();
        let mut count: usize = 0;
        let mut reader = quick_xml::Reader::from_str(xml);

        loop {
            match reader.read_event() {
                Ok(quick_xml::events::Event::Start(ref element))
                    if matches!(
                        element.local_name().as_ref(),
                        b"del" | b"moveFrom" | b"Fallback"
                    ) =>
                {
                    if reader.read_to_end(element.name()).is_err() {
                        break;
                    }
                }
                Ok(quick_xml::events::Event::Start(ref element))
                | Ok(quick_xml::events::Event::Empty(ref element)) => {
                    let Some(reference) = NoteReference::from_element(element)
                        .filter(|reference| self.content(*reference).is_some())
                    else {
                        continue;
                    };
                    let has_custom_mark: bool = matches!(
                        reference_attribute(element, b"customMarkFollows").as_deref(),
                        Some("1" | "true" | "on")
                    );
                    references.push(CountedReference {
                        reference,
                        has_custom_mark,
                        number: count + 1,
                    });
                    count += usize::from(!has_custom_mark);
                }
                Ok(quick_xml::events::Event::Eof) | Err(_) => break,
                _ => {}
            }
        }

        references
    }

    pub(in super::super) fn populate_style_ids(&mut self, styles: &docx_rs::Styles) {
        for style in &styles.styles {
            if let Ok(name_value) = serde_json::to_value(&style.name)
                && let Some(name_str) = name_value.as_str()
            {
                let lower = name_str.to_lowercase();
                if lower == "footnote reference" || lower == "endnote reference" {
                    self.note_style_ids.insert(style.style_id.clone());
                }
            }
        }
    }
}

pub(in super::super) fn build_note_context_from_xml(
    doc_xml: Option<&str>,
    archive: &mut zip::ZipArchive<std::io::Cursor<&[u8]>>,
    theme_fonts: &ThemeFonts,
    warnings: &mut Vec<ConvertWarning>,
) -> NoteContext {
    let mut note_context = NoteContext::empty();
    let mut read_notes = |path: &str| -> HashMap<usize, NoteContent> {
        let Some(xml) = read_zip_text(archive, path) else {
            return HashMap::new();
        };
        let images: ImageMap = build_part_image_map(archive, path, warnings);
        parse_notes_xml(&xml, theme_fonts, &images)
    };

    note_context.footnote_content = read_notes("word/footnotes.xml");
    note_context.endnote_content = read_notes("word/endnotes.xml");
    note_context.note_refs = doc_xml
        .map(|xml| note_context.scan_references(xml))
        .unwrap_or_default();

    note_context
}

pub(in super::super) fn read_zip_text(
    archive: &mut zip::ZipArchive<impl Read + Seek>,
    name: &str,
) -> Option<String> {
    let mut file = archive.by_name(name).ok()?;
    let mut contents = String::new();
    file.read_to_string(&mut contents).ok()?;
    Some(contents)
}

/// Read `footnotes.xml` or `endnotes.xml` into per-note styled runs.
///
/// The note's `w:pStyle` and each run's `w:rPr` are what Word styles the text
/// with; flattening the part to one unstyled string left every note at the
/// rendering engine's own footnote size and face — 9.35pt Libertinus Serif
/// against the 8pt Calibri the document asks for (issue #580).
///
/// docx-rs does not read these parts, so this stays a scan; it reads the run
/// properties the cascade needs — weight, slant, lines, highlight, shading, capitals, spacing, size,
/// colour, family, and script — and leaves the rest to the styles the note and the run name.
/// Small capitals come from the marks of [`docx_small_capitals`], which knows the styles.
/// It also reads each `wp:inline` picture.
fn parse_notes_xml(
    xml: &str,
    theme_fonts: &ThemeFonts,
    images: &ImageMap,
) -> HashMap<usize, NoteContent> {
    let mut map: HashMap<usize, NoteContent> = HashMap::new();
    let mut reader = quick_xml::NsReader::from_str(xml);
    let mut current_id: Option<usize> = None;
    let mut current: NoteContent = NoteContent::default();
    let mut run: NoteRun = NoteRun::default();
    let mut in_text = false;
    let mut in_run_property = false;
    let mut picture: Option<NotePicture> = None;

    let attribute_value =
        |element: &quick_xml::events::BytesStart, name: &[u8]| -> Option<String> {
            element.attributes().flatten().find_map(|attribute| {
                (attribute.key.local_name().as_ref() == name)
                    .then(|| {
                        attribute
                            .normalized_value(OOXML_XML_VERSION)
                            .ok()
                            .map(|value| value.to_string())
                    })
                    .flatten()
            })
        };
    // `w:b`, `w:i`, and the rest are on when present unless they say `w:val="0"`.
    let toggle_on = |element: &quick_xml::events::BytesStart| -> bool {
        !matches!(
            attribute_value(element, b"val").as_deref(),
            Some("0") | Some("false")
        )
    };

    loop {
        match reader.read_event() {
            // What a tracked change has replaced, and what stands for a drawing in a
            // program that cannot read it.
            Ok(quick_xml::events::Event::Start(ref element))
                if matches!(
                    element.local_name().as_ref(),
                    b"rPrChange" | b"pPrChange" | b"del" | b"moveFrom" | b"Fallback"
                ) =>
            {
                if reader.read_to_end(element.name()).is_err() {
                    break;
                }
            }
            Ok(quick_xml::events::Event::Start(ref element))
            | Ok(quick_xml::events::Event::Empty(ref element)) => {
                match element.local_name().as_ref() {
                    b"footnote" | b"endnote" => {
                        if let Some(id) = current_id.take() {
                            finish_note(&mut map, id, std::mem::take(&mut current));
                        }
                        current = NoteContent::default();
                        run = NoteRun::default();
                        // The separators are notes too, of another `w:type`.
                        current_id = attribute_value(element, b"id")
                            .filter(|_| {
                                matches!(
                                    attribute_value(element, b"type").as_deref(),
                                    None | Some("normal")
                                )
                            })
                            .and_then(|value| value.parse::<usize>().ok());
                    }
                    b"pStyle" => {
                        if current.style_id.is_none() {
                            current.style_id = attribute_value(element, b"val");
                        }
                    }
                    // A `w:rPr` before it is that of the paragraph mark.
                    b"r" => run = NoteRun::default(),
                    b"rPr" => in_run_property = true,
                    b"rStyle" if in_run_property => {
                        run.character_style_id = attribute_value(element, b"val");
                    }
                    b"b" if in_run_property => run.explicit.bold = Some(toggle_on(element)),
                    b"i" if in_run_property => run.explicit.italic = Some(toggle_on(element)),
                    b"u" if in_run_property => {
                        run.explicit.underline = attribute_value(element, b"val")
                            .filter(|value| value != "none")
                            .map(|_| true);
                    }
                    b"strike" | b"dstrike" if in_run_property => {
                        run.explicit.strikethrough = Some(toggle_on(element));
                    }
                    b"highlight" if in_run_property => {
                        run.explicit.highlight = attribute_value(element, b"val")
                            .as_deref()
                            .and_then(resolve_highlight_color);
                    }
                    b"shd" if in_run_property => {
                        let attribute = |name: &[u8]| attribute_value(element, name);
                        run.explicit.shading = shading_color(
                            attribute(b"val").as_deref(),
                            attribute(b"color").as_deref(),
                            attribute(b"fill").as_deref(),
                        );
                    }
                    b"caps" if in_run_property => {
                        run.explicit.all_caps = Some(toggle_on(element));
                    }
                    b"spacing" if in_run_property => {
                        run.explicit.letter_spacing = attribute_value(element, b"val")
                            .and_then(|value| value.parse::<f64>().ok())
                            .map(twips_to_pt);
                    }
                    b"vertAlign" if in_run_property => {
                        let value: Option<String> = attribute_value(element, b"val");
                        run.explicit.vertical_align =
                            value.as_deref().and_then(parse_vertical_align);
                        run.is_set_on_baseline = value.as_deref() == Some("baseline");
                    }
                    b"ptab" if in_run_property => {
                        run.explicit.small_caps = attribute_value(element, b"alignment")
                            .as_deref()
                            .map(docx_small_capitals::of_mark);
                    }
                    b"sz" if in_run_property => {
                        run.explicit.font_size = attribute_value(element, b"val")
                            .and_then(|value| value.parse::<f64>().ok())
                            .map(half_points_to_pt);
                    }
                    b"color" if in_run_property => {
                        let value: Option<String> = attribute_value(element, b"val");
                        run.explicit.color = value.as_deref().and_then(parse_hex_color);
                        run.states_automatic_color = value.as_deref() == Some("auto");
                    }
                    b"rFonts" if in_run_property => {
                        let fonts: serde_json::Map<String, serde_json::Value> = [
                            "ascii",
                            "hAnsi",
                            "eastAsia",
                            "asciiTheme",
                            "hAnsiTheme",
                            "eastAsiaTheme",
                        ]
                        .into_iter()
                        .filter_map(|name| {
                            let value: String = attribute_value(element, name.as_bytes())?;
                            Some((name.to_string(), value.into()))
                        })
                        .collect();
                        let families = RunFontFamilies::resolve(&fonts.into(), theme_fonts);
                        run.explicit.font_family = families.latin;
                        run.explicit.east_asian_font_family = families.east_asian;
                    }
                    // TODO(floating pictures of a note): only a `wp:inline` one is drawn.
                    b"inline" => picture = Some(NotePicture::default()),
                    b"extent" => {
                        if let Some(picture) = picture.as_mut() {
                            picture.width_pt = extent_pt(attribute_value(element, b"cx"));
                            picture.height_pt = extent_pt(attribute_value(element, b"cy"));
                        }
                    }
                    b"docPr" | b"decorative" => {
                        if let Some(picture) = picture.as_mut() {
                            read_property(&mut picture.description, element);
                        }
                    }
                    b"graphicData" => {
                        if let Some(picture) = picture.as_mut() {
                            picture.is_single = attribute_value(element, b"uri")
                                .is_some_and(|uri| uri.ends_with("/picture"));
                        }
                    }
                    b"blip" => {
                        if let Some(picture) = picture.as_mut() {
                            picture.relationship_id = attribute_value(element, b"embed");
                        }
                    }
                    b"srcRect" => {
                        if let Some(picture) = picture.as_mut() {
                            picture.crop = source_rectangle(element);
                        }
                    }
                    b"t" => in_text = true,
                    b"br" | b"cr" => run.text.push('\n'),
                    b"footnoteRef" | b"endnoteRef" => run.text.push(NOTE_NUMBER_CHAR),
                    _ => {}
                }
            }
            Ok(quick_xml::events::Event::End(ref element)) => match element.local_name().as_ref() {
                b"t" => in_text = false,
                b"rPr" => in_run_property = false,
                b"inline" => {
                    if let Some(inline_box) =
                        picture.take().and_then(|picture| picture.boxed(images))
                    {
                        // The text before the picture and the text after it are runs of
                        // their own, in one format.
                        let before: NoteRun = run.clone();
                        run.text.clear();
                        if !before.text.is_empty() {
                            current.runs.push(before);
                        }
                        current.runs.push(NoteRun {
                            inline_box: Some(Box::new(inline_box)),
                            ..run.clone()
                        });
                    }
                }
                b"r" => {
                    let finished = std::mem::take(&mut run);
                    if !finished.text.is_empty() {
                        current.runs.push(finished);
                    }
                }
                b"footnote" | b"endnote" => {
                    if let Some(id) = current_id.take() {
                        finish_note(&mut map, id, std::mem::take(&mut current));
                    }
                    current = NoteContent::default();
                    run = NoteRun::default();
                }
                _ => {}
            },
            Ok(
                ref event @ (quick_xml::events::Event::Text(_)
                | quick_xml::events::Event::GeneralRef(_)
                | quick_xml::events::Event::CData(_)),
            ) if in_text => {
                run.text.extend(event_text(event));
            }
            Ok(quick_xml::events::Event::Eof) => break,
            Err(_) => break,
            _ => {}
        }
    }

    map
}

/// Record a note without the blanks behind its text.
///
/// A note without any text is recorded too: Word prints its number at the
/// reference and in the note area, and the notes behind it count on (issue
/// #2136).
fn finish_note(map: &mut HashMap<usize, NoteContent>, id: usize, mut content: NoteContent) {
    if let Some(last) = content.runs.last_mut() {
        last.text = last.text.trim_end().to_string();
    }
    content
        .runs
        .retain(|run| !run.text.is_empty() || run.inline_box.is_some());
    map.insert(id, content);
}

/// Whether the style of `run` and its lack of text make it a note reference.
/// docx-rs drops the reference itself, and a writer other than Word need not
/// style it, so this answers only where the run scan cannot vouch for the run
/// (issue #2136).
pub(in super::super) fn is_note_reference_run(run: &docx_rs::Run, notes: &NoteContext) -> bool {
    if let Some(ref style) = run.run_property.style
        && notes.note_style_ids.contains(&style.val)
    {
        return extract_run_text(run).is_empty();
    }
    false
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::ir::VerticalTextAlign;

    #[test]
    fn a_break_in_a_note_run_starts_a_line() {
        let notes = parse_notes_xml(
            r#"<w:footnotes xmlns:w="urn:w"><w:footnote w:id="2"><w:p><w:r><w:t>one</w:t><w:br/><w:t>two</w:t><w:cr/><w:t>three</w:t></w:r></w:p></w:footnote></w:footnotes>"#,
            &parse_theme_fonts("<a:theme/>", None),
            &ImageMap::new(),
        );
        assert_eq!(notes[&2].runs[0].text, "one\ntwo\nthree");
    }

    /// Word draws no run in the format of the paragraph mark.
    #[test]
    fn a_note_run_has_its_own_script_and_not_that_of_the_paragraph_mark() {
        let notes = parse_notes_xml(
            r#"<w:footnotes xmlns:w="urn:w"><w:footnote w:id="2"><w:p><w:pPr><w:rPr><w:vertAlign w:val="subscript"/></w:rPr></w:pPr><w:r><w:t>x</w:t></w:r><w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:t>2</w:t></w:r></w:p></w:footnote></w:footnotes>"#,
            &parse_theme_fonts("<a:theme/>", None),
            &ImageMap::new(),
        );
        let scripts: Vec<Option<VerticalTextAlign>> = notes[&2]
            .runs
            .iter()
            .map(|run| run.explicit.vertical_align)
            .collect();
        assert_eq!(scripts, [None, Some(VerticalTextAlign::Superscript)]);
    }

    /// Word prints the format after a tracked change of it.
    #[test]
    fn a_note_run_does_not_take_the_format_before_a_tracked_change() {
        let notes = parse_notes_xml(
            r#"<w:footnotes xmlns:w="urn:w"><w:footnote w:id="2"><w:p><w:r><w:rPr><w:u w:val="single"/><w:rPrChange w:id="1" w:author="A"><w:rPr><w:b/><w:u w:val="none"/></w:rPr></w:rPrChange></w:rPr><w:t>x</w:t></w:r></w:p></w:footnote></w:footnotes>"#,
            &parse_theme_fonts("<a:theme/>", None),
            &ImageMap::new(),
        );
        let format: &TextStyle = &notes[&2].runs[0].explicit;
        assert_eq!((format.underline, format.bold), (Some(true), None));
    }

    #[test]
    fn note_run_latin_theme_font_resolves_from_document_theme() {
        let theme_fonts: ThemeFonts = parse_theme_fonts(
            r#"<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:themeElements><a:fontScheme name="Office"><a:minorFont><a:latin typeface="Calibri"/></a:minorFont></a:fontScheme></a:themeElements></a:theme>"#,
            None,
        );
        let notes = parse_notes_xml(
            r#"<w:footnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:footnote w:id="2"><w:p><w:r><w:rPr><w:rFonts w:asciiTheme="minorHAnsi"/></w:rPr><w:t>note text</w:t></w:r></w:p></w:footnote></w:footnotes>"#,
            &theme_fonts,
            &ImageMap::new(),
        );

        assert_eq!(
            notes[&2].runs[0].explicit.font_family.as_deref(),
            Some("Calibri")
        );
    }
}
