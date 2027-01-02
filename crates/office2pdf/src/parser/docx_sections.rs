use crate::parser::xml_util::OOXML_XML_VERSION;
use std::collections::HashMap;
use std::io::{Read, Seek};

use crate::error::ConvertWarning;
use crate::ir::{
    Block, Color, ColumnLayout, EvenPageStories, FloatingTableFrame, FlowPage, FrameAlign,
    FrameAnchor, HFInline, HeaderFooter, HeaderFooterFrame, HeaderFooterParagraph,
    HeaderFooterPicture, HeaderFooterShape, HeaderFooterShapeContent, HorizontalRule, ImageData,
    InlineTextBox, Margins, PageNumbering, PageParity, PageSize, PositionedTab,
    PositionedTabAlignment, PositionedTabRelativeTo, Run, TabLeader, Table, TextBoxVerticalAlign,
    TextDirection, TextFrame, TextStyle, WordCompatibilityMode, WrapMode,
};

use super::automatic_colors::{resolve_automatic_colors_in, resolve_in_story_paragraph};
use super::contexts::{
    AnchorAxisPlacement, AnchorPlacement, BidiStyles, DocxConversionContext, DrawingMetadata,
    DrawingShapeContext, InlineGroupExtent, PictureCropContext, RelativeBoxSize, anchor_frame,
    anchor_frame_align, doc_pr_states_hidden, horizontal_rule, scan_relative_sizes,
    scan_story_bidi_paragraphs,
};
use super::lists::NumberingContext;
use super::media::{
    convert_text_box_content, describe_group, extract_drawing_image, inline_group_box,
    inline_picture_box,
};
use super::tables::convert_table;
use super::text::ThemeFonts;
use super::{
    DOC_DEFAULT_STYLE_ID, ImageMap, NumberingMap, ParagraphItem, ResolvedStyle, StyleMap,
    TaggedElement, extract_column_layout_from_section_property, extract_paragraph_style,
    extract_tab_stop_overrides, flatten_tracked_changes, get_paragraph_style_id, group_into_lists,
    hyperlink_runs, merge_paragraph_style, merge_text_style, read_zip_text, resolve_run_style,
    word_compatible_paragraph_space_after_pt,
};
use crate::parser::docx_story_scans;
use crate::parser::pptx::ThemeLineStyle;
use crate::parser::units::twips_to_pt;

/// A story can be reused on pages of different sizes. Keep its original
/// dimensions until the section selects it, including through inheritance.
#[derive(Debug, Default, Clone)]
struct StoryTemplate {
    content: HeaderFooter,
    relative: Vec<StoryBox>,
}

#[derive(Debug, Clone, Copy)]
struct StoryBox {
    target: StoryTarget,
    size: RelativeBoxSize,
    vertical_insets: f64,
}

#[derive(Debug, Clone, Copy)]
enum StoryTarget {
    Shape(usize),
    Paragraph(usize),
}

impl StoryTemplate {
    fn for_section(&self, page: PageSize, margins: Margins) -> HeaderFooter {
        let mut content = self.content.clone();
        for item in &self.relative {
            let frame = match item.target {
                StoryTarget::Shape(index) => &mut content.shapes[index].frame,
                StoryTarget::Paragraph(index) => {
                    let Some(frame) = content.paragraphs[index].frame.as_mut() else {
                        continue;
                    };
                    frame
                }
            };
            let (width, height) = item
                .size
                .resolve((page, margins), frame.text_clip_height.is_some());
            if let Some(width) = width {
                // Paragraph frames use the inner width. The box behind the
                // text has zero insets and paints across the full width.
                frame.width = Some((width - frame.inset_left - frame.inset_right).max(0.0));
            }
            if let Some(height) = height {
                frame.height = Some(height);
                frame.text_clip_height = Some((height - item.vertical_insets).max(0.0));
            }
            if let StoryTarget::Shape(index) = item.target {
                let shape = &mut content.shapes[index];
                shape.width = width.unwrap_or(shape.width);
                shape.height = height.unwrap_or(shape.height);
            }
        }
        content
    }
}

/// Parsed header/footer assets addressed by relationship ID.
#[derive(Default)]
pub(super) struct HeaderFooterAssets {
    headers: HashMap<String, StoryTemplate>,
    footers: HashMap<String, StoryTemplate>,
}

pub(super) struct SectionHeaderFooterInputs<'a> {
    pub(super) assets: &'a HeaderFooterAssets,
    /// The stories the previous section passes on.
    pub(super) inherited: &'a LinkedStories,
    /// Whether even pages show stories of their own (`w:evenAndOddHeaders`).
    pub(super) even_pages_differ: bool,
}

/// A section's headers and footers of every type, as the next section links to
/// them.
///
/// A section that omits a header or footer type links to the previous
/// section's story of that type, whether or not that section showed it: a
/// `first` story passes through a section without `w:titlePg` (issue #2224).
#[derive(Debug, Clone, Default)]
pub(super) struct LinkedStories {
    header: Option<StoryTemplate>,
    footer: Option<StoryTemplate>,
    first_header: Option<StoryTemplate>,
    first_footer: Option<StoryTemplate>,
    even_header: Option<StoryTemplate>,
    even_footer: Option<StoryTemplate>,
}

/// What a header or footer paragraph resolves its unstated paragraph
/// properties through.
///
/// A story's paragraphs take the same cascade the body's do, so the style map
/// has to be built — which needs the docx-rs parse — before the parts are
/// converted (issue #1195).
#[derive(Clone, Copy)]
pub(super) struct HeaderFooterStyleContext<'a> {
    /// The document's list definitions, for the tables and text boxes of a story.
    // TODO(#2893): a list paragraph of the story itself has no label yet.
    pub(super) numbering: &'a NumberingContext,
    pub(super) style_map: &'a StyleMap,
    pub(super) theme_fonts: &'a ThemeFonts,
    /// Whether `word/styles.xml` declares `w:docDefaults/w:pPrDefault`, which
    /// decides the `w:spacing w:after` an unstated gap falls back to
    /// (issue #1085).
    pub(super) paragraph_property_defaults_are_declared: bool,
    /// The document's compatibility mode, for the pictures in tables and text boxes.
    pub(super) word_compatibility_mode: WordCompatibilityMode,
}

#[derive(Clone, Copy)]
enum SimpleFieldKind {
    PageNumber,
    TotalPages,
}

#[derive(Clone, Copy)]
struct SimpleFieldMarker {
    preceding_runs: usize,
    cached_runs: usize,
    kind: SimpleFieldKind,
}

fn scan_header_footer_relationships(
    rels_xml: &str,
) -> (HashMap<String, String>, HashMap<String, String>) {
    let mut headers: HashMap<String, String> = HashMap::new();
    let mut footers: HashMap<String, String> = HashMap::new();

    for entry in crate::parser::xml_util::parse_relationships(rels_xml) {
        let Some(relationship_type) = entry.rel_type else {
            continue;
        };

        let full_path = if let Some(stripped) = entry.target.strip_prefix('/') {
            stripped.to_string()
        } else {
            format!("word/{}", entry.target)
        };

        if relationship_type.ends_with("/header") {
            headers.insert(entry.id, full_path);
        } else if relationship_type.ends_with("/footer") {
            footers.insert(entry.id, full_path);
        }
    }

    (headers, footers)
}

pub(super) fn build_header_footer_assets<R: Read + Seek>(
    archive: &mut zip::ZipArchive<R>,
    styles: HeaderFooterStyleContext<'_>,
    turned_extents_stay_upright: bool,
    warnings: &mut Vec<ConvertWarning>,
) -> HeaderFooterAssets {
    let rels_xml = match read_zip_text(archive, "word/_rels/document.xml.rels") {
        Some(xml) => xml,
        None => return HeaderFooterAssets::default(),
    };
    let (header_relationships, footer_relationships) = scan_header_footer_relationships(&rels_xml);
    // A header part declares no theme of its own, so its anchored shapes'
    // `<a:schemeClr>` fills borrow the document's (issue #961).
    let theme_xml: Option<String> = read_zip_text(archive, "word/theme/theme1.xml");
    let theme_colors: HashMap<String, Color> = theme_xml
        .as_deref()
        .map(crate::parser::drawingml::parse_theme_color_scheme)
        .unwrap_or_default();
    let theme_line_styles: Vec<ThemeLineStyle> = theme_xml
        .as_deref()
        .map(crate::parser::pptx::parse_theme_line_styles)
        .unwrap_or_default();
    let styles_xml: Option<String> = read_zip_text(archive, "word/styles.xml");
    let bidi_styles = BidiStyles::scan(styles_xml.as_deref());
    let mut assets = HeaderFooterAssets::default();

    for (relationship_id, path) in header_relationships {
        let Some(xml) = read_zip_text(archive, &path) else {
            continue;
        };
        let images = build_part_image_map(archive, &path, warnings);
        let bidi_paragraphs = scan_story_bidi_paragraphs(&xml, &bidi_styles);
        let simple_fields = scan_simple_fields(&xml);
        let horizontal_rules = scan_story_horizontal_rules(&xml);
        let Ok(header) = <docx_rs::Header as docx_rs::FromXML>::from_xml(xml.as_bytes()) else {
            continue;
        };
        let anchors = scan_hf_anchors(&xml, &theme_colors, &theme_line_styles);
        let parts = StoryParts {
            story_xml: &xml,
            styles_xml: styles_xml.as_deref(),
            theme_xml: theme_xml.as_deref(),
            turned_extents_stay_upright,
        };
        if let Some(converted) = convert_docx_header_with_context(
            &header,
            &images,
            StoryParagraphMetadata {
                bidi_paragraphs: &bidi_paragraphs,
                simple_fields: &simple_fields,
                horizontal_rules: &horizontal_rules,
            },
            parts,
            &anchors,
            styles,
        ) {
            assets.headers.insert(relationship_id, converted);
        }
    }

    for (relationship_id, path) in footer_relationships {
        let Some(xml) = read_zip_text(archive, &path) else {
            continue;
        };
        let images = build_part_image_map(archive, &path, warnings);
        let bidi_paragraphs = scan_story_bidi_paragraphs(&xml, &bidi_styles);
        let simple_fields = scan_simple_fields(&xml);
        let horizontal_rules = scan_story_horizontal_rules(&xml);
        let Ok(footer) = <docx_rs::Footer as docx_rs::FromXML>::from_xml(xml.as_bytes()) else {
            continue;
        };
        let anchors = scan_hf_anchors(&xml, &theme_colors, &theme_line_styles);
        let parts = StoryParts {
            story_xml: &xml,
            styles_xml: styles_xml.as_deref(),
            theme_xml: theme_xml.as_deref(),
            turned_extents_stay_upright,
        };
        if let Some(converted) = convert_docx_footer_with_context(
            &footer,
            &images,
            StoryParagraphMetadata {
                bidi_paragraphs: &bidi_paragraphs,
                simple_fields: &simple_fields,
                horizontal_rules: &horizontal_rules,
            },
            parts,
            &anchors,
            styles,
        ) {
            assets.footers.insert(relationship_id, converted);
        }
    }

    assets
}

fn scan_simple_fields(xml: &str) -> Vec<Vec<SimpleFieldMarker>> {
    let mut reader = quick_xml::Reader::from_str(xml);
    let mut paragraphs: Vec<Vec<SimpleFieldMarker>> = Vec::new();
    let mut paragraph_depth: usize = 0;
    let mut simple_field_depth: usize = 0;
    let mut direct_run_count: usize = 0;
    let mut fields: Vec<SimpleFieldMarker> = Vec::new();

    loop {
        match reader.read_event() {
            Ok(quick_xml::events::Event::Start(ref element)) => {
                match element.local_name().as_ref() {
                    b"p" => {
                        paragraph_depth += 1;
                        if paragraph_depth == 1 {
                            direct_run_count = 0;
                            fields.clear();
                        }
                    }
                    b"fldSimple" if paragraph_depth == 1 => {
                        if let Some(kind) = simple_field_kind(element) {
                            fields.push(SimpleFieldMarker {
                                preceding_runs: direct_run_count,
                                cached_runs: 0,
                                kind,
                            });
                        }
                        simple_field_depth += 1;
                    }
                    b"r" if paragraph_depth == 1 && simple_field_depth == 0 => {
                        direct_run_count += 1;
                    }
                    b"r" if paragraph_depth == 1 && simple_field_depth > 0 => {
                        if let Some(field) = fields.last_mut() {
                            field.cached_runs += 1;
                        }
                    }
                    _ => {}
                }
            }
            Ok(quick_xml::events::Event::Empty(ref element)) => {
                if element.local_name().as_ref() == b"fldSimple"
                    && paragraph_depth == 1
                    && let Some(kind) = simple_field_kind(element)
                {
                    fields.push(SimpleFieldMarker {
                        preceding_runs: direct_run_count,
                        cached_runs: 0,
                        kind,
                    });
                }
            }
            Ok(quick_xml::events::Event::End(ref element)) => match element.local_name().as_ref() {
                b"fldSimple" if paragraph_depth == 1 => {
                    simple_field_depth = simple_field_depth.saturating_sub(1);
                }
                b"p" if paragraph_depth > 0 => {
                    if paragraph_depth == 1 {
                        paragraphs.push(std::mem::take(&mut fields));
                    }
                    paragraph_depth -= 1;
                }
                _ => {}
            },
            Ok(quick_xml::events::Event::Eof) | Err(_) => break,
            _ => {}
        }
    }

    paragraphs
}

fn simple_field_kind(element: &quick_xml::events::BytesStart<'_>) -> Option<SimpleFieldKind> {
    let instruction = element
        .attributes()
        .flatten()
        .find(|attribute| attribute.key.local_name().as_ref() == b"instr")?
        .normalized_value(OOXML_XML_VERSION)
        .ok()?;
    let field_name = instruction.split_whitespace().next()?;
    if field_name.eq_ignore_ascii_case("page") {
        Some(SimpleFieldKind::PageNumber)
    } else if field_name.eq_ignore_ascii_case("numpages") {
        Some(SimpleFieldKind::TotalPages)
    } else {
        None
    }
}

/// The pictures that the relationships of `part_path` name, by relationship ID.
pub(super) fn build_part_image_map<R: Read + Seek>(
    archive: &mut zip::ZipArchive<R>,
    part_path: &str,
    warnings: &mut Vec<ConvertWarning>,
) -> ImageMap {
    let Some((directory, filename)) = part_path.rsplit_once('/') else {
        return ImageMap::new();
    };
    let relationships_path = format!("{directory}/_rels/{filename}.rels");
    let Some(relationships_xml) = read_zip_text(archive, &relationships_path) else {
        return ImageMap::new();
    };
    let mut relationships: Vec<(String, String)> = Vec::new();
    let mut reader = quick_xml::Reader::from_str(&relationships_xml);
    loop {
        match reader.read_event() {
            Ok(quick_xml::events::Event::Start(ref element))
            | Ok(quick_xml::events::Event::Empty(ref element))
                if element.local_name().as_ref() == b"Relationship" =>
            {
                let mut id: Option<String> = None;
                let mut target: Option<String> = None;
                let mut is_image: bool = false;
                for attribute in element.attributes().flatten() {
                    let Ok(value) = attribute.normalized_value(OOXML_XML_VERSION) else {
                        continue;
                    };
                    match attribute.key.local_name().as_ref() {
                        b"Id" => id = Some(value.to_string()),
                        b"Target" => target = Some(value.to_string()),
                        b"Type" => is_image = value.ends_with("/image"),
                        _ => {}
                    }
                }
                if is_image && let (Some(id), Some(target)) = (id, target) {
                    relationships.push((id, resolve_part_target(directory, &target)));
                }
            }
            Ok(quick_xml::events::Event::Eof) | Err(_) => break,
            _ => {}
        }
    }

    relationships
        .into_iter()
        .filter_map(|(id, path)| {
            let mut bytes: Vec<u8> = Vec::new();
            archive.by_name(&path).ok()?.read_to_end(&mut bytes).ok()?;
            let asset = super::image_assets::image_asset(&bytes, &id, warnings).or_else(|| {
                let (data, format) = crate::parser::metafile::decode_metafile(&bytes)?;
                Some(super::DocxImageAsset { data, format })
            })?;
            Some((id, asset))
        })
        .collect()
}

fn resolve_part_target(directory: &str, target: &str) -> String {
    let mut parts: Vec<&str> = if target.starts_with('/') {
        Vec::new()
    } else {
        directory
            .split('/')
            .filter(|part| !part.is_empty())
            .collect()
    };
    for part in target.trim_start_matches('/').split('/') {
        match part {
            "" | "." => {}
            ".." => {
                parts.pop();
            }
            _ => parts.push(part),
        }
    }
    parts.join("/")
}

/// The per-section values scanned out of `document.xml` directly.
///
/// Both are things docx-rs's `SectionProperty` does not carry in the form the
/// IR needs: the column layout it reports without the separator, and the page
/// numbering it reports without `w:fmt`.
#[derive(Debug, Clone, Default)]
pub(super) struct SectionOverrides {
    pub(super) column_layout: Option<ColumnLayout>,
    pub(super) page_numbering: Option<PageNumbering>,
    pub(super) page_borders: Option<crate::ir::PageBorders>,
    pub(super) line_numbering: Option<crate::ir::LineNumbering>,
    pub(super) vertical_alignment: Option<crate::ir::PageVerticalAlignment>,
    /// Whether the binding gutter lies above the text (`w:gutterAtTop`).
    pub(super) gutter_at_top: bool,
    /// Whether the lines in table cells follow the section's document grid.
    pub(super) line_grid_snaps_cell_lines: bool,
}

/// A section's page numbering with what its `w:type` asks of the first number.
///
/// Measured in Word for Mac 16.118.1 (issue #2916): an `oddPage` or `evenPage`
/// section raises its first number to the next odd or even one, a stated
/// `w:start` included. An empty page comes before it where the last page has a
/// number of that parity already, so that the two alternate. A document that
/// tells even pages from odd ones keeps them alternating at every restart too;
/// in any other, a restart takes the next page as it is.
pub(super) fn section_page_numbering(
    stated: Option<PageNumbering>,
    section_type: Option<docx_rs::SectionType>,
    is_first_section: bool,
    even_pages_differ: bool,
) -> Option<PageNumbering> {
    let wanted: Option<PageParity> = match section_type {
        Some(docx_rs::SectionType::EvenPage) => Some(PageParity::Even),
        Some(docx_rs::SectionType::OddPage) => Some(PageParity::Odd),
        _ => None,
    };
    let raised = |number: u32| -> u32 {
        match wanted {
            Some(parity) if parity != PageParity::of(number) => number.saturating_add(1),
            _ => number,
        }
    };
    let start: Option<u32> = stated.and_then(|numbering| numbering.start);
    if is_first_section {
        let first: u32 = raised(start.unwrap_or(1));
        if start.is_none() && first == 1 {
            return stated;
        }
        return Some(PageNumbering {
            start: Some(first),
            ..stated.unwrap_or_default()
        });
    }
    // A continuous section may join a page, whose number it leaves alone.
    let is_continuous: bool = section_type == Some(docx_rs::SectionType::Continuous);
    let start: Option<u32> = start.map(raised);
    let first_page_parity: Option<PageParity> = match start {
        Some(number) if even_pages_differ && !is_continuous => Some(PageParity::of(number)),
        Some(_) => None,
        None => wanted,
    };
    if start.is_none() && first_page_parity.is_none() {
        return stated;
    }
    Some(PageNumbering {
        start,
        first_page_parity,
        ..stated.unwrap_or_default()
    })
}

pub(super) fn build_flow_page_from_section(
    section_prop: &docx_rs::SectionProperty,
    elements: Vec<TaggedElement>,
    numberings: &NumberingMap,
    header_footer: SectionHeaderFooterInputs<'_>,
    overrides: SectionOverrides,
    styles: HeaderFooterStyleContext<'_>,
    warnings: &mut Vec<ConvertWarning>,
) -> (FlowPage, LinkedStories) {
    let (size, margins) = extract_page_setup(section_prop, overrides.gutter_at_top);
    let doc_default_style: Option<&ResolvedStyle> = styles.style_map.get(DOC_DEFAULT_STYLE_ID);
    let mut content = group_into_lists(elements, numberings);
    resolve_body_floating_table_positions(&mut content, &size, &margins);
    resolve_body_text_frame_positions(&mut content, &size, &margins);

    for block in &content {
        let charts: Vec<&crate::ir::Chart> = match block {
            Block::Chart(chart) => vec![chart],
            Block::DrawingGroup(group) => group
                .elements
                .iter()
                .filter_map(|element| match &element.kind {
                    crate::ir::FixedElementKind::Chart(chart) => Some(chart.as_ref()),
                    _ => None,
                })
                .collect(),
            _ => Vec::new(),
        };
        for chart in charts {
            let title = chart.title.as_deref().unwrap_or("untitled").to_string();
            warnings.push(ConvertWarning::FallbackUsed {
                format: "DOCX".to_string(),
                from: format!("chart ({title})"),
                to: "data table".to_string(),
            });
        }
    }

    if matches!(
        section_prop.section_type,
        Some(docx_rs::SectionType::NextColumn)
    ) {
        warnings.push(ConvertWarning::FallbackUsed {
            format: "DOCX".to_string(),
            from: "next-column section break".to_string(),
            to: "page-level section split".to_string(),
        });
    }

    let inherited: &LinkedStories = header_footer.inherited;
    let finish_header = |template: Option<StoryTemplate>| {
        template.map(|mut story| {
            let header = &mut story.content;
            header.distance_from_edge = Some(twips_to_pt(section_prop.page_margin.header));
            header.body_keeps_margin = section_prop.page_margin.top < 0;
            apply_doc_default_text_style(header, doc_default_style);
            resolve_hf_overlay_page_positions(header, &size, &margins, false);
            story
        })
    };
    let finish_footer = |template: Option<StoryTemplate>| {
        template.map(|mut story| {
            let footer = &mut story.content;
            footer.distance_from_edge = Some(twips_to_pt(section_prop.page_margin.footer));
            footer.body_keeps_margin = section_prop.page_margin.bottom < 0;
            apply_doc_default_text_style(footer, doc_default_style);
            resolve_hf_overlay_page_positions(footer, &size, &margins, true);
            story
        })
    };
    let assets: &HeaderFooterAssets = header_footer.assets;
    let linked = LinkedStories {
        header: finish_header(linked_header(
            section_prop.header_reference.as_ref(),
            section_prop.header.as_ref(),
            assets,
            styles,
            inherited.header.as_ref(),
        )),
        footer: finish_footer(linked_footer(
            section_prop.footer_reference.as_ref(),
            section_prop.footer.as_ref(),
            assets,
            styles,
            inherited.footer.as_ref(),
        )),
        first_header: finish_header(linked_header(
            section_prop.first_header_reference.as_ref(),
            section_prop.first_header.as_ref(),
            assets,
            styles,
            inherited.first_header.as_ref(),
        )),
        first_footer: finish_footer(linked_footer(
            section_prop.first_footer_reference.as_ref(),
            section_prop.first_footer.as_ref(),
            assets,
            styles,
            inherited.first_footer.as_ref(),
        )),
        even_header: finish_header(linked_header(
            section_prop.even_header_reference.as_ref(),
            section_prop.even_header.as_ref(),
            assets,
            styles,
            inherited.even_header.as_ref(),
        )),
        even_footer: finish_footer(linked_footer(
            section_prop.even_footer_reference.as_ref(),
            section_prop.even_footer.as_ref(),
            assets,
            styles,
            inherited.even_footer.as_ref(),
        )),
    };
    // A linked table or picture keeps its original page coordinates.
    // Resolve just the relative text boxes afresh on the selected copy.
    let select =
        |story: &Option<StoryTemplate>| story.as_ref().map(|s| s.for_section(size, margins));
    // `w:titlePg` shows the `first` stories on the section's first page. Where
    // none is linked, that page is blank: Word's references print no header or
    // footer there, not the default one (issue #2224).
    let first_header: Option<HeaderFooter> = section_prop
        .title_pg
        .then(|| select(&linked.first_header).unwrap_or_default());
    let first_footer: Option<HeaderFooter> = section_prop
        .title_pg
        .then(|| select(&linked.first_footer).unwrap_or_default());
    // `w:evenAndOddHeaders` does the same for the even pages (issue #2914).
    let even_pages: Option<EvenPageStories> =
        header_footer.even_pages_differ.then(|| EvenPageStories {
            header: select(&linked.even_header),
            footer: select(&linked.even_footer),
        });

    let flow_page = FlowPage {
        size,
        margins,
        content,
        header: select(&linked.header),
        footer: select(&linked.footer),
        first_header,
        first_footer,
        even_pages,
        page_numbering: overrides.page_numbering,
        page_borders: overrides.page_borders,
        line_numbering: overrides.line_numbering,
        vertical_alignment: overrides.vertical_alignment,
        columns: overrides
            .column_layout
            .or_else(|| extract_column_layout_from_section_property(section_prop)),
        line_grid_pitch: extract_line_grid_pitch(section_prop),
        line_grid_snaps_lines: line_grid_snaps_lines(section_prop),
        line_grid_snaps_cell_lines: overrides.line_grid_snaps_cell_lines,
    };
    (flow_page, linked)
}

/// Resolve floating table and picture anchors against the section that
/// defines the story. A linked later section must reuse these page-space
/// coordinates even when its body margins differ.
fn resolve_hf_overlay_page_positions(
    header_footer: &mut HeaderFooter,
    page_size: &PageSize,
    margins: &Margins,
    is_footer: bool,
) {
    let distance_from_edge: f64 = header_footer.distance_from_edge.unwrap_or(0.0);
    for element in &mut header_footer.shapes {
        let is_table: bool = match element.content {
            HeaderFooterShapeContent::Table(_) => true,
            HeaderFooterShapeContent::Picture(_) => false,
            HeaderFooterShapeContent::Shape(_) | HeaderFooterShapeContent::TextBox(_) => continue,
        };

        let frame: &mut HeaderFooterFrame = &mut element.frame;
        let (horizontal_origin, horizontal_available): (f64, f64) = frame
            .horizontal_anchor
            .page_span(page_size.width, margins.left, margins.right);
        frame.x = Some(
            horizontal_origin
                + frame.x.unwrap_or_else(|| {
                    hf_aligned_offset(
                        frame.horizontal_align,
                        horizontal_available,
                        frame.width.or(Some(element.width)),
                    )
                }),
        );
        frame.horizontal_anchor = FrameAnchor::Page;
        frame.horizontal_align = None;

        let (vertical_origin, vertical_available): (f64, f64) =
            frame
                .vertical_anchor
                .page_span(page_size.height, margins.top, margins.bottom);
        let requested_vertical_position: f64 = frame
            .y
            .map(|offset| vertical_origin + offset)
            .or_else(|| {
                frame.vertical_align.map(|alignment| {
                    vertical_origin
                        + hf_aligned_offset(
                            Some(alignment),
                            vertical_available,
                            frame.height.or(Some(element.height)),
                        )
                })
            })
            .unwrap_or(match frame.vertical_anchor {
                FrameAnchor::Page => 0.0,
                _ if is_footer => page_size.height - distance_from_edge - element.height,
                _ => distance_from_edge,
            });
        // Word clamps a header table placed above the page to the physical
        // page top, while footer positioning may legitimately extend below it.
        // A picture keeps the offset its anchor states.
        let vertical_position: f64 = if is_footer || !is_table {
            requested_vertical_position
        } else {
            requested_vertical_position.max(0.0)
        };
        if requested_vertical_position != vertical_position {
            tracing::debug!(
                requested_page_y_pt = requested_vertical_position,
                resolved_page_y_pt = vertical_position,
                "clamped header table to the page top"
            );
        }
        frame.y = Some(vertical_position);
        frame.vertical_anchor = FrameAnchor::Page;
        frame.vertical_align = None;
    }
}

fn hf_aligned_offset(align: Option<FrameAlign>, available: f64, extent: Option<f64>) -> f64 {
    let extent: f64 = extent.unwrap_or(0.0);
    match align {
        Some(FrameAlign::Center) => (available - extent) / 2.0,
        Some(FrameAlign::End) => available - extent,
        _ => 0.0,
    }
}

/// The section's document-grid line pitch in points (`<w:docGrid
/// w:linePitch>`, in twips). docx-rs keeps the fields private, so read them
/// through the type's serde representation.
fn extract_line_grid_pitch(section_prop: &docx_rs::SectionProperty) -> Option<f64> {
    let grid = section_prop.doc_grid.as_ref()?;
    let value = serde_json::to_value(grid).ok()?;
    let pitch_twips = value.get("linePitch")?.as_f64()?;
    (pitch_twips > 0.0).then(|| twips_to_pt(pitch_twips as i32))
}

/// Whether the section's grid snaps body lines to that pitch.
///
/// `w:type` decides, and its default value — what an omitted attribute means —
/// is `default`, which is ECMA-376's name for *no* grid. Word writes a bare
/// `<w:docGrid w:linePitch="360"/>` into ordinary Korean documents and then
/// lays them out with no grid at all: every Korean fixture in the business
/// corpus carries that element, and none of their line advances is a multiple
/// of 18pt (issue #518).
fn line_grid_snaps_lines(section_prop: &docx_rs::SectionProperty) -> bool {
    let Some(grid) = section_prop.doc_grid.as_ref() else {
        return false;
    };
    let Ok(value) = serde_json::to_value(grid) else {
        return false;
    };
    matches!(
        value.get("gridType").and_then(serde_json::Value::as_str),
        Some("lines" | "linesAndChars" | "snapToChars")
    )
}

fn convert_docx_header(
    header: &docx_rs::Header,
    images: &ImageMap,
    simple_fields: &[Vec<SimpleFieldMarker>],
    anchors: &[HfAnchorBox],
    styles: HeaderFooterStyleContext<'_>,
) -> Option<StoryTemplate> {
    convert_docx_header_with_context(
        header,
        images,
        StoryParagraphMetadata {
            bidi_paragraphs: &[],
            simple_fields,
            horizontal_rules: &[],
        },
        StoryParts::default(),
        anchors,
        styles,
    )
}

fn convert_docx_header_with_context(
    header: &docx_rs::Header,
    images: &ImageMap,
    paragraph_metadata: StoryParagraphMetadata<'_>,
    parts: StoryParts<'_>,
    anchors: &[HfAnchorBox],
    styles: HeaderFooterStyleContext<'_>,
) -> Option<StoryTemplate> {
    let mut story_children: Vec<StoryChild<'_>> = Vec::new();
    for child in &header.children {
        match child {
            docx_rs::HeaderChild::Paragraph(paragraph) => {
                story_children.push(StoryChild::Paragraph(paragraph))
            }
            docx_rs::HeaderChild::Table(table) => story_children.push(StoryChild::Table(table)),
            docx_rs::HeaderChild::StructuredDataTag(sdt) => {
                append_story_sdt_children(sdt, &mut story_children)
            }
        }
    }
    convert_story_children(
        story_children,
        images,
        paragraph_metadata,
        parts,
        anchors,
        styles,
    )
}

fn convert_docx_footer(
    footer: &docx_rs::Footer,
    images: &ImageMap,
    bidi_paragraphs: &[bool],
    simple_fields: &[Vec<SimpleFieldMarker>],
    anchors: &[HfAnchorBox],
    styles: HeaderFooterStyleContext<'_>,
) -> Option<StoryTemplate> {
    convert_docx_footer_with_context(
        footer,
        images,
        StoryParagraphMetadata {
            bidi_paragraphs,
            simple_fields,
            horizontal_rules: &[],
        },
        StoryParts::default(),
        anchors,
        styles,
    )
}

/// What the part scans read for each of a story's own paragraphs, indexed as
/// the story converts them.
struct StoryParagraphMetadata<'a> {
    bidi_paragraphs: &'a [bool],
    simple_fields: &'a [Vec<SimpleFieldMarker>],
    /// The horizontal rules each paragraph draws (issue #2251).
    horizontal_rules: &'a [Vec<HorizontalRule>],
}

/// The package parts used to convert header and footer tables, groups and text boxes.
#[derive(Clone, Copy, Default)]
struct StoryParts<'a> {
    story_xml: &'a str,
    styles_xml: Option<&'a str>,
    theme_xml: Option<&'a str>,
    /// See [`super::inline_picture::turned_extents_stay_upright`].
    turned_extents_stay_upright: bool,
}

/// The story and its tables share a picture cursor. The children of groups
/// on a paragraph line need independent cursors, just like anchored groups.
struct StoryContext {
    tables: DocxConversionContext,
    inline_groups: Option<Box<DocxConversionContext>>,
}

impl StoryContext {
    /// Consume the next drawing even for a field instruction or a cached result.
    /// Otherwise the next visible drawing can receive an earlier group's label.
    fn next_drawing(
        &self,
        images: &ImageMap,
        style_map: &StyleMap,
    ) -> (DrawingMetadata, Option<InlineTextBox>) {
        // Nested drawings use the group's or text box's own scan.
        let metadata = self.tables.picture_crops.next_drawing(true);
        let frame = if metadata.word_group
            && metadata.anchor.is_none()
            && let Some(groups) = self.inline_groups.as_deref()
            && let Some((Some(extent), mut content)) =
                StoryParts::next_group(groups, images, style_map)
        {
            describe_group(&mut content, &metadata.description);
            Some(inline_group_box(extent, content))
        } else {
            None
        };
        (metadata, frame)
    }
}

impl StoryParts<'_> {
    fn anchored_shapes(
        self,
        anchors: &[HfAnchorBox],
        images: &ImageMap,
        styles: HeaderFooterStyleContext<'_>,
        relative: &mut Vec<StoryBox>,
    ) -> Vec<HeaderFooterShape> {
        // Group paragraphs and drawings have separate cursors so they cannot
        // take the next table's scan entries. Share theme and style scans across groups.
        let mut context = None;
        hf_anchored_shapes(anchors, relative, || {
            let context = context.get_or_insert_with(|| {
                let groups = anchors
                    .iter()
                    .filter(|anchor| anchor.visible_in_story())
                    .filter_map(|anchor| anchor.group.clone());
                self.group_context(groups, styles)
            });
            let (_, content) = Self::next_group(context, images, styles.style_map)?;
            Some(HeaderFooterShapeContent::TextBox(
                crate::ir::HeaderFooterTextBox {
                    content,
                    padding: crate::ir::Insets::default(),
                    vertical_align: TextBoxVerticalAlign::Top,
                },
            ))
        })
    }

    fn group_context(
        self,
        groups: impl Iterator<Item = std::ops::Range<usize>>,
        styles: HeaderFooterStyleContext<'_>,
    ) -> DocxConversionContext {
        let xml = docx_story_scans::group_drawings(self.story_xml, groups);
        // Only txbxContent can give a group paragraphs, tables or nested runs.
        // Match the local name regardless of prefix. A false positive just runs
        // the full set of scans.
        if xml.contains("txbxContent") {
            return self.context(&xml, styles);
        }
        DocxConversionContext {
            drawing_shapes: DrawingShapeContext::from_xml_with_theme(Some(&xml), self.theme_xml),
            ..DocxConversionContext::for_header_footer_story("", None, None, styles)
        }
    }

    /// Read one complete group in drawing order (issues #3173 and #3175).
    fn next_group(
        context: &DocxConversionContext,
        images: &ImageMap,
        style_map: &StyleMap,
    ) -> Option<(Option<InlineGroupExtent>, Vec<Block>)> {
        let drawing = context.drawing_shapes.consume_wpg_drawing();
        // The outer drawing precedes any pictures in the children's own text boxes.
        context.drawing_shapes.consume_next();
        context.drawing_shapes.consume_canvas_image_offset();
        context.picture_crops.next_drawing(false);
        context.wraps.consume_next();
        let drawing = drawing?;
        let extent = drawing.inline_extent;
        let content =
            super::convert_wpg_drawing_blocks(drawing, images, &HashMap::new(), style_map, context);
        tracing::debug!(
            blocks = content.len(),
            inline = extent.is_some(),
            "parsed DOCX header/footer group"
        );
        // A fully transparent inline group still occupies its place between runs.
        (extent.is_some() || !content.is_empty()).then_some((extent, content))
    }

    fn story_context(self, styles: HeaderFooterStyleContext<'_>) -> StoryContext {
        let tables: String = docx_story_scans::story_tables(self.story_xml);
        let (pictures, groups) = PictureCropContext::from_story_xml(self.story_xml);
        StoryContext {
            tables: DocxConversionContext {
                picture_crops: pictures
                    .with_upright_turned_extents(self.turned_extents_stay_upright),
                ..self.context(&tables, styles)
            },
            inline_groups: (!groups.is_empty())
                .then(|| Box::new(self.group_context(groups.into_iter(), styles))),
        }
    }

    /// What the text box is converted with whose text stands at `content` in the story.
    fn text_box_context(
        self,
        content: Option<std::ops::Range<usize>>,
        styles: HeaderFooterStyleContext<'_>,
    ) -> DocxConversionContext {
        let content: String = content
            .map(|content| docx_story_scans::text_box_content(self.story_xml, content))
            .unwrap_or_default();
        self.context(&content, styles)
    }

    fn context(
        self,
        scanned_xml: &str,
        styles: HeaderFooterStyleContext<'_>,
    ) -> DocxConversionContext {
        let mut context = DocxConversionContext::for_header_footer_story(
            scanned_xml,
            self.styles_xml,
            self.theme_xml,
            styles,
        );
        context.picture_crops = context
            .picture_crops
            .with_upright_turned_extents(self.turned_extents_stay_upright);
        context
    }
}

fn convert_docx_footer_with_context(
    footer: &docx_rs::Footer,
    images: &ImageMap,
    paragraph_metadata: StoryParagraphMetadata<'_>,
    parts: StoryParts<'_>,
    anchors: &[HfAnchorBox],
    styles: HeaderFooterStyleContext<'_>,
) -> Option<StoryTemplate> {
    let mut story_children: Vec<StoryChild<'_>> = Vec::new();
    for child in &footer.children {
        match child {
            docx_rs::FooterChild::Paragraph(paragraph) => {
                story_children.push(StoryChild::Paragraph(paragraph))
            }
            docx_rs::FooterChild::Table(table) => story_children.push(StoryChild::Table(table)),
            docx_rs::FooterChild::StructuredDataTag(sdt) => {
                append_story_sdt_children(sdt, &mut story_children)
            }
        }
    }
    convert_story_children(
        story_children,
        images,
        paragraph_metadata,
        parts,
        anchors,
        styles,
    )
}

/// Both story types record relative dimensions against the shapes and
/// paragraphs that survive conversion, including those inside content controls.
fn convert_story_children(
    story_children: Vec<StoryChild<'_>>,
    images: &ImageMap,
    paragraph_metadata: StoryParagraphMetadata<'_>,
    parts: StoryParts<'_>,
    anchors: &[HfAnchorBox],
    styles: HeaderFooterStyleContext<'_>,
) -> Option<StoryTemplate> {
    let mut context = parts.story_context(styles);
    let hyperlinks: HashMap<String, String> = HashMap::new();
    let mut story = StoryTemplate::default();
    story.content.shapes = parts.anchored_shapes(anchors, images, styles, &mut story.relative);
    let mut source_to_rendered_paragraphs: Vec<usize> = Vec::new();
    let mut index: usize = 0;
    for child in story_children {
        let paragraph = match child {
            StoryChild::Table(table) => {
                story.content.shapes.push(convert_hf_table(
                    table,
                    story.content.paragraphs.len(),
                    images,
                    &hyperlinks,
                    styles.style_map,
                    &mut context.tables,
                ));
                continue;
            }
            StoryChild::Paragraph(paragraph) => paragraph,
        };
        source_to_rendered_paragraphs.push(story.content.paragraphs.len());
        let mut converted: HeaderFooterParagraph = convert_hf_paragraph(
            paragraph,
            images,
            paragraph_metadata
                .bidi_paragraphs
                .get(index)
                .copied()
                .unwrap_or(false),
            paragraph_metadata
                .simple_fields
                .get(index)
                .map(Vec::as_slice)
                .unwrap_or(&[]),
            styles,
            Some(&context),
            &mut story.content.shapes,
        );
        attach_story_horizontal_rule(
            &mut converted,
            paragraph_metadata
                .horizontal_rules
                .get(index)
                .map(Vec::as_slice)
                .unwrap_or(&[]),
        );
        let anchor_paragraph_index: usize = story.content.paragraphs.len();
        story.content.paragraphs.push(converted);
        append_hf_anchored_text_boxes(
            paragraph,
            anchor_paragraph_index,
            anchors
                .iter()
                .filter(|anchor| anchor.story_paragraph_index == Some(index)),
            images,
            styles,
            parts,
            &mut story,
        );
        index += 1;
    }
    remap_hf_shape_paragraph_indices(&mut story.content.shapes, &source_to_rendered_paragraphs);
    // A story that draws only a decorative banner has no paragraph worth
    // keeping but is still not empty (issue #961).
    if story.content.paragraphs.is_empty() && story.content.shapes.is_empty() {
        return None;
    }
    Some(story)
}

/// Give a header or footer paragraph whose only content is one horizontal
/// rule that rule, which is drawn on the paragraph's line as a body
/// paragraph's is (issue #2251).
fn attach_story_horizontal_rule(
    paragraph: &mut HeaderFooterParagraph,
    horizontal_rules: &[HorizontalRule],
) {
    let [rule] = horizontal_rules else {
        if !horizontal_rules.is_empty() {
            tracing::debug!(
                rules = horizontal_rules.len(),
                "story paragraph holds several horizontal rules; drawing none"
            );
        }
        return;
    };
    if !paragraph.elements.is_empty() {
        tracing::debug!("horizontal rule shares its story paragraph with content; drawing none");
    } else {
        paragraph.style.horizontal_rule = Some(Box::new(*rule));
    }
}

/// The horizontal rules each of a header or footer story's own paragraphs
/// draws, one entry per paragraph in the order the story converts them
/// (issue #2251).
///
/// docx-rs drops a rule's `v:rect`, and the body's run scan reads only a
/// `w:body`. A story's own paragraphs are its top-level ones, a content
/// control's included. A table's cell paragraphs convert with their table,
/// and a text box's or an `mc:Fallback` copy's not as story paragraphs, so
/// none of them takes an entry. A rule is a `v:rect` directly inside the
/// `w:pict` of one of the paragraph's runs; a deleted run draws none.
fn scan_story_horizontal_rules(xml: &str) -> Vec<Vec<HorizontalRule>> {
    let mut reader = quick_xml::Reader::from_str(xml);
    let mut paragraphs: Vec<Vec<HorizontalRule>> = Vec::new();
    // Open elements whose paragraphs or runs are not the story's own.
    let mut excluded_depth: usize = 0;
    let mut paragraph_depth: usize = 0;
    let mut depth: usize = 0;
    // The depth of the open `w:pict` of a story paragraph's run.
    let mut pict_depth: Option<usize> = None;
    let excludes = |name: &[u8]| {
        matches!(
            name,
            b"tbl" | b"txbxContent" | b"Fallback" | b"del" | b"moveFrom"
        )
    };
    loop {
        let (element, is_empty) = match reader.read_event() {
            Ok(quick_xml::events::Event::Start(element)) => (element, false),
            Ok(quick_xml::events::Event::Empty(element)) => (element, true),
            Ok(quick_xml::events::Event::End(element)) => {
                let name = element.local_name();
                if pict_depth == Some(depth) {
                    pict_depth = None;
                }
                depth = depth.saturating_sub(1);
                paragraph_depth -= usize::from(name.as_ref() == b"p" && paragraph_depth > 0);
                excluded_depth -= usize::from(excludes(name.as_ref()) && excluded_depth > 0);
                continue;
            }
            Ok(quick_xml::events::Event::Eof) | Err(_) => break,
            _ => continue,
        };
        let name = element.local_name();
        let is_own: bool = excluded_depth == 0;
        match name.as_ref() {
            b"p" if is_own && paragraph_depth == 0 => paragraphs.push(Vec::new()),
            b"pict" if is_own && paragraph_depth == 1 && !is_empty => {
                pict_depth = Some(depth + 1);
            }
            b"rect" if is_own && pict_depth == Some(depth) => {
                if let (Some(rule), Some(rules)) =
                    (horizontal_rule(&reader, &element), paragraphs.last_mut())
                {
                    rules.push(rule);
                }
            }
            _ => {}
        }
        if !is_empty {
            depth += 1;
            paragraph_depth += usize::from(name.as_ref() == b"p");
            excluded_depth += usize::from(excludes(name.as_ref()));
        }
    }
    paragraphs
}

/// `paragraphs_above` is how many paragraphs the story has above the table.
fn convert_hf_table(
    source_table: &docx_rs::Table,
    paragraphs_above: usize,
    images: &ImageMap,
    hyperlinks: &HashMap<String, String>,
    style_map: &StyleMap,
    conversion_context: &mut DocxConversionContext,
) -> HeaderFooterShape {
    let table = convert_table(
        source_table,
        images,
        hyperlinks,
        style_map,
        conversion_context,
        0,
    );
    let width_pt: f64 = table.column_widths.iter().sum();
    let height_pt: Option<f64> = table.rows.iter().try_fold(0.0, |height, row| {
        row.height
            .or(row.minimum_height)
            .map(|row_height| height + row_height)
    });
    let frame: HeaderFooterFrame = hf_table_frame(source_table, &table, width_pt, height_pt);
    let story_position: Option<usize> =
        (!table_is_positioned(source_table)).then_some(paragraphs_above);
    tracing::debug!(
        table_width_pt = width_pt,
        has_declared_height = height_pt.is_some(),
        story_position,
        "parsed DOCX header/footer table"
    );
    HeaderFooterShape {
        content: HeaderFooterShapeContent::Table(table),
        frame,
        width: width_pt,
        height: height_pt.unwrap_or_default(),
        behind_text: true,
        story_position,
    }
}

/// Whether a `w:tblpPr` positions the table outside its story's text flow.
/// Word ignores an empty one, as [`floating_table_frame`] does.
fn table_is_positioned(source_table: &docx_rs::Table) -> bool {
    serde_json::to_value(&source_table.property)
        .ok()
        .and_then(|properties| {
            properties
                .get("position")
                .and_then(serde_json::Value::as_object)
                .map(|position| !position.is_empty())
        })
        .unwrap_or(false)
}

/// The `w:tblpPr` frame of a body table, or `None` for a flow table.
/// `vertical_from_text_twips` are the frame's `w:topFromText` and
/// `w:bottomFromText`, which docx-rs does not read, from the story scan.
pub(super) fn floating_table_frame(
    source_table: &docx_rs::Table,
    table: &Table,
    vertical_from_text_twips: (Option<f64>, Option<f64>),
) -> Option<FloatingTableFrame> {
    let properties: serde_json::Value = serde_json::to_value(&source_table.property).ok()?;
    let position: &serde_json::Map<String, serde_json::Value> =
        properties.get("position")?.as_object()?;
    // Word ignores an empty tblpPr. Only a declared positioning attribute
    // makes this a floating table rather than an ordinary flow table.
    if position.is_empty() {
        return None;
    }
    let position_string =
        |key: &str| -> Option<&str> { position.get(key).and_then(serde_json::Value::as_str) };
    let position_twips = |key: &str| -> Option<f64> {
        position
            .get(key)
            .and_then(serde_json::Value::as_f64)
            .map(|twips| twips_to_pt(twips as i32))
    };
    let from_text_pt =
        |twips: Option<f64>| -> f64 { twips.map_or(0.0, |twips| twips / 20.0).max(0.0) };
    let horizontal_align = position_string("positionXAlignment")
        .and_then(frame_align)
        .or(match table.alignment {
            Some(crate::ir::Alignment::Center) => Some(FrameAlign::Center),
            Some(crate::ir::Alignment::Right) => Some(FrameAlign::End),
            _ => None,
        });

    Some(FloatingTableFrame {
        x: position_twips("positionX"),
        y: position_twips("positionY"),
        // Word's interoperability defaults differ from the schema defaults.
        horizontal_anchor: position_string("horizontalAnchor")
            .map(|value| frame_anchor(Some(value)))
            .unwrap_or(FrameAnchor::Text),
        vertical_anchor: position_string("verticalAnchor")
            .map(|value| frame_anchor(Some(value)))
            .unwrap_or(FrameAnchor::Margin),
        horizontal_align,
        vertical_align: position_string("positionYAlignment").and_then(frame_align),
        left_from_text: position_twips("leftFromText").unwrap_or(0.0).max(0.0),
        right_from_text: position_twips("rightFromText").unwrap_or(0.0).max(0.0),
        top_from_text: from_text_pt(vertical_from_text_twips.0),
        bottom_from_text: from_text_pt(vertical_from_text_twips.1),
        anchored_to_text: position_string("verticalAnchor") == Some("text"),
    })
}

/// The frame of a body paragraph whose `w:framePr` hangs it `w:y` below its
/// own place in the flow (`w:vAnchor="text"`), with a stated width and height
/// and text allowed beside it. Word lifts such a paragraph out of the flow;
/// docxide-pdf's Word-probed `paragraph_offset_frame` draws the same line, and
/// keeps the other text-anchored frames in the flow (issue #2231). The caller
/// fills in the content.
///
/// FIXME(unprobed height rule): `w:hRule` other than `exact` is taken as a
/// least height, as `atLeast` states; no Word reference probes a frame that
/// omits the rule.
pub(super) fn body_text_frame(frame: &docx_rs::FrameProperty) -> Option<TextFrame> {
    let y: i32 = frame.y.filter(|&y| y != 0)?;
    let width: u32 = frame.w.filter(|&width| width > 0)?;
    let height: u32 = frame.h.filter(|&height| height > 0)?;
    let hangs_below_text: bool = frame.v_anchor.as_deref() == Some("text")
        && frame.y_align.is_none()
        && !matches!(frame.wrap.as_deref(), Some("none" | "notBeside"));
    hangs_below_text.then(|| TextFrame {
        vertical_anchor: FrameAnchor::Text,
        y: twips_to_pt(y),
        height: twips_to_pt(height as i32),
        exact_height: frame.h_rule.as_deref() == Some("exact"),
        ..frame_box(frame, width)
    })
}

/// The box of a `w:framePr` frame at the top margin, `w:w` wide and as tall
/// as the paragraphs the caller fills in, for a group of empty paragraphs
/// whose frame Word lifts out of the flow. Word 2013 and later keep that box
/// though the paragraphs take no flow lines: its exports of docxide-pdf's
/// `empty-margin-frame-15-*` cases start the full-width table on the frame's
/// page one line lower per framed paragraph, where the compatibility-mode-14
/// exports leave the table at the top margin (issue #2231). A frame that
/// states no `w:vAnchor` is margin-anchored, as docxide-pdf's Word probe
/// found.
///
/// FIXME(unprobed frame offsets): only frames at the top margin itself, with
/// no `w:y` and no `w:yAlign`, have a Word reference.
pub(super) fn top_margin_frame_box(frame: &docx_rs::FrameProperty) -> Option<TextFrame> {
    let width: u32 = frame.w.filter(|&width| width > 0)?;
    let at_top_margin: bool = matches!(frame.v_anchor.as_deref(), None | Some("margin"))
        && frame.y.is_none_or(|y| y == 0)
        && frame.y_align.is_none();
    at_top_margin.then(|| frame_box(frame, width))
}

/// The frame of a body paragraph group, or table, that Word draws at a fixed
/// place on its page and keeps body text off the sides of: `w:wrap`
/// `notBeside` or `none`, `w:y` below the top of the page (`w:vAnchor`
/// `page`) or the top margin (`margin`, or no `w:vAnchor`, as docxide-pdf's
/// Word probe found). docxide-pdf's `lifted_frame` lifts the same frames, and
/// Word's export of its scraped `massachusetts_community_sanitation` draws
/// the letterhead in four of them and starts the letter below them (issue
/// #2231). A frame without `w:w` is as wide as its content. The caller fills
/// in the content.
///
/// TODO(vertically aligned fixed frames): a frame placed by `w:yAlign`, or
/// one without `w:w` placed by `w:xAlign`, needs its content's size to find
/// its place, and stays in the flow.
pub(super) fn fixed_text_frame(frame: &docx_rs::FrameProperty) -> Option<TextFrame> {
    let vertical_anchor: FrameAnchor = match frame.v_anchor.as_deref() {
        Some("page") => FrameAnchor::Page,
        None | Some("margin") => FrameAnchor::Margin,
        _ => return None,
    };
    let width: u32 = frame.w.unwrap_or(0);
    let placed: bool = matches!(frame.wrap.as_deref(), Some("none" | "notBeside"))
        && frame.y_align.is_none()
        && (width > 0 || frame.x_align.is_none());
    placed.then(|| TextFrame {
        vertical_anchor,
        y: frame.y.map(twips_to_pt).unwrap_or(0.0),
        height: frame.h.map_or(0.0, |height| twips_to_pt(height as i32)),
        exact_height: frame.h_rule.as_deref() == Some("exact"),
        text_below: true,
        ..frame_box(frame, width)
    })
}

/// A frame `width_twips` wide at its horizontal place, its top at the top
/// margin and no taller than its content.
fn frame_box(frame: &docx_rs::FrameProperty, width_twips: u32) -> TextFrame {
    TextFrame {
        content: Vec::new(),
        x: frame.x.map(twips_to_pt).unwrap_or(0.0),
        horizontal_anchor: frame_anchor(frame.h_anchor.as_deref()),
        // `w:xAlign` replaces `w:x`. `inside` and `outside` mirror on facing
        // pages, which a frame's section does not tell apart here.
        horizontal_align: frame.x_align.as_deref().and_then(|align| match align {
            "inside" => Some(FrameAlign::Start),
            "outside" => Some(FrameAlign::End),
            align => frame_align(align),
        }),
        vertical_anchor: FrameAnchor::Margin,
        y: 0.0,
        width: twips_to_pt(width_twips as i32),
        height: 0.0,
        exact_height: false,
        horizontal_space: frame.h_space.map(twips_to_pt).unwrap_or(0.0).max(0.0),
        vertical_space: frame.v_space.map(twips_to_pt).unwrap_or(0.0).max(0.0),
        text_below: false,
    }
}

/// Measure each body text frame's `x` from the text area's left edge, where
/// the renderer's `#place` starts. A text-anchored frame's `y` stays an
/// offset from its anchor, whose place in the flow is known only to layout;
/// a page-anchored one's is measured from the text area's top too, and it
/// becomes margin-anchored.
///
/// An empty frame's box at the top margin that lies wholly beside the text
/// area is dropped: no body text or table can meet it, and Word's export of
/// docxide-pdf's `empty-margin-frame-off-page` leaves the table after one at
/// the top margin.
///
/// TODO(text frames in multi-column sections): a frame's `#place` starts at
/// its column's left edge, which is the text area's only in the first column.
fn resolve_body_text_frame_positions(
    blocks: &mut Vec<Block>,
    page_size: &PageSize,
    margins: &Margins,
) {
    let text_width: f64 = (page_size.width - margins.left - margins.right).max(0.0);
    for block in blocks.iter_mut() {
        let Block::TextFrame(frame) = block else {
            continue;
        };
        let (origin, available): (f64, f64) =
            frame
                .horizontal_anchor
                .page_span(page_size.width, margins.left, margins.right);
        let offset: f64 = match frame.horizontal_align {
            Some(align) => hf_aligned_offset(Some(align), available, Some(frame.width)),
            None => frame.x,
        };
        frame.x = origin + offset - margins.left;
        frame.horizontal_anchor = FrameAnchor::Text;
        frame.horizontal_align = None;
        if frame.vertical_anchor == FrameAnchor::Page {
            frame.y -= margins.top;
            frame.vertical_anchor = FrameAnchor::Margin;
        }
    }
    blocks.retain(|block| {
        !matches!(block, Block::TextFrame(frame) if frame.vertical_anchor == FrameAnchor::Margin
            && !frame.text_below
            && (frame.x - frame.horizontal_space >= text_width
                || frame.x + frame.width + frame.horizontal_space <= 0.0))
    });
}

/// Measure each body floating table's offsets from the text area's top left,
/// where the renderer's `#place` starts. A text-anchored table's `y` stays an
/// offset from the top edge of its anchor paragraph, whose place in the flow
/// is known only to layout (issue #2236).
///
/// FIXME(unprobed vertical alignment on a text anchor): no Word reference
/// aligns a text-anchored table with `w:tblpYSpec`, and none of docxide-pdf's
/// 90 documents with a text-anchored `w:tblpPr` table does. Such a table is
/// aligned in the text area, as a margin-anchored one is.
fn resolve_body_floating_table_positions(
    blocks: &mut [Block],
    page_size: &PageSize,
    margins: &Margins,
) {
    for block in blocks {
        let Block::FloatingTable(floating_table) = block else {
            continue;
        };
        let frame: &mut FloatingTableFrame = &mut floating_table.frame;
        let width: f64 = floating_table.table.column_widths.iter().sum();
        let height: Option<f64> = floating_table
            .table
            .rows
            .iter()
            .try_fold(0.0, |height, row| {
                row.height.map(|row_height| height + row_height)
            });

        let (horizontal_origin, horizontal_available): (f64, f64) = frame
            .horizontal_anchor
            .page_span(page_size.width, margins.left, margins.right);
        let page_x: f64 = horizontal_origin
            + frame.x.unwrap_or_else(|| {
                hf_aligned_offset(frame.horizontal_align, horizontal_available, Some(width))
            });

        let (vertical_origin, vertical_available): (f64, f64) =
            frame
                .vertical_anchor
                .page_span(page_size.height, margins.top, margins.bottom);
        let page_y: f64 = frame
            .y
            .map(|offset| vertical_origin + offset)
            .or_else(|| {
                frame.vertical_align.map(|alignment| {
                    vertical_origin + hf_aligned_offset(Some(alignment), vertical_available, height)
                })
            })
            .unwrap_or(vertical_origin);

        // Typst's top-level `place` measures offsets from the text area's
        // origin. Resolve section anchors here so the renderer receives one
        // stable coordinate pair, including for over-wide aligned tables.
        if frame.y.is_none() && frame.vertical_align.is_some() {
            frame.anchored_to_text = false;
        }
        frame.x = Some(page_x - margins.left);
        frame.y = Some(page_y - margins.top);
        frame.horizontal_anchor = FrameAnchor::Text;
        frame.vertical_anchor = FrameAnchor::Text;
        frame.horizontal_align = None;
        frame.vertical_align = None;
    }
}

fn hf_table_frame(
    source_table: &docx_rs::Table,
    table: &crate::ir::Table,
    width_pt: f64,
    height_pt: Option<f64>,
) -> HeaderFooterFrame {
    let properties: serde_json::Value =
        serde_json::to_value(&source_table.property).unwrap_or_default();
    let position: Option<&serde_json::Value> = properties.get("position");
    let position_str = |key: &str| -> Option<&str> {
        position
            .and_then(|position| position.get(key))
            .and_then(serde_json::Value::as_str)
    };
    let position_twips = |key: &str| -> Option<f64> {
        position
            .and_then(|position| position.get(key))
            .and_then(serde_json::Value::as_f64)
            .map(twips_to_pt)
    };
    let horizontal_anchor: FrameAnchor = position_str("horizontalAnchor")
        .map(|value| frame_anchor(Some(value)))
        .unwrap_or(FrameAnchor::Margin);
    let vertical_anchor: FrameAnchor = position_str("verticalAnchor")
        .map(|value| frame_anchor(Some(value)))
        .unwrap_or(FrameAnchor::Text);
    let horizontal_align: Option<FrameAlign> = position_str("positionXAlignment")
        .and_then(frame_align)
        .or(match table.alignment {
            Some(crate::ir::Alignment::Center) => Some(FrameAlign::Center),
            Some(crate::ir::Alignment::Right) => Some(FrameAlign::End),
            _ => None,
        });

    HeaderFooterFrame {
        x: position_twips("positionX"),
        y: position_twips("positionY"),
        width: (width_pt > 0.0).then_some(width_pt),
        height: height_pt,
        horizontal_anchor,
        vertical_anchor,
        horizontal_align,
        vertical_align: position_str("positionYAlignment").and_then(frame_align),
        inset_left: 0.0,
        inset_right: 0.0,
        inset_top: 0.0,
        text_clip_height: None,
        bottom_offset: None,
        wraps_text: true,
        anchor_paragraph_index: None,
    }
}

fn frame_align(value: &str) -> Option<FrameAlign> {
    match value {
        "left" | "start" | "top" => Some(FrameAlign::Start),
        "center" => Some(FrameAlign::Center),
        "right" | "end" | "bottom" => Some(FrameAlign::End),
        _ => None,
    }
}

enum StoryChild<'a> {
    Paragraph(&'a docx_rs::Paragraph),
    Table(&'a docx_rs::Table),
}

// Crop cursors must see the same drawing order as the raw story scan, even
// though tables become overlays and paragraphs become a separate IR list.
fn append_story_sdt_children<'a>(
    sdt: &'a docx_rs::StructuredDataTag,
    children: &mut Vec<StoryChild<'a>>,
) {
    for child in &sdt.children {
        match child {
            docx_rs::StructuredDataTagChild::Paragraph(paragraph) => {
                children.push(StoryChild::Paragraph(paragraph))
            }
            docx_rs::StructuredDataTagChild::Table(table) => {
                children.push(StoryChild::Table(table))
            }
            docx_rs::StructuredDataTagChild::StructuredDataTag(nested) => {
                append_story_sdt_children(nested, children)
            }
            _ => {}
        }
    }
}

/// A section's header of one type: its own, else the one the section before it
/// links on.
///
/// No type stands in for another. A page whose own type is missing everywhere
/// has no header in Word, not the first-page or the even-page one
/// (issues #846, #2915).
fn linked_header(
    reference: Option<&docx_rs::HeaderReference>,
    own: Option<&(String, docx_rs::Header)>,
    assets: &HeaderFooterAssets,
    styles: HeaderFooterStyleContext<'_>,
    inherited: Option<&StoryTemplate>,
) -> Option<StoryTemplate> {
    reference
        .and_then(|reference| assets.headers.get(&reference.id).cloned())
        .or_else(|| {
            own.and_then(|(_relationship_id, header)| {
                convert_docx_header(header, &ImageMap::new(), &[], &[], styles)
            })
        })
        .or_else(|| inherited.cloned())
}

/// A section's footer of one type, under the same rule.
fn linked_footer(
    reference: Option<&docx_rs::FooterReference>,
    own: Option<&(String, docx_rs::Footer)>,
    assets: &HeaderFooterAssets,
    styles: HeaderFooterStyleContext<'_>,
    inherited: Option<&StoryTemplate>,
) -> Option<StoryTemplate> {
    reference
        .and_then(|reference| assets.footers.get(&reference.id).cloned())
        .or_else(|| {
            own.and_then(|(_relationship_id, footer)| {
                convert_docx_footer(footer, &ImageMap::new(), &[], &[], &[], styles)
            })
        })
        .or_else(|| inherited.cloned())
}

/// Resolve a header or footer's runs, and its empty paragraphs' marks, against
/// `w:docDefaults/w:rPrDefault`.
///
/// Header and footer parts are read from the archive before the stylesheet is,
/// so their runs were left with only the properties they state themselves and
/// fell through to the renderer's own defaults for everything else — Libertinus
/// Serif at 11pt where the document says Calibri at 10pt. Word resolves them
/// through the same run cascade as the body: a run that names a colour and a
/// size still takes the document's family, and the run holding nothing but a
/// tab still takes its size (issue #578).
///
/// This runs at page-build time rather than at parse time because that is the
/// first point where the style map exists.
fn apply_doc_default_text_style(
    header_footer: &mut HeaderFooter,
    doc_default_style: Option<&ResolvedStyle>,
) {
    let Some(doc_default_style) = doc_default_style else {
        return;
    };
    for paragraph in &mut header_footer.paragraphs {
        if let Some(mark) = paragraph.style.paragraph_mark_text_style.as_deref_mut() {
            *mark = merge_text_style(mark, Some(doc_default_style));
        }
        for element in &mut paragraph.elements {
            match element {
                HFInline::Run(run) => {
                    run.style = merge_text_style(&run.style, Some(doc_default_style));
                }
                HFInline::PageNumber(style) | HFInline::TotalPages(style) => {
                    *style = merge_text_style(style, Some(doc_default_style));
                }
                HFInline::Image(_) | HFInline::PositionedTab(_) => {}
            }
        }
    }
}

/// An inline picture stands in its line like a letter, in a run that has the style
/// the line's spacing is measured in (issue #2164).
fn hf_inline_picture(image: ImageData, run_style: &TextStyle) -> HFInline {
    let (Some(width), Some(height)) = (image.width, image.height) else {
        return HFInline::Image(image);
    };
    hf_inline_box(inline_picture_box(image, width, height), run_style)
}

fn hf_inline_box(frame: InlineTextBox, run_style: &TextStyle) -> HFInline {
    HFInline::Run(Run {
        text: String::new(),
        style: run_style.clone(),
        href: None,
        footnote: None,
        inline_box: Some(Box::new(frame)),
    })
}

/// Convert a docx-rs Paragraph into a HeaderFooterParagraph.
/// Detects PAGE/NUMPAGES field codes and keeps inline groups among the runs.
/// The pictures it anchors against the page or its margins are drawn in the
/// page overlay, so they go to `overlays` rather than into its lines
/// (issue #2327).
fn convert_hf_paragraph(
    paragraph: &docx_rs::Paragraph,
    images: &ImageMap,
    is_bidi: bool,
    simple_fields: &[SimpleFieldMarker],
    styles: HeaderFooterStyleContext<'_>,
    // `None` for a paragraph whose drawings have no entries in a scan of the story.
    context: Option<&StoryContext>,
    overlays: &mut Vec<HeaderFooterShape>,
) -> HeaderFooterParagraph {
    // A header paragraph resolves `w:pStyle` exactly as a body paragraph
    // does. It used to resolve none, so everything a style supplied — Word's
    // built-in Header style is centred, ruled off with a `w:pBdr`, declares
    // the running-head stops and sets 9pt — was dropped, and only `w:spacing
    // w:after` was patched back in through a lookup of its own (issue #1822).
    let resolved_style: Option<&ResolvedStyle> = get_paragraph_style_id(&paragraph.property)
        .and_then(|style_id| styles.style_map.get(style_id))
        .or_else(|| styles.style_map.get(DOC_DEFAULT_STYLE_ID));
    let explicit_style = extract_paragraph_style(&paragraph.property);
    let explicit_tab_overrides = extract_tab_stop_overrides(&paragraph.property.tabs);
    let mut style = merge_paragraph_style(
        &explicit_style,
        explicit_tab_overrides.as_deref(),
        resolved_style,
    );
    style.space_after = Some(style.space_after.unwrap_or_else(|| {
        word_compatible_paragraph_space_after_pt(styles.paragraph_property_defaults_are_declared)
    }));
    if is_bidi || paragraph.property.bidi == Some(true) {
        style.direction = Some(TextDirection::Rtl);
    }
    let mut elements: Vec<HFInline> = Vec::new();
    let overlays_before: usize = overlays.len();

    let mut processed_runs: usize = 0;
    // One for the whole paragraph: a w:fldChar field spans runs.
    let mut fields = OpenFields::default();
    let mut cached_runs_to_skip: usize = append_simple_fields(
        &mut fields,
        &mut elements,
        simple_fields,
        processed_runs,
        &TextStyle::default(),
    );
    // TODO(links of a story): only the pictures are read from the relationships of a
    // header or footer part, not the link targets, so the text is no link in the PDF.
    let items = flatten_tracked_changes(&paragraph.children)
        .into_iter()
        .flat_map(|item| match item {
            ParagraphItem::Hyperlink(hyperlink) => hyperlink_runs(hyperlink)
                .into_iter()
                .map(ParagraphItem::Run)
                .collect(),
            item => vec![item],
        });
    for child in items {
        match child {
            ParagraphItem::Run(run) => {
                if cached_runs_to_skip > 0 {
                    cached_runs_to_skip -= 1;
                    if let Some(story) = context {
                        for child in &run.children {
                            if matches!(child, docx_rs::RunChild::Drawing(_)) {
                                story.next_drawing(images, styles.style_map);
                            }
                        }
                    }
                    continue;
                }
                let run_style = resolve_run_style(
                    &run.run_property,
                    resolved_style,
                    styles.style_map,
                    styles.theme_fonts,
                );
                for run_child in &run.children {
                    let docx_rs::RunChild::Drawing(drawing) = run_child else {
                        read_hf_run_child(run_child, &run_style, &mut fields, &mut elements);
                        continue;
                    };
                    let (metadata, group) = context
                        .map(|story| story.next_drawing(images, styles.style_map))
                        .unwrap_or_default();
                    // A hidden picture is not drawn (issue #2299), nor is one that an
                    // instruction only names.
                    if metadata.hidden || fields.is_in_instruction() {
                        continue;
                    }
                    // Anchored groups already draw every member in their own frame.
                    if metadata.word_group && metadata.anchor.is_some() {
                        continue;
                    }
                    if let Some(frame) = group {
                        fields.put(&mut elements, hf_inline_box(frame, &run_style));
                        continue;
                    }
                    let Some(block) =
                        extract_drawing_image(drawing, images, WrapMode::None, None, &metadata)
                    else {
                        continue;
                    };
                    match block {
                        Block::Image(image) => {
                            fields.put(&mut elements, hf_inline_picture(image, &run_style));
                        }
                        Block::FloatingImage(image) => {
                            match metadata.anchor.as_ref().and_then(|anchor| {
                                Some((hf_picture_frame(&image.image, anchor)?, anchor))
                            }) {
                                Some((frame, anchor)) => {
                                    overlays.push(hf_picture_overlay(image.image, frame, anchor));
                                }
                                // TODO(#2414): a picture placed against its
                                // paragraph or line is still laid out in the
                                // story's lines.
                                None => fields.put(&mut elements, HFInline::Image(image.image)),
                            }
                        }
                        _ => {}
                    }
                }
                processed_runs += 1;
                cached_runs_to_skip += append_simple_fields(
                    &mut fields,
                    &mut elements,
                    simple_fields,
                    processed_runs,
                    &run_style,
                );
            }
            ParagraphItem::PageNum => {
                fields.put(&mut elements, HFInline::PageNumber(TextStyle::default()));
            }
            ParagraphItem::NumPages => {
                fields.put(&mut elements, HFInline::TotalPages(TextStyle::default()));
            }
            // Its runs stand in its place, above.
            ParagraphItem::Hyperlink(_) => {}
        }
    }

    // The fields that the paragraph never closed, so that their results are not lost.
    while !fields.0.is_empty() {
        fields.close(&mut elements);
    }

    // Word gives an empty paragraph a line of its own, sized from the
    // paragraph mark, and the header's height counts it (issue #2056). So does the
    // last line of any other where it holds nothing but tabs or spaces (issue
    // #2328). The mark resolves through the run cascade, as a body paragraph's does
    // (issue #1700).
    let is_line_break =
        |element: &HFInline| matches!(element, HFInline::Run(run) if run.text == "\n");
    let has_open_last_line: bool = elements
        .iter()
        .rev()
        .take_while(|element| !is_line_break(element))
        .all(|element| !element.counts_in_line_height());
    if has_open_last_line {
        style.paragraph_mark_text_style = Some(Box::new(resolve_run_style(
            &paragraph.property.run_property,
            resolved_style,
            styles.style_map,
            styles.theme_fonts,
        )));
    }
    // TODO(empty lines of flowed stories): Word gives every empty story paragraph
    // that line. Stories drawn as line boxes draw it; the other forms draw only
    // one that anchors a drawing (issue #2062).
    if elements.is_empty() {
        style.holds_anchored_drawing = overlays.len() > overlays_before;
    }

    HeaderFooterParagraph {
        border: style.border.as_deref().cloned(),
        border_space: style.border_space.as_deref().copied(),
        style,
        elements,
        sheet_section_is_rich: false,
        frame: extract_hf_frame(&paragraph.property),
    }
}

/// Where a story picture sits when both of its axes are placed against the
/// page, its margins or (horizontally) the story's one column, none of which
/// moves with the story's text. Word draws such a picture at its anchor and
/// lays the story's lines out without it (issue #2327). `None` for a picture
/// placed against its paragraph or line.
fn hf_picture_frame(image: &ImageData, anchor: &AnchorPlacement) -> Option<HeaderFooterFrame> {
    let placed = |axis: &AnchorAxisPlacement| -> Option<(FrameAnchor, Option<f64>)> {
        let reference: FrameAnchor = axis.reference?.on_page(true);
        if axis.align.is_some() {
            return Some((reference, None));
        }
        // TODO(positions in percent): the scan reads none, and such a picture stays inline.
        Some((reference, Some(axis.offset_pt?)))
    };
    let (horizontal_anchor, x) = placed(&anchor.horizontal)?;
    let (vertical_anchor, y) = placed(&anchor.vertical)?;
    if vertical_anchor == FrameAnchor::Text {
        return None;
    }
    Some(HeaderFooterFrame {
        x,
        y,
        width: Some(image.width?),
        height: Some(image.height?),
        horizontal_anchor,
        vertical_anchor,
        horizontal_align: anchor.horizontal.align.map(|align| align.on_page(true)),
        vertical_align: anchor.vertical.align.map(|align| align.on_page(true)),
        inset_left: 0.0,
        inset_right: 0.0,
        inset_top: 0.0,
        text_clip_height: None,
        bottom_offset: None,
        wraps_text: true,
        anchor_paragraph_index: None,
    })
}

/// The page overlay that draws a story picture at `frame`.
fn hf_picture_overlay(
    image: ImageData,
    frame: HeaderFooterFrame,
    anchor: &AnchorPlacement,
) -> HeaderFooterShape {
    let wrap_mode: WrapMode = anchor.wrap_mode();
    HeaderFooterShape {
        width: frame.width.unwrap_or_default(),
        height: frame.height.unwrap_or_default(),
        content: HeaderFooterShapeContent::Picture(HeaderFooterPicture {
            image,
            wrap_mode,
            wrap_distance: anchor.distance,
        }),
        frame,
        behind_text: wrap_mode == WrapMode::Behind,
        story_position: None,
    }
}

fn extract_hf_frame(property: &docx_rs::ParagraphProperty) -> Option<HeaderFooterFrame> {
    let frame = property.frame_property.as_ref()?;
    Some(HeaderFooterFrame {
        x: frame.x.map(twips_to_pt),
        y: frame.y.map(twips_to_pt),
        width: frame.w.map(|value| twips_to_pt(value as i32)),
        height: frame.h.map(|value| twips_to_pt(value as i32)),
        horizontal_anchor: frame_anchor(frame.h_anchor.as_deref()),
        vertical_anchor: frame_anchor(frame.v_anchor.as_deref()),
        horizontal_align: None,
        vertical_align: None,
        inset_left: 0.0,
        inset_right: 0.0,
        inset_top: 0.0,
        text_clip_height: None,
        bottom_offset: None,
        // A `w:framePr` frame states no wrapping mode of its own.
        wraps_text: true,
        anchor_paragraph_index: None,
    })
}

/// EMU per point (914400 EMU/inch / 72 pt/inch).
const EMU_PER_POINT: f64 = 12700.0;

/// `<a:bodyPr>`'s default left and right inset, 91440 EMU (ECMA-376 §20.1.2.2.5).
const DEFAULT_TEXT_INSET_PT: f64 = 7.2;

/// `<a:bodyPr>`'s default top and bottom inset, 45720 EMU.
const DEFAULT_VERTICAL_INSET_PT: f64 = 3.6;

/// One `<wp:anchor>` in a header or footer part: where its shape sits and how
/// big it is.
///
/// A header/footer story's anchored shapes never reach docx-rs' `Header`/
/// `Footer` model with their positioning intact, so the `wp:anchor` attributes
/// are scanned from the part directly and matched in order to the anchored
/// drawings of the story paragraph that holds them (issues #847, #2852).
#[derive(Debug, Clone, Default)]
struct HfAnchorBox {
    relative_size: RelativeBoxSize,
    width_pt: Option<f64>,
    height_pt: Option<f64>,
    horizontal: HfAnchorAxis,
    vertical: HfAnchorAxis,
    /// `<wps:bodyPr>` left and right insets in points. The #1219 / PR #1407
    /// footer states `lIns="254000"` — 20pt — so the text box's own padding is
    /// not optional detail here. The renderer keeps Writer's separate 0.15pt
    /// page-left text-origin seat out of this value so it cannot narrow the
    /// parsed text column (issue #1487).
    left_inset_pt: f64,
    right_inset_pt: f64,
    top_inset_pt: f64,
    bottom_inset_pt: f64,
    linked_story: bool,
    clip_text: bool,
    /// `<wp:anchor behindDoc="1">` — the shape sits under the story's other
    /// drawings; all of them sit under the page's body.
    behind_doc: bool,
    /// Top-level header/footer paragraph containing this drawing.
    story_paragraph_index: Option<usize>,
    /// The geometry and fill the anchor's `<wps:wsp>` declares, when it has
    /// any worth drawing (issue #961).
    shape: Option<crate::ir::Shape>,
    /// The whole `wpg:wgp` element. Its children use the group's local coordinates.
    group: Option<std::ops::Range<usize>>,
    /// What the shape says about its solid fill and its outline, resolved into
    /// `shape` when the anchor closes.
    fill: HfAnchorFill,
    line: HfAnchorLine,
    /// `<a:bodyPr anchor>`: where the text sits in the height of the box.
    vertical_align: TextBoxVerticalAlign,
    /// `<a:bodyPr wrap="none">` — the paragraph stays on one line and hangs
    /// out of the text column rather than breaking (issue #967).
    wraps_text: bool,
    /// `<wp:docPr hidden="1">` — Word draws neither the shape nor its text
    /// (issue #2299).
    hidden: bool,
    /// Where the content of the shape's `w:txbxContent` stands in the part.
    text_box_content: Option<std::ops::Range<usize>>,
}

/// The outline properties of an anchored shape, kept apart until all are read:
/// `<a:ln>` precedes the `<wps:style>` it falls back to.
#[derive(Debug, Clone, Default)]
struct HfAnchorLine {
    /// `<a:ln w>` in points, when positive.
    width_pt: Option<f64>,
    paint: HfPaint,
    /// `<a:lnRef idx>` and its colour; `idx="0"` references no line.
    reference: Option<(usize, Option<Color>)>,
}

/// The fill properties of an anchored shape. Gradients go straight to the shape.
#[derive(Debug, Clone, Default)]
struct HfAnchorFill {
    paint: HfPaint,
    /// `<a:fillRef>`'s colour; `idx="0"` references no fill.
    reference: Option<HfPaintColor>,
}

/// The `<a:solidFill>`, `<a:noFill>` or other paint a fill or a line states.
#[derive(Debug, Clone, Copy, Default)]
enum HfPaint {
    /// No paint is named, so the reference in `<wps:style>` decides.
    #[default]
    Unstated,
    /// `<a:noFill/>`.
    Nothing,
    /// A paint is named, of which the first colour is kept: `None` for a fill
    /// that is not solid.
    Painted(Option<HfPaintColor>),
}

#[derive(Debug, Clone, Copy)]
struct HfPaintColor {
    color: Color,
    opacity: Option<f64>,
}

/// The property whose colour is being read.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum HfColorTarget {
    Fill,
    FillReference,
    Line,
    LineReference,
}

impl HfAnchorLine {
    /// The outline Word paints, or `None` when it paints none.
    fn resolve(&self, theme_line_styles: &[ThemeLineStyle]) -> Option<crate::ir::BorderSide> {
        let color: Color = match self.paint {
            HfPaint::Painted(paint) => paint.map_or(Color::new(0, 0, 0), |paint| paint.color),
            HfPaint::Nothing => return None,
            HfPaint::Unstated => self.reference?.1?,
        };
        let theme_line: Option<&ThemeLineStyle> = self
            .reference
            .and_then(|(index, _)| theme_line_styles.get(index.checked_sub(1)?));
        let theme_width_pt: Option<f64> = theme_line
            .map(|line| line.width_emu as f64 / EMU_PER_POINT)
            .filter(|width| *width > 0.0);
        Some(crate::ir::BorderSide {
            width: self.width_pt.or(theme_width_pt).unwrap_or(0.75),
            color,
            style: crate::ir::BorderLineStyle::Solid,
            join: theme_line
                .and_then(|line| line.join)
                .unwrap_or(crate::ir::LineJoin::Round),
            cap: theme_line
                .and_then(|line| line.cap)
                .unwrap_or(crate::ir::LineCap::Flat),
        })
    }
}

#[derive(Debug, Clone, Default)]
struct HfAnchorAxis {
    relative_from: Option<String>,
    align: Option<crate::ir::FrameAlign>,
    offset_pt: Option<f64>,
}

impl HfAnchorAxis {
    /// What the position is measured from. Every value resolves to something,
    /// because a drawing with no frame loses its text (issue #2852).
    ///
    /// TODO(facing pages): `insideMargin` and `outsideMargin` swap on even
    /// pages, which a drawing's frame does not tell apart here. Neither does
    /// it tell an `inside` or `outside` alignment apart.
    fn reference(&self) -> FrameAnchor {
        self.relative_from
            .as_deref()
            .map(anchor_frame)
            .unwrap_or_default()
            .on_page(true)
    }
}

fn paints_fill(shape: &crate::ir::Shape) -> bool {
    shape.fill.is_some() || shape.gradient_fill.is_some() || shape.pattern_fill.is_some()
}

/// `<a:ln w>` in points; a zero width leaves the choice to the theme line.
fn line_width_pt(element: &quick_xml::events::BytesStart<'_>) -> Option<f64> {
    attribute_f64(element, b"w")
        .map(|width_emu| width_emu / EMU_PER_POINT)
        .filter(|width| *width > 0.0)
}

/// The theme line an `<a:lnRef>` picks, before its colour is read.
fn line_reference(element: &quick_xml::events::BytesStart<'_>) -> Option<(usize, Option<Color>)> {
    attribute_text(element, b"idx")
        .and_then(|index| index.parse::<usize>().ok())
        .filter(|index| *index > 0)
        .map(|index| (index, None))
}

impl HfAnchorBox {
    fn set_pattern(&mut self, pattern: Option<crate::ir::PatternFill>) {
        self.fill.paint = HfPaint::Painted(None);
        self.shape
            .get_or_insert_with(default_anchor_shape)
            .pattern_fill = pattern;
    }

    fn visible_in_story(&self) -> bool {
        !self.hidden && self.story_paragraph_index.is_some()
    }

    /// Store the colour the first time `target` names one.
    fn set_color(&mut self, target: HfColorTarget, color: Color, opacity: Option<f64>) {
        let painted = HfPaintColor { color, opacity };
        match target {
            HfColorTarget::Fill | HfColorTarget::Line => {
                let paint: &mut HfPaint = if target == HfColorTarget::Fill {
                    &mut self.fill.paint
                } else {
                    &mut self.line.paint
                };
                if let HfPaint::Painted(first) = paint {
                    first.get_or_insert(painted);
                }
            }
            HfColorTarget::FillReference => {
                self.fill.reference.get_or_insert(painted);
            }
            HfColorTarget::LineReference => {
                if let Some((_, first)) = &mut self.line.reference {
                    first.get_or_insert(color);
                }
            }
        }
    }

    /// Give the shape the solid fill and the outline it states or takes from
    /// its style references.
    ///
    /// A shape left with neither fill nor outline paints nothing in Word, but
    /// Typst strokes such a box in black by default, so it is dropped
    /// (issue #2691).
    fn resolve_paint(&mut self, theme_line_styles: &[ThemeLineStyle]) {
        let solid_fill: Option<HfPaintColor> = match self.fill.paint {
            HfPaint::Painted(paint) => paint,
            HfPaint::Nothing => None,
            HfPaint::Unstated => self.fill.reference,
        };
        if let Some(paint) = solid_fill
            && !self.shape.as_ref().is_some_and(paints_fill)
        {
            let shape: &mut crate::ir::Shape = self.shape.get_or_insert_with(default_anchor_shape);
            shape.fill = Some(paint.color);
            shape.opacity = paint.opacity;
        }
        match self.line.resolve(theme_line_styles) {
            Some(outline) => {
                self.shape.get_or_insert_with(default_anchor_shape).stroke = Some(outline);
            }
            None => self.shape = self.shape.take().filter(paints_fill),
        }
    }

    /// The one color that the shape is filled with.
    fn fill(&self) -> Option<Color> {
        self.shape.as_ref().and_then(|shape| shape.fill)
    }

    /// An anchor contributes its paint, text, or both. Record only items
    /// actually emitted, as skipped drawings have no corresponding frame.
    fn record_size(&self, relative: &mut Vec<StoryBox>, target: StoryTarget) {
        if self.relative_size.is_set() && self.text_box_content.is_some() {
            relative.push(StoryBox {
                target,
                size: self.relative_size,
                vertical_insets: self.top_inset_pt + self.bottom_inset_pt,
            });
        }
    }

    /// The frame of this drawing's text, whose column the box's own padding
    /// narrows and shifts.
    fn to_text_frame(&self, anchor_paragraph_index: usize) -> HeaderFooterFrame {
        HeaderFooterFrame {
            width: self
                .width_pt
                .map(|width| (width - self.left_inset_pt - self.right_inset_pt).max(0.0)),
            inset_left: self.left_inset_pt,
            inset_right: self.right_inset_pt,
            inset_top: self.top_inset_pt,
            // Only a box pinned to the bottom of its reference frame can
            // resolve this without knowing where the box itself landed.
            bottom_offset: (self.vertical_align == TextBoxVerticalAlign::Bottom
                && self.vertical.align == Some(crate::ir::FrameAlign::End))
            .then_some(self.bottom_inset_pt),
            anchor_paragraph_index: Some(anchor_paragraph_index),
            ..self.to_shape_frame()
        }
    }

    /// The frame of the drawing box itself: a shape is drawn against the box,
    /// so it takes the untouched extent (issue #961).
    fn to_shape_frame(&self) -> HeaderFooterFrame {
        HeaderFooterFrame {
            x: self.horizontal.offset_pt,
            y: self.vertical.offset_pt,
            width: self.width_pt,
            height: self.height_pt,
            horizontal_anchor: self.horizontal.reference(),
            vertical_anchor: self.vertical.reference(),
            horizontal_align: self.horizontal.align,
            vertical_align: self.vertical.align,
            inset_left: 0.0,
            inset_right: 0.0,
            inset_top: 0.0,
            text_clip_height: self
                .height_pt
                .filter(|_| self.clip_text)
                .map(|height| (height - self.top_inset_pt - self.bottom_inset_pt).max(0.0)),
            bottom_offset: None,
            wraps_text: self.wraps_text,
            anchor_paragraph_index: self.story_paragraph_index,
        }
    }
}

/// The anchored shapes a header or footer story draws.
///
/// A shape that carries no text still carries a fill, and a decorative banner
/// is nothing else: the invoice of #841 draws its two green wedges this way,
/// as one `a:custGeom` under an `a:gradFill` (issue #961). A shape in a cell is
/// drawn there, with its table.
fn hf_anchored_shapes(
    anchors: &[HfAnchorBox],
    relative: &mut Vec<StoryBox>,
    mut next_group: impl FnMut() -> Option<HeaderFooterShapeContent>,
) -> Vec<HeaderFooterShape> {
    anchors
        .iter()
        .filter(|anchor| anchor.visible_in_story())
        .filter_map(|anchor| {
            let content = match &anchor.group {
                Some(_) => next_group()?,
                None => HeaderFooterShapeContent::Shape(anchor.shape.clone()?),
            };
            Some((
                anchor,
                HeaderFooterShape {
                    content,
                    width: anchor.width_pt?,
                    height: anchor.height_pt?,
                    frame: anchor.to_shape_frame(),
                    behind_text: anchor.behind_doc,
                    story_position: None,
                },
            ))
        })
        .enumerate()
        .map(|(index, (anchor, shape))| {
            anchor.record_size(relative, StoryTarget::Shape(index));
            shape
        })
        .collect()
}

fn remap_hf_shape_paragraph_indices(
    shapes: &mut [HeaderFooterShape],
    source_to_rendered_paragraphs: &[usize],
) {
    for shape in shapes {
        shape.frame.anchor_paragraph_index = remap_hf_shape_paragraph_index(
            shape.frame.anchor_paragraph_index,
            source_to_rendered_paragraphs,
        );
    }
}

fn remap_hf_shape_paragraph_index(
    source_index: Option<usize>,
    source_to_rendered_paragraphs: &[usize],
) -> Option<usize> {
    source_index.and_then(|index| source_to_rendered_paragraphs.get(index).copied())
}

/// The framed paragraphs a paragraph's anchored text-box drawings contribute
/// to a header or footer story.
///
/// A `<wps:wsp>` in a header or footer produced nothing at all — neither its
/// fill nor the text in its `w:txbxContent` — because the story path reads
/// only inline runs and images. Its content is laid out as its own paragraphs,
/// placed by the `wp:anchor` beside it (issue #847). `anchors` are the ones
/// scanned from this paragraph, and `anchor_paragraph_index` is its place among
/// the story's converted paragraphs.
///
/// A box that holds a table goes to `shapes` instead, whole: its paragraphs and
/// tables follow one another inside it (issue #2932).
fn append_hf_anchored_text_boxes<'a>(
    paragraph: &docx_rs::Paragraph,
    anchor_paragraph_index: usize,
    mut anchors: impl Iterator<Item = &'a HfAnchorBox>,
    images: &ImageMap,
    styles: HeaderFooterStyleContext<'_>,
    parts: StoryParts<'_>,
    story: &mut StoryTemplate,
) {
    for child in &paragraph.children {
        let docx_rs::ParagraphChild::Run(run) = child else {
            continue;
        };
        for run_child in &run.children {
            let docx_rs::RunChild::Drawing(drawing) = run_child else {
                continue;
            };
            // Every anchored drawing consumes one scanned anchor, and an inline
            // one has none, so an image beside a shape does not shift the shape
            // onto the wrong box.
            if hf_drawing_is_inline(drawing) {
                continue;
            }
            let anchor = anchors
                .next()
                .filter(|anchor| !anchor.hidden && anchor.group.is_none());
            let Some(docx_rs::DrawingData::TextBox(text_box)) = &drawing.data else {
                continue;
            };
            let Some(anchor) = anchor else {
                continue;
            };
            if text_box
                .children
                .iter()
                .any(|child| matches!(child, docx_rs::TextBoxContentChild::Table(_)))
            {
                if let Some(shape) = convert_hf_text_box(text_box, anchor, images, styles, parts) {
                    anchor.record_size(
                        &mut story.relative,
                        StoryTarget::Shape(story.content.shapes.len()),
                    );
                    story.content.shapes.push(shape);
                }
                continue;
            }
            let frame: HeaderFooterFrame = anchor.to_text_frame(anchor_paragraph_index);
            for text_box_child in &text_box.children {
                let docx_rs::TextBoxContentChild::Paragraph(inner) = text_box_child else {
                    continue;
                };
                // No picture resolves without an image map, so none is
                // anchored here.
                let mut converted = convert_hf_paragraph(
                    inner,
                    &ImageMap::new(),
                    false,
                    &[],
                    styles,
                    None,
                    &mut Vec::new(),
                );
                if !hf_paragraph_carries_text(&converted) {
                    continue;
                }
                resolve_in_story_paragraph(&mut converted, anchor.fill());
                converted.frame = Some(frame.clone());
                let index = story.content.paragraphs.len();
                anchor.record_size(&mut story.relative, StoryTarget::Paragraph(index));
                story.content.paragraphs.push(converted);
            }
        }
    }
}

/// The text box of one anchored drawing with everything in it.
fn convert_hf_text_box(
    text_box: &docx_rs::TextBox,
    anchor: &HfAnchorBox,
    images: &ImageMap,
    styles: HeaderFooterStyleContext<'_>,
    parts: StoryParts<'_>,
) -> Option<HeaderFooterShape> {
    let conversion_context: DocxConversionContext =
        parts.text_box_context(anchor.text_box_content.clone(), styles);
    let hyperlinks: HashMap<String, String> = HashMap::new();
    let mut content: Vec<Block> = convert_text_box_content(
        text_box,
        images,
        &hyperlinks,
        styles.style_map,
        &conversion_context,
    );
    resolve_automatic_colors_in(&mut content, anchor.fill());
    tracing::debug!(
        blocks = content.len(),
        "parsed DOCX header/footer text box with a table"
    );
    Some(HeaderFooterShape {
        content: HeaderFooterShapeContent::TextBox(crate::ir::HeaderFooterTextBox {
            content,
            padding: crate::ir::Insets {
                top: anchor.top_inset_pt,
                right: anchor.right_inset_pt,
                bottom: anchor.bottom_inset_pt,
                left: anchor.left_inset_pt,
            },
            vertical_align: anchor.vertical_align,
        }),
        width: anchor.width_pt?,
        height: anchor.height_pt?,
        frame: anchor.to_shape_frame(),
        behind_text: anchor.behind_doc,
        story_position: None,
    })
}

/// Whether a drawing sits in its line of text as a `wp:inline`. docx-rs keeps
/// no position for a drawing it does not read, which counts as anchored.
fn hf_drawing_is_inline(drawing: &docx_rs::Drawing) -> bool {
    let position_type = match &drawing.data {
        Some(docx_rs::DrawingData::Pic(picture)) => picture.position_type,
        Some(docx_rs::DrawingData::TextBox(text_box)) => text_box.position_type,
        None => return false,
    };
    position_type == docx_rs::DrawingPositionType::Inline
}

/// Whether a converted story paragraph carries any text or inline picture, so an empty
/// `w:txbxContent` line does not place a blank frame on the page.
fn hf_paragraph_carries_text(paragraph: &HeaderFooterParagraph) -> bool {
    paragraph.elements.iter().any(|element| match element {
        crate::ir::HFInline::Run(run) => run.inline_box.is_some() || !run.text.trim().is_empty(),
        _ => true,
    })
}

/// A shape with nothing stated yet: a plain rectangle with no fill, which the
/// geometry and fill handlers then fill in.
fn default_anchor_shape() -> crate::ir::Shape {
    crate::ir::Shape {
        kind: crate::ir::ShapeKind::Rectangle,
        fill: None,
        gradient_fill: None,
        pattern_fill: None,
        stroke: None,
        rotation_deg: None,
        opacity: None,
        stroke_opacity: None,
        shadow: None,
        top_bevel: None,
        description: Default::default(),
    }
}

/// Read a DOCX shape's `<a:gradFill>` stops and angle, resolving each scheme
/// colour against the document theme. Shared by story anchors and WPG shapes.
///
/// The reader is positioned just after the start tag and is consumed through
/// the matching end tag either way, so a gradient this cannot express still
/// leaves the caller's scan in step. `None` when fewer than two stops resolve
/// — one stop is not a gradient, and zero is not a fill.
pub(in crate::parser) fn parse_docx_shape_gradient(
    reader: &mut quick_xml::Reader<&[u8]>,
    theme_colors: &HashMap<String, Color>,
) -> Option<crate::ir::GradientFill> {
    let scheme = crate::parser::drawingml::SchemeColors {
        colors: theme_colors,
        aliases: &HashMap::new(),
    };
    let mut gradient = crate::parser::drawingml::parse_gradient_fill(reader, &scheme)?;
    gradient.angle = gradient.angle.rem_euclid(360.0);
    (gradient.stops.len() >= 2).then_some(gradient)
}

fn attribute_f64(element: &quick_xml::events::BytesStart<'_>, name: &[u8]) -> Option<f64> {
    element
        .attributes()
        .flatten()
        .find(|attribute| attribute.key.local_name().as_ref() == name)
        .and_then(|attribute| {
            std::str::from_utf8(attribute.value.as_ref())
                .ok()?
                .trim()
                .parse::<f64>()
                .ok()
        })
}

fn attribute_text(element: &quick_xml::events::BytesStart<'_>, name: &[u8]) -> Option<String> {
    element
        .attributes()
        .flatten()
        .find(|attribute| attribute.key.local_name().as_ref() == name)
        .and_then(|attribute| {
            std::str::from_utf8(attribute.value.as_ref())
                .ok()
                .map(str::to_owned)
        })
}

/// Read a `<wps:bodyPr>`'s padding, bottom-seating and wrap mode onto the
/// anchor being scanned.
fn read_body_insets(element: &quick_xml::events::BytesStart<'_>, anchor: Option<&mut HfAnchorBox>) {
    let Some(anchor) = anchor else {
        return;
    };
    let inset = |name: &[u8]| -> Option<f64> {
        element
            .attributes()
            .flatten()
            .find(|attribute| attribute.key.local_name().as_ref() == name)
            .and_then(|attribute| {
                std::str::from_utf8(attribute.value.as_ref())
                    .ok()?
                    .trim()
                    .parse::<f64>()
                    .ok()
            })
            .map(|emu| emu / EMU_PER_POINT)
    };
    // ECMA-376's defaults when the attribute is absent.
    anchor.left_inset_pt = inset(b"lIns").unwrap_or(DEFAULT_TEXT_INSET_PT);
    anchor.right_inset_pt = inset(b"rIns").unwrap_or(DEFAULT_TEXT_INSET_PT);
    anchor.top_inset_pt = inset(b"tIns").unwrap_or(DEFAULT_VERTICAL_INSET_PT);
    anchor.bottom_inset_pt = inset(b"bIns").unwrap_or(DEFAULT_VERTICAL_INSET_PT);
    anchor.vertical_align = match attribute_text(element, b"anchor").as_deref() {
        Some("b") => TextBoxVerticalAlign::Bottom,
        Some("ctr") => TextBoxVerticalAlign::Center,
        _ => TextBoxVerticalAlign::Top,
    };
    anchor.wraps_text = !element.attributes().flatten().any(|attribute| {
        attribute.key.local_name().as_ref() == b"wrap" && attribute.value.as_ref() == b"none"
    });
}

/// Scan a header or footer part for its `<wp:anchor>` boxes, in document order.
fn scan_hf_anchors(
    xml: &str,
    theme_colors: &HashMap<String, Color>,
    theme_line_styles: &[ThemeLineStyle],
) -> Vec<HfAnchorBox> {
    use quick_xml::events::Event;

    let mut reader = quick_xml::Reader::from_str(xml);
    let mut anchors: Vec<HfAnchorBox> = Vec::new();
    let sizes = scan_relative_sizes(xml);
    let links = super::contexts::linked_text_box_ids(xml);
    let mut current: Option<HfAnchorBox> = None;
    // Which of the two `<wp:positionH>`/`<wp:positionV>` subtrees the scan is
    // inside, so `<wp:align>` and `<wp:posOffset>` land on the right axis.
    let mut axis: Option<bool> = None; // Some(true) = horizontal
    let mut next_story_paragraph_index: usize = 0;
    let mut story_paragraph_index: Option<usize> = None;
    let mut table_depth: usize = 0;
    let mut line_depth: usize = 0;
    let mut color_target: Option<HfColorTarget> = None;
    let mut in_shape_properties: bool = false;
    // Only the anchor's own `wp:docPr`, which precedes its graphic, decides
    // whether it is hidden; a drawing nested in its text box has another.
    let mut reads_doc_pr: bool = false;
    let empty_color_aliases: HashMap<String, String> = HashMap::new();
    let scheme = crate::parser::drawingml::SchemeColors {
        colors: theme_colors,
        aliases: &empty_color_aliases,
    };
    loop {
        let start = reader.buffer_position() as usize;
        match reader.read_event() {
            Ok(Event::Start(ref element)) => match element.local_name().as_ref() {
                b"tbl" => table_depth += 1,
                b"p" if current.is_none() && table_depth == 0 => {
                    story_paragraph_index = Some(next_story_paragraph_index);
                    next_story_paragraph_index += 1;
                }
                b"anchor" => {
                    let behind_doc = element.attributes().flatten().any(|attribute| {
                        attribute.key.local_name().as_ref() == b"behindDoc"
                            && matches!(attribute.value.as_ref(), b"1" | b"true")
                    });
                    current = Some(HfAnchorBox {
                        relative_size: sizes.get(&start).copied().unwrap_or_default(),
                        behind_doc,
                        story_paragraph_index,
                        // Only `wrap="none"` turns wrapping off, so a box that
                        // states nothing wraps (issue #967).
                        wraps_text: true,
                        ..HfAnchorBox::default()
                    });
                    reads_doc_pr = true;
                }
                b"docPr" if std::mem::take(&mut reads_doc_pr) => {
                    if let Some(anchor) = current.as_mut() {
                        anchor.hidden = doc_pr_states_hidden(element);
                    }
                }
                b"positionH" | b"positionV" => {
                    let horizontal = element.local_name().as_ref() == b"positionH";
                    axis = Some(horizontal);
                    let relative_from: Option<String> = attribute_text(element, b"relativeFrom");
                    if let Some(anchor) = current.as_mut() {
                        let target = if horizontal {
                            &mut anchor.horizontal
                        } else {
                            &mut anchor.vertical
                        };
                        target.relative_from = relative_from;
                    }
                }
                b"txbx" => {
                    if let Some(anchor) = current.as_mut() {
                        anchor.linked_story =
                            links.contains(&super::contexts::text_box_id(element));
                    }
                }
                // The text of a box has pictures with extents, lines and fills
                // of their own, and its paragraphs are not the story's.
                b"txbxContent" => {
                    let name = element.name().to_owned();
                    let Ok(content) = reader.read_to_end(quick_xml::name::QName(name.as_ref()))
                    else {
                        break;
                    };
                    if let Some(anchor) = current.as_mut() {
                        anchor.text_box_content =
                            Some(content.start as usize..content.end as usize);
                    }
                }
                // `a14:hiddenLine` and `a14:hiddenFill` keep the colours of a line
                // and a fill that the shape does not show.
                b"extLst" => {
                    let name = element.name().to_owned();
                    if reader
                        .read_to_end(quick_xml::name::QName(name.as_ref()))
                        .is_err()
                    {
                        break;
                    }
                }
                b"ln" => {
                    line_depth += 1;
                    if let Some(anchor) = current.as_mut() {
                        anchor.line.width_pt = line_width_pt(element);
                    }
                }
                b"lnRef" => {
                    color_target = Some(HfColorTarget::LineReference);
                    if let Some(anchor) = current.as_mut() {
                        anchor.line.reference = line_reference(element);
                    }
                }
                b"fillRef" if attribute_f64(element, b"idx") > Some(0.0) => {
                    color_target = Some(HfColorTarget::FillReference);
                }
                // A member's fill, line or text never belongs to the anchor itself.
                b"wgp" => {
                    if reader.read_to_end(element.name()).is_err() {
                        break;
                    }
                    if let Some(anchor) = current.as_mut() {
                        anchor.group = Some(start..reader.buffer_position() as usize);
                    }
                }
                b"spPr" => in_shape_properties = true,
                b"prstGeom" => {
                    let preset: Option<String> = attribute_text(element, b"prst");
                    if matches!(preset.as_deref(), Some("line" | "straightConnector1"))
                        && let Some(anchor) = current.as_mut()
                    {
                        let width: f64 = anchor.width_pt.unwrap_or(0.0);
                        let height: f64 = anchor.height_pt.unwrap_or(0.0);
                        anchor.shape.get_or_insert_with(default_anchor_shape).kind =
                            crate::ir::ShapeKind::Line {
                                x1: 0.0,
                                y1: 0.0,
                                x2: width,
                                y2: height,
                                head_end: crate::ir::ArrowHead::None,
                                tail_end: crate::ir::ArrowHead::None,
                            };
                    }
                }
                b"noFill" if line_depth > 0 => {
                    if let Some(anchor) = current.as_mut() {
                        anchor.line.paint = HfPaint::Nothing;
                    }
                }
                b"solidFill" | b"gradFill" | b"pattFill" if line_depth > 0 => {
                    color_target = Some(HfColorTarget::Line);
                    if let Some(anchor) = current.as_mut() {
                        anchor.line.paint = HfPaint::Painted(None);
                    }
                }
                b"solidFill" if in_shape_properties => {
                    color_target = Some(HfColorTarget::Fill);
                    if let Some(anchor) = current.as_mut() {
                        anchor.fill.paint = HfPaint::Painted(None);
                    }
                }
                b"noFill" if in_shape_properties => {
                    if let Some(anchor) = current.as_mut() {
                        anchor.fill.paint = HfPaint::Nothing;
                    }
                }
                b"pattFill" if in_shape_properties => {
                    let pattern =
                        crate::parser::drawingml::parse_pattern_fill(&mut reader, element, &scheme);
                    if let Some(anchor) = current.as_mut() {
                        anchor.set_pattern(pattern);
                    }
                }
                // TODO(picture and group fills): both override the style's fill.
                b"blipFill" | b"grpFill" if in_shape_properties => {
                    if let Some(anchor) = current.as_mut() {
                        anchor.fill.paint = HfPaint::Painted(None);
                    }
                }
                name if crate::parser::drawingml::is_color_element(name)
                    && color_target.is_some() =>
                {
                    let parsed = crate::parser::drawingml::parse_color_from_start(
                        &mut reader,
                        element,
                        &scheme,
                    );
                    if let (Some(anchor), Some(target), Some(color)) =
                        (current.as_mut(), color_target, parsed.color)
                    {
                        anchor.set_color(target, color, parsed.alpha);
                    }
                }
                b"bodyPr" => {
                    read_body_insets(element, current.as_mut());
                    if let Some(anchor) = current.as_mut() {
                        anchor.clip_text = super::contexts::read_fixed_text_box(&mut reader)
                            && !anchor.linked_story;
                    }
                }
                // Geometry and paint are independent in `wps:spPr`. Geometry
                // defaults to a rectangle. A fill or an outline makes it visible.
                // `<a:xfrm rot>` is in 60000ths of a degree. The footer band
                // of #841 is the header's wedge at `rot="10800000"` — 180
                // degrees — so dropping it mirrors the band (issue #961).
                b"xfrm" => {
                    let rotation: Option<f64> = attribute_f64(element, b"rot")
                        .map(|raw| (raw / 60_000.0).rem_euclid(360.0))
                        .filter(|degrees| *degrees != 0.0);
                    if let Some(anchor) = current.as_mut()
                        && rotation.is_some()
                    {
                        anchor
                            .shape
                            .get_or_insert_with(default_anchor_shape)
                            .rotation_deg = rotation;
                    }
                }
                b"custGeom" => {
                    // `<wp:extent>` precedes the graphic, so the box a guide
                    // formula measures against is already known. Points are
                    // fine here: only the ratio survives normalization.
                    let extent = crate::parser::pptx::geometry_guides::ShapeExtent::new(
                        current
                            .as_ref()
                            .and_then(|anchor| anchor.width_pt)
                            .unwrap_or(0.0),
                        current
                            .as_ref()
                            .and_then(|anchor| anchor.height_pt)
                            .unwrap_or(0.0),
                    );
                    let subpaths = crate::parser::pptx::custom_geometry::parse_custom_geometry(
                        &mut reader,
                        extent,
                    );
                    if let Some(anchor) = current.as_mut()
                        && !subpaths.is_empty()
                    {
                        anchor.shape.get_or_insert_with(default_anchor_shape).kind =
                            crate::ir::ShapeKind::Path { subpaths };
                    }
                }
                b"gradFill" => {
                    let gradient = parse_docx_shape_gradient(&mut reader, theme_colors);
                    if let Some(anchor) = current.as_mut() {
                        if in_shape_properties {
                            anchor.fill.paint = HfPaint::Painted(None);
                        }
                        if gradient.is_some() {
                            anchor
                                .shape
                                .get_or_insert_with(default_anchor_shape)
                                .gradient_fill = gradient;
                        }
                    }
                }
                b"align" | b"posOffset" => {
                    let is_align = element.local_name().as_ref() == b"align";
                    let name = element.name().to_owned();
                    let Ok(raw) = reader.read_text(quick_xml::name::QName(name.as_ref())) else {
                        continue;
                    };
                    let Ok(text) = raw.decode() else {
                        continue;
                    };
                    let (Some(anchor), Some(horizontal)) = (current.as_mut(), axis) else {
                        continue;
                    };
                    let target = if horizontal {
                        &mut anchor.horizontal
                    } else {
                        &mut anchor.vertical
                    };
                    if is_align {
                        target.align =
                            anchor_frame_align(text.trim()).map(|align| align.on_page(true));
                    } else if let Ok(emu) = text.trim().parse::<f64>() {
                        target.offset_pt = Some(emu / EMU_PER_POINT);
                    }
                }
                _ => {}
            },
            Ok(Event::Empty(ref element)) if element.local_name().as_ref() == b"bodyPr" => {
                read_body_insets(element, current.as_mut());
            }
            Ok(Event::Empty(ref element))
                if element.local_name().as_ref() == b"docPr"
                    && std::mem::take(&mut reads_doc_pr) =>
            {
                if let Some(anchor) = current.as_mut() {
                    anchor.hidden = doc_pr_states_hidden(element);
                }
            }
            Ok(Event::Empty(ref element)) if element.local_name().as_ref() == b"p" => {
                if current.is_none() && table_depth == 0 {
                    next_story_paragraph_index += 1;
                }
            }
            Ok(Event::Empty(ref element)) if element.local_name().as_ref() == b"ln" => {
                if let Some(anchor) = current.as_mut() {
                    anchor.line.width_pt = line_width_pt(element);
                }
            }
            Ok(Event::Empty(ref element)) if element.local_name().as_ref() == b"lnRef" => {
                if let Some(anchor) = current.as_mut() {
                    anchor.line.reference = line_reference(element);
                }
            }
            Ok(Event::Empty(ref element)) if element.local_name().as_ref() == b"noFill" => {
                if let Some(anchor) = current.as_mut() {
                    if line_depth > 0 {
                        anchor.line.paint = HfPaint::Nothing;
                    } else if in_shape_properties {
                        anchor.fill.paint = HfPaint::Nothing;
                    }
                }
            }
            Ok(Event::Empty(ref element))
                if element.local_name().as_ref() == b"pattFill"
                    && in_shape_properties
                    && line_depth == 0 =>
            {
                if let Some(anchor) = current.as_mut() {
                    anchor.set_pattern(crate::parser::drawingml::empty_pattern_fill(element));
                }
            }
            Ok(Event::Empty(ref element))
                if element.local_name().as_ref() == b"grpFill" && in_shape_properties =>
            {
                if let Some(anchor) = current.as_mut() {
                    anchor.fill.paint = HfPaint::Painted(None);
                }
            }
            Ok(Event::Empty(ref element))
                if crate::parser::drawingml::is_color_element(element.local_name().as_ref())
                    && color_target.is_some() =>
            {
                let parsed = crate::parser::drawingml::parse_color_from_empty(element, &scheme);
                if let (Some(anchor), Some(target), Some(color)) =
                    (current.as_mut(), color_target, parsed.color)
                {
                    anchor.set_color(target, color, parsed.alpha);
                }
            }
            Ok(Event::Empty(ref element)) if element.local_name().as_ref() == b"extent" => {
                let value = |name: &[u8]| -> Option<f64> {
                    element
                        .attributes()
                        .flatten()
                        .find(|attribute| attribute.key.local_name().as_ref() == name)
                        .and_then(|attribute| {
                            std::str::from_utf8(attribute.value.as_ref())
                                .ok()?
                                .trim()
                                .parse::<f64>()
                                .ok()
                        })
                        .map(|emu| emu / EMU_PER_POINT)
                };
                if let Some(anchor) = current.as_mut() {
                    anchor.width_pt = value(b"cx");
                    anchor.height_pt = value(b"cy");
                }
            }
            Ok(Event::End(ref element)) if element.local_name().as_ref() == b"anchor" => {
                if let Some(mut anchor) = current.take() {
                    anchor.resolve_paint(theme_line_styles);
                    anchors.push(anchor);
                }
                axis = None;
            }
            Ok(Event::End(ref element)) if element.local_name().as_ref() == b"ln" => {
                line_depth = line_depth.saturating_sub(1);
            }
            Ok(Event::End(ref element))
                if matches!(
                    element.local_name().as_ref(),
                    b"solidFill" | b"gradFill" | b"pattFill" | b"lnRef" | b"fillRef"
                ) =>
            {
                color_target = None;
            }
            Ok(Event::End(ref element)) if element.local_name().as_ref() == b"spPr" => {
                in_shape_properties = false;
            }
            Ok(Event::End(ref element)) if element.local_name().as_ref() == b"p" => {
                if current.is_none() && table_depth == 0 {
                    story_paragraph_index = None;
                }
            }
            Ok(Event::End(ref element)) if element.local_name().as_ref() == b"tbl" => {
                table_depth = table_depth.saturating_sub(1);
            }
            Ok(Event::Eof) | Err(_) => break,
            _ => {}
        }
    }
    anchors
}

fn frame_anchor(value: Option<&str>) -> FrameAnchor {
    match value {
        Some("page") => FrameAnchor::Page,
        Some("margin") => FrameAnchor::Margin,
        _ => FrameAnchor::Text,
    }
}

/// `w:fldSimple` keeps its run properties inside the element rather than on the
/// surrounding run, which docx-rs does not surface here. The adjacent run's
/// style is the closest available match and is what these headers declare.
fn append_simple_fields(
    fields: &mut OpenFields,
    elements: &mut Vec<HFInline>,
    simple_fields: &[SimpleFieldMarker],
    processed_runs: usize,
    style: &TextStyle,
) -> usize {
    simple_fields
        .iter()
        .filter(|field| field.preceding_runs == processed_runs)
        .map(|field| {
            let inline: HFInline = match field.kind {
                SimpleFieldKind::PageNumber => HFInline::PageNumber(style.clone()),
                SimpleFieldKind::TotalPages => HFInline::TotalPages(style.clone()),
            };
            fields.put(elements, inline);
            field.cached_runs
        })
        .sum()
}

/// A `w:fldChar` field that is open.
///
/// Word writes one across several `w:r` elements: begin, the instruction, separate, the
/// stored result, end (issue #738).
#[derive(Default)]
struct OpenField {
    /// Whether the first word of the instruction, which names the field, was read.
    is_named: bool,
    /// What the field prints, for an instruction that is worked out here.
    inline: Option<HFInline>,
    is_past_separate: bool,
    /// The stored result, which stands for an instruction that is not worked out.
    result: Vec<HFInline>,
}

/// The open fields of a paragraph, the innermost one last. The instruction and the
/// result of a field can both hold fields (issue #3026).
#[derive(Default)]
struct OpenFields(Vec<OpenField>);

impl OpenFields {
    /// Whether what comes next belongs to an instruction, which Word does not print.
    fn is_in_instruction(&self) -> bool {
        self.0.iter().any(|field| !field.is_past_separate)
    }

    /// Add `inline` to `elements`, or to the result it stands in. In an instruction it
    /// is dropped.
    fn put(&mut self, elements: &mut Vec<HFInline>, inline: HFInline) {
        if self.is_in_instruction() {
            return;
        }
        match self.0.last_mut() {
            Some(field) => field.result.push(inline),
            None => elements.push(inline),
        }
    }

    /// End the innermost field.
    ///
    /// TODO(IF in a story): an `IF` that compares `PAGE` with `NUMPAGES` differs from
    /// page to page. All pages show its stored result.
    fn close(&mut self, elements: &mut Vec<HFInline>) {
        let Some(field) = self.0.pop() else {
            return;
        };
        match field.inline {
            Some(inline) => self.put(elements, inline),
            None => {
                for inline in field.result {
                    self.put(elements, inline);
                }
            }
        }
    }

    /// Read a piece of an instruction. `inline` is what its first word prints.
    fn read_instruction(&mut self, inline: Option<HFInline>) {
        if let Some(field) = self
            .0
            .last_mut()
            .filter(|field| !field.is_past_separate && !field.is_named)
        {
            field.is_named = true;
            field.inline = inline;
        }
    }
}

/// Read a child of a run in a header or footer, except for a drawing: text, tabs, line
/// breaks and the parts of a field. A page or column break starts a line too, because
/// Word has no other page or column to go to there.
fn read_hf_run_child(
    child: &docx_rs::RunChild,
    style: &TextStyle,
    fields: &mut OpenFields,
    elements: &mut Vec<HFInline>,
) {
    let run = |text: &str| {
        HFInline::Run(Run {
            text: text.to_string(),
            style: style.clone(),
            href: None,
            footnote: None,
            inline_box: None,
        })
    };
    match child {
        docx_rs::RunChild::FieldChar(field_char) => match field_char.field_char_type {
            docx_rs::FieldCharType::Begin => fields.0.push(OpenField::default()),
            docx_rs::FieldCharType::Separate => {
                if let Some(field) = fields.0.last_mut() {
                    field.is_past_separate = true;
                }
            }
            docx_rs::FieldCharType::End => fields.close(elements),
            _ => {}
        },
        docx_rs::RunChild::InstrText(instruction) => {
            fields.read_instruction(match instruction.as_ref() {
                docx_rs::InstrText::PAGE(_) => Some(HFInline::PageNumber(style.clone())),
                docx_rs::InstrText::NUMPAGES(_) => Some(HFInline::TotalPages(style.clone())),
                _ => None,
            });
        }
        docx_rs::RunChild::InstrTextString(value) => {
            let Some(name) = value.split_whitespace().next() else {
                return;
            };
            fields.read_instruction(if name.eq_ignore_ascii_case("page") {
                Some(HFInline::PageNumber(style.clone()))
            } else if name.eq_ignore_ascii_case("numpages") {
                Some(HFInline::TotalPages(style.clone()))
            } else {
                None
            });
        }
        docx_rs::RunChild::Text(text) if !text.text.is_empty() => {
            fields.put(elements, run(&text.text));
        }
        docx_rs::RunChild::Break(_) | docx_rs::RunChild::CarriageReturn(_) => {
            fields.put(elements, run("\n"));
        }
        docx_rs::RunChild::Tab(_) => fields.put(elements, run("\t")),
        docx_rs::RunChild::PTab(tab) => {
            let alignment = match tab.alignment {
                docx_rs::PositionalTabAlignmentType::Center => PositionedTabAlignment::Center,
                docx_rs::PositionalTabAlignmentType::Right => PositionedTabAlignment::Right,
                docx_rs::PositionalTabAlignmentType::Left => PositionedTabAlignment::Left,
            };
            let relative_to = match tab.relative_to {
                docx_rs::PositionalTabRelativeTo::Indent => PositionedTabRelativeTo::Indent,
                docx_rs::PositionalTabRelativeTo::Margin => PositionedTabRelativeTo::Margin,
            };
            let leader = match tab.leader {
                docx_rs::TabLeaderType::Dot => TabLeader::Dot,
                docx_rs::TabLeaderType::Hyphen => TabLeader::Hyphen,
                docx_rs::TabLeaderType::Underscore => TabLeader::Underscore,
                _ => TabLeader::None,
            };
            fields.put(
                elements,
                HFInline::PositionedTab(PositionedTab {
                    alignment,
                    relative_to,
                    leader,
                }),
            );
        }
        _ => {}
    }
}

/// Extract page size and margins from DOCX section properties.
pub(super) fn extract_page_setup(
    section_prop: &docx_rs::SectionProperty,
    gutter_at_top: bool,
) -> (PageSize, Margins) {
    let size = extract_page_size(&section_prop.page_size);
    let margins = extract_margins(&section_prop.page_margin, gutter_at_top);
    (size, margins)
}

/// Extract page size from docx-rs PageSize (which has private fields).
/// Uses serde serialization to access the private `w`, `h`, and `orient` fields.
/// Values in DOCX are in twips (1/20 of a point).
/// When orient is "landscape" and width < height, dimensions are swapped to ensure
/// landscape pages have width > height.
pub(super) fn extract_page_size(page_size: &docx_rs::PageSize) -> PageSize {
    if let Ok(json) = serde_json::to_value(page_size) {
        let width_twips = json
            .get("w")
            .and_then(|value| value.as_f64())
            .unwrap_or(0.0);
        let height_twips = json
            .get("h")
            .and_then(|value| value.as_f64())
            .unwrap_or(0.0);
        let orientation = json.get("orient").and_then(|value| value.as_str());
        if width_twips > 0.0 && height_twips > 0.0 {
            let mut width = twips_to_pt(width_twips);
            let mut height = twips_to_pt(height_twips);
            if orientation == Some("landscape") && width < height {
                std::mem::swap(&mut width, &mut height);
            }
            return PageSize { width, height };
        }
    }
    PageSize::default()
}

/// Extract margins from docx-rs PageMargin.
/// PageMargin fields are public i32 values in twips.
///
/// A negative `w:top` or `w:bottom` states a margin of its absolute value that
/// no header or footer moves ([`HeaderFooter::body_keeps_margin`]).
///
/// The gutter is the room for the binding. It adds to the left margin, or to the top one.
///
/// TODO(#3062): with `w:mirrorMargins` it lies on the right of even pages, whose side
/// margins are exchanged too, and with `w:rtlGutter` on the right of all.
fn extract_margins(page_margin: &docx_rs::PageMargin, gutter_at_top: bool) -> Margins {
    let gutter: f64 = twips_to_pt(page_margin.gutter);
    let (gutter_top, gutter_left) = if gutter_at_top {
        (gutter, 0.0)
    } else {
        (0.0, gutter)
    };
    Margins {
        top: twips_to_pt(page_margin.top).abs() + gutter_top,
        bottom: twips_to_pt(page_margin.bottom).abs(),
        left: twips_to_pt(page_margin.left) + gutter_left,
        right: twips_to_pt(page_margin.right),
    }
}

#[cfg(test)]
mod anchor_tests {
    use super::*;

    /// The footer part of `003_FAKTURA.docx` (issue #841), trimmed to the
    /// attributes that position its `Sensitivity: Internal` shape.
    const FOOTER_ANCHOR: &str = r#"<w:ftr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
      xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
      xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">
      <w:p><w:r><w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0">
        <wp:simplePos x="635" y="635"/>
        <wp:positionH relativeFrom="page"><wp:align>left</wp:align></wp:positionH>
        <wp:positionV relativeFrom="page"><wp:align>bottom</wp:align></wp:positionV>
        <wp:extent cx="1089660" cy="351790"/>
        <wps:wsp><wps:bodyPr lIns="254000" tIns="0" rIns="0" bIns="190500" anchor="b"/></wps:wsp>
      </wp:anchor></w:drawing></w:r></w:p>
    </w:ftr>"#;

    /// A header/footer story's anchored shape carries its own position, size
    /// and padding, none of which reaches docx-rs' `Footer` model — so the
    /// `wp:anchor` is scanned from the part directly (issue #847).
    #[test]
    fn a_header_footer_anchor_is_scanned_from_the_part() {
        let anchors = scan_hf_anchors(FOOTER_ANCHOR, &HashMap::new(), &[]);
        assert_eq!(anchors.len(), 1, "one anchored shape: {anchors:?}");
        let frame = anchors[0].to_text_frame(0);

        assert_eq!(frame.horizontal_anchor, FrameAnchor::Page);
        assert_eq!(frame.vertical_anchor, FrameAnchor::Page);
        assert_eq!(frame.horizontal_align, Some(crate::ir::FrameAlign::Start));
        assert_eq!(frame.vertical_align, Some(crate::ir::FrameAlign::End));
        // 1089660 EMU is 85.8pt, less the 20pt left inset and the zero right
        // one, so the text column is 65.8pt.
        assert!(frame.width.is_some_and(|width| (width - 65.8).abs() < 0.01));
        assert!(
            (frame.inset_left - 20.0).abs() < 0.01,
            "lIns=254000 is 20pt"
        );
        // `anchor="b"` seats the text at the box's bottom edge, 15pt up.
        assert!(
            frame
                .bottom_offset
                .is_some_and(|gap| (gap - 15.0).abs() < 0.01),
            "bIns=190500 is 15pt: {:?}",
            frame.bottom_offset
        );
        assert!(
            frame.x.is_none() && frame.y.is_none(),
            "aligned, not offset"
        );
    }

    /// Every `relativeFrom` gives a frame, because a box without one loses its
    /// text (issue #2852).
    #[test]
    fn every_anchor_reference_yields_a_frame() {
        use FrameAnchor::{LeadingMargin, Margin, Page, Text, TrailingMargin};
        for (axis, reference, expected) in [
            ("H", "page", Page),
            ("H", "margin", Margin),
            ("H", "column", Text),
            ("H", "character", Text),
            ("H", "leftMargin", LeadingMargin),
            ("H", "rightMargin", TrailingMargin),
            ("H", "insideMargin", LeadingMargin),
            ("H", "outsideMargin", TrailingMargin),
            ("V", "page", Page),
            ("V", "margin", Margin),
            ("V", "paragraph", Text),
            ("V", "line", Text),
            ("V", "topMargin", LeadingMargin),
            ("V", "bottomMargin", TrailingMargin),
        ] {
            let xml: String = FOOTER_ANCHOR.replace(
                &format!(r#"position{axis} relativeFrom="page""#),
                &format!(r#"position{axis} relativeFrom="{reference}""#),
            );
            let frame = scan_hf_anchors(&xml, &HashMap::new(), &[])[0].to_text_frame(3);
            let (found, other) = match axis {
                "H" => (frame.horizontal_anchor, frame.vertical_anchor),
                _ => (frame.vertical_anchor, frame.horizontal_anchor),
            };
            assert_eq!(found, expected, "{axis} {reference}");
            assert_eq!(other, Page, "{axis} {reference}");
            assert_eq!(frame.anchor_paragraph_index, Some(3));
        }
    }

    #[test]
    fn a_self_closing_story_paragraph_advances_later_anchor_indices() {
        let with_blank_paragraph: String = FOOTER_ANCHOR.replace("<w:p><w:r>", "<w:p/><w:p><w:r>");
        let anchors = scan_hf_anchors(&with_blank_paragraph, &HashMap::new(), &[]);

        assert_eq!(anchors.len(), 1);
        assert_eq!(anchors[0].story_paragraph_index, Some(1));
    }

    #[test]
    fn header_footer_shape_indices_follow_inserted_text_box_paragraphs() {
        let source_to_rendered_paragraphs: [usize; 3] = [0, 3, 4];

        assert_eq!(
            remap_hf_shape_paragraph_index(Some(1), &source_to_rendered_paragraphs),
            Some(3)
        );
        assert_eq!(
            remap_hf_shape_paragraph_index(Some(2), &source_to_rendered_paragraphs),
            Some(4)
        );
        assert_eq!(
            remap_hf_shape_paragraph_index(None, &source_to_rendered_paragraphs),
            None
        );
    }

    /// The header part of `003_FAKTURA.docx` (issue #961), trimmed to the
    /// banner shape: a `custGeom` wedge under a two-stop `gradFill`, carrying
    /// no text at all.
    const HEADER_BANNER: &str = r#"<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
      xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
      xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
      xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">
      <w:p><w:r><w:drawing><wp:anchor behindDoc="1" distL="114300" distR="114300">
        <wp:positionH relativeFrom="page"><wp:align>center</wp:align></wp:positionH>
        <wp:positionV relativeFrom="page"><wp:align>top</wp:align></wp:positionV>
        <wp:extent cx="7735824" cy="4160520"/>
        <wps:wsp><wps:spPr>
          <a:custGeom><a:pathLst><a:path w="7738110" h="2906395">
            <a:moveTo><a:pt x="0" y="0"/></a:moveTo>
            <a:lnTo><a:pt x="7738110" y="0"/></a:lnTo>
            <a:lnTo><a:pt x="7738110" y="1896461"/></a:lnTo>
            <a:lnTo><a:pt x="0" y="2906395"/></a:lnTo>
            <a:close/>
          </a:path></a:pathLst></a:custGeom>
          <a:gradFill flip="none" rotWithShape="1"><a:gsLst>
            <a:gs pos="0"><a:schemeClr val="accent3"><a:lumMod val="40000"/><a:lumOff val="60000"/></a:schemeClr></a:gs>
            <a:gs pos="100000"><a:schemeClr val="accent5"><a:lumMod val="100000"/></a:schemeClr></a:gs>
          </a:gsLst><a:lin ang="1920000" scaled="0"/><a:tileRect/></a:gradFill>
          <a:ln><a:noFill/></a:ln>
        </wps:spPr>
        <wps:txbx><w:txbxContent><w:p/></w:txbxContent></wps:txbx>
        <wps:bodyPr lIns="91440" tIns="45720" rIns="91440" bIns="45720" anchor="ctr"/>
        </wps:wsp>
      </wp:anchor></w:drawing></w:r></w:p>
    </w:hdr>"#;

    fn accent_theme() -> HashMap<String, Color> {
        HashMap::from([
            ("accent3".to_string(), Color::new(0xA5, 0xA5, 0xA5)),
            ("accent5".to_string(), Color::new(0x00, 0x80, 0x40)),
        ])
    }

    /// The banner carries no text, so nothing about it reaches the paragraph
    /// path — its geometry and fill have to be scanned as a shape or the
    /// header renders blank (issue #961).
    #[test]
    fn a_fill_only_header_banner_is_scanned_as_a_shape() {
        let anchors = scan_hf_anchors(HEADER_BANNER, &accent_theme(), &[]);
        assert_eq!(anchors.len(), 1, "one anchored shape: {anchors:?}");
        let shapes = hf_anchored_shapes(&anchors, &mut Vec::new(), || unreachable!());
        assert_eq!(shapes.len(), 1, "the banner is drawable: {shapes:?}");
        let banner = &shapes[0];

        assert!(banner.behind_text, "behindDoc=\"1\"");
        // 7735824 EMU is 609.12pt and 4160520 is 327.60pt.
        assert!((banner.width - 609.12).abs() < 0.01, "{}", banner.width);
        assert!((banner.height - 327.60).abs() < 0.01, "{}", banner.height);

        let HeaderFooterShapeContent::Shape(shape) = &banner.content else {
            panic!("a decorative banner shape");
        };
        let crate::ir::ShapeKind::Path { subpaths } = &shape.kind else {
            panic!("a custGeom wedge, not {:?}", shape.kind);
        };
        assert_eq!(subpaths.len(), 1);
        // The wedge's right edge stops at 1896461/2906395 of the path box,
        // and the path box is stretched onto the shape's extent.
        let right_edge: f64 = subpaths[0].vertices[2].1;
        assert!((right_edge - 0.6525).abs() < 0.001, "{right_edge}");
        assert!(
            (subpaths[0].vertices[3].1 - 1.0).abs() < 0.001,
            "the left edge drops to the bottom"
        );
    }

    /// The shape drawn for a page-anchored footer text box with these shape
    /// properties, or `None` when nothing is drawn for the box itself.
    fn text_box_shape(properties: &str, style: &str, text: &str) -> Option<crate::ir::Shape> {
        let footer = format!(
            r#"<w:ftr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
      xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
      xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
      xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"
      xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">
      <w:p><w:r><w:drawing><wp:anchor behindDoc="1">
        <wp:positionH relativeFrom="page"><wp:posOffset>5400000</wp:posOffset></wp:positionH>
        <wp:positionV relativeFrom="page"><wp:posOffset>10000000</wp:posOffset></wp:positionV>
        <wp:extent cx="1440000" cy="216000"/>
        <wps:wsp><wps:cNvSpPr txBox="1"/><wps:spPr>{properties}</wps:spPr>{style}
        <wps:txbx><w:txbxContent>{text}</w:txbxContent></wps:txbx>
        <wps:bodyPr/></wps:wsp>
      </wp:anchor></w:drawing></w:r></w:p></w:ftr>"#
        );
        let theme_lines = [6350, 25400].map(|width_emu| ThemeLineStyle {
            width_emu,
            ..ThemeLineStyle::default()
        });
        let anchors = scan_hf_anchors(&footer, &accent_theme(), &theme_lines);
        let shapes = hf_anchored_shapes(&anchors, &mut Vec::new(), || unreachable!());
        let HeaderFooterShapeContent::Shape(shape) = &shapes.first()?.content else {
            panic!("a drawing shape");
        };
        Some(shape.clone())
    }

    /// The outline of that shape, as (width in points, colour).
    fn text_box_outline(properties: &str, style: &str, text: &str) -> Option<(f64, Color)> {
        let shape = text_box_shape(properties, style, text)?;
        let stroke = shape
            .stroke
            .expect("a drawn box without a fill has an outline");
        Some((stroke.width, stroke.color))
    }

    const NO_FILL: &str = r#"<a:xfrm><a:off x="0" y="0"/></a:xfrm>
        <a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/>"#;
    /// What Office writes behind `<a:ln><a:noFill/></a:ln>` to keep the paint of the line.
    const HIDDEN_LINE: &str = r#"<a:extLst><a:ext uri="{91240B29-F687-4F45-9708-019B960494DF}">
        <a14:hiddenLine xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main" w="6350">
        <a:solidFill><a:prstClr val="black"/></a:solidFill></a14:hiddenLine></a:ext></a:extLst>"#;
    const ACCENT_LINE_REFERENCE: &str = r#"<wps:style><a:lnRef idx="2">
        <a:schemeClr val="accent5"/></a:lnRef><a:fillRef idx="0"><a:schemeClr val="accent3"/>
        </a:fillRef></wps:style>"#;

    /// Word draws no outline round a box that states none or names no paint;
    /// the box used to reach Typst without a stroke, whose default for an
    /// unfilled rectangle is a black one (issue #2691).
    #[test]
    fn a_text_box_without_a_line_paint_has_no_outline() {
        for line in [
            "",
            "<a:ln><a:noFill/></a:ln>",
            r#"<a:ln w="0"><a:noFill/></a:ln>"#,
            r#"<a:ln w="12700"><a:noFill></a:noFill></a:ln>"#,
            r#"<a:ln w="12700"/>"#,
            r#"<a:ln w="12700"><a:round/></a:ln>"#,
        ] {
            let properties = format!("{NO_FILL}{line}");
            assert_eq!(text_box_outline(&properties, "", "<w:p/>"), None, "{line}");
            let turned = properties.replace("<a:xfrm>", r#"<a:xfrm rot="10800000">"#);
            assert_eq!(text_box_outline(&turned, "", "<w:p/>"), None, "{turned}");
        }
        let no_line = format!("{NO_FILL}<a:ln><a:noFill/></a:ln>");
        assert_eq!(
            text_box_outline(&no_line, ACCENT_LINE_REFERENCE, "<w:p/>"),
            None,
            "a stated `noFill` wins over the theme line"
        );
    }

    /// `<a:lnRef>` gives the paint and the width `<a:ln>` leaves out, as Word
    /// for Mac 16.118 exports it (issue #2691).
    #[test]
    fn a_text_box_line_falls_back_to_its_theme_reference() {
        let accent5 = Color::new(0x00, 0x80, 0x40);
        for (line, expected) in [
            ("", (2.0, accent5)),
            (r#"<a:ln w="12700"/>"#, (1.0, accent5)),
            (
                r#"<a:ln w="12700"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:ln>"#,
                (1.0, Color::new(0xFF, 0, 0)),
            ),
        ] {
            assert_eq!(
                text_box_outline(&format!("{NO_FILL}{line}"), ACCENT_LINE_REFERENCE, "<w:p/>"),
                Some(expected),
                "{line}"
            );
        }
        let unreferenced = ACCENT_LINE_REFERENCE.replace(r#"idx="2""#, r#"idx="0""#);
        assert_eq!(text_box_outline(NO_FILL, &unreferenced, "<w:p/>"), None);
    }

    /// A solid fill used to be dropped, which left the box with the renderer's
    /// default outline or without any paint (issue #2426).
    #[test]
    fn a_text_box_keeps_its_solid_fill() {
        let geometry = NO_FILL.trim_end_matches("<a:noFill/>");
        let theme_fill = ACCENT_LINE_REFERENCE.replace(r#"fillRef idx="0""#, r#"fillRef idx="1""#);
        let yellow = Color::new(0xFF, 0xFF, 0);
        for (fill, style, expected) in [
            (
                r#"<a:solidFill><a:srgbClr val="FFFF00"/></a:solidFill>"#,
                "",
                Some((yellow, None)),
            ),
            (
                r#"<a:solidFill><a:srgbClr val="FFFF00"><a:alpha val="50000"/></a:srgbClr></a:solidFill>"#,
                theme_fill.as_str(),
                Some((yellow, Some(0.5))),
            ),
            ("", &theme_fill, Some((Color::new(0xA5, 0xA5, 0xA5), None))),
            ("", ACCENT_LINE_REFERENCE, None),
            ("<a:noFill/>", &theme_fill, None),
            // A pattern paints separately from the style's solid fill.
            (
                r#"<a:pattFill prst="pct50"><a:fgClr><a:srgbClr val="FF0000"/></a:fgClr></a:pattFill>"#,
                &theme_fill,
                None,
            ),
            ("<a:blipFill><a:stretch/></a:blipFill>", &theme_fill, None),
            ("<a:grpFill/>", &theme_fill, None),
            // The paint of a line that is turned off, here stated by name (issue #3063).
            (&format!("<a:noFill/>{HIDDEN_LINE}"), &theme_fill, None),
            (
                &format!(r#"<a:solidFill><a:srgbClr val="FFFF00"/></a:solidFill>{HIDDEN_LINE}"#),
                &theme_fill,
                Some((yellow, None)),
            ),
        ] {
            let properties = format!("{geometry}{fill}<a:ln><a:noFill/></a:ln>");
            let shape = text_box_shape(&properties, style, "<w:p/>");
            assert!(shape.as_ref().is_none_or(|shape| shape.stroke.is_none()));
            assert_eq!(
                shape.and_then(|shape| Some((shape.fill?, shape.opacity))),
                expected,
                "{fill}"
            );
        }
    }

    #[test]
    fn a_pattern_fill_on_a_footer_text_box_wins_over_the_theme() {
        let geometry = NO_FILL.trim_end_matches("<a:noFill/>");
        let style = ACCENT_LINE_REFERENCE.replace(r#"fillRef idx="0""#, r#"fillRef idx="1""#);
        for fill in [
            r#"<a:pattFill prst="pct50"/>"#,
            r#"<a:pattFill prst="pct50"></a:pattFill>"#,
        ] {
            let properties = format!("{geometry}{fill}<a:ln><a:noFill/></a:ln>");
            let shape = text_box_shape(&properties, &style, "<w:p/>").unwrap();
            let pattern = shape.pattern_fill.unwrap();
            assert_eq!(pattern.preset, crate::ir::PatternPreset::Percent50);
            assert_eq!(pattern.foreground, Color::black());
            assert_eq!(pattern.background, Color::white());
            assert_eq!(shape.fill, None);
        }
    }

    #[test]
    fn a_picture_inside_a_text_box_keeps_its_line_to_itself() {
        let picture = r#"<w:p><w:r><w:drawing><wp:inline><pic:pic><pic:spPr>
            <a:ln w="38100"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:ln>
            </pic:spPr></pic:pic></wp:inline></w:drawing></w:r></w:p>"#;
        let properties = format!("{NO_FILL}<a:ln><a:noFill/></a:ln>");
        assert_eq!(text_box_outline(&properties, "", picture), None);
    }

    /// Word keeps the colours of a line and a fill that the box does not have in an
    /// extension list. They used to paint the box black.
    #[test]
    fn the_hidden_line_of_a_text_box_does_not_fill_it() {
        let hidden = r#"<a:extLst><a:ext uri="{909E8E84-426E-40DD-AFC4-6F175D3DCCD1}"><a14:hiddenFill xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></a14:hiddenFill></a:ext><a:ext uri="{91240B29-F687-4F45-9708-019B960494DF}"><a14:hiddenLine xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main" w="9525"><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a14:hiddenLine></a:ext></a:extLst>"#;
        let unpainted = format!("{NO_FILL}<a:ln><a:noFill/></a:ln>{hidden}");
        assert!(text_box_shape(&unpainted, "", "<w:p/>").is_none());
        let yellow = unpainted.replacen(
            "<a:noFill/>",
            r#"<a:solidFill><a:srgbClr val="FFFF00"/></a:solidFill>"#,
            1,
        );
        let shape = text_box_shape(&yellow, "", "<w:p/>").expect("a filled box");
        assert_eq!(shape.fill, Some(Color::new(0xFF, 0xFF, 0)));
        assert!(shape.stroke.is_none());
    }

    /// `<a:lin ang>` is in 60000ths of a degree, and each stop's scheme colour
    /// carries `lumMod`/`lumOff` that decide what green it actually is.
    #[test]
    fn the_banner_gradient_resolves_its_scheme_stops() {
        let anchors = scan_hf_anchors(HEADER_BANNER, &accent_theme(), &[]);
        let shapes = hf_anchored_shapes(&anchors, &mut Vec::new(), || unreachable!());
        let HeaderFooterShapeContent::Shape(shape) = &shapes[0].content else {
            panic!("a decorative banner shape");
        };
        let gradient = shape.gradient_fill.as_ref().expect("a two-stop gradient");

        assert!(
            (gradient.angle - 32.0).abs() < 0.01,
            "1920000/60000 is 32deg"
        );
        assert_eq!(gradient.stops.len(), 2);
        assert!((gradient.stops[0].position - 0.0).abs() < 1e-9);
        assert!((gradient.stops[1].position - 1.0).abs() < 1e-9);
        // accent3 at lumMod 40% + lumOff 60% is far lighter than the flat
        // theme colour, so an unresolved stop would be plainly wrong.
        assert!(
            gradient.stops[0].color != Color::new(0xA5, 0xA5, 0xA5),
            "lumMod/lumOff applied: {:?}",
            gradient.stops[0].color
        );
        assert_eq!(gradient.stops[1].color, Color::new(0x00, 0x80, 0x40));
    }

    /// An absent `<a:bodyPr>` inset falls back to ECMA-376's own default
    /// rather than to zero.
    #[test]
    fn an_unstated_inset_takes_the_schema_default() {
        let bare = FOOTER_ANCHOR.replace(
            r#"lIns="254000" tIns="0" rIns="0" bIns="190500" anchor="b""#,
            "",
        );
        let anchors = scan_hf_anchors(&bare, &HashMap::new(), &[]);
        let frame = anchors[0].to_text_frame(0);
        assert!((frame.inset_left - 7.2).abs() < 0.01, "91440 EMU is 7.2pt");
        assert!(
            frame.bottom_offset.is_none(),
            "no `anchor=\"b\"`, so the text is not bottom-seated"
        );
    }
}

#[cfg(test)]
mod body_pr_wrap_tests {
    use super::*;

    /// The sensitivity label of `003_FAKTURA.docx` (issue #967), trimmed to the
    /// `<wps:bodyPr>` attributes that decide whether its one line breaks.
    const LABEL: &str = r#"<w:ftr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
      xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
      xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">
      <w:p><w:r><w:drawing><wp:anchor distT="0" distB="0">
        <wp:positionH relativeFrom="page"><wp:align>left</wp:align></wp:positionH>
        <wp:positionV relativeFrom="page"><wp:align>bottom</wp:align></wp:positionV>
        <wp:extent cx="1089660" cy="351790"/>
        <wps:wsp><wps:bodyPr wrap="none" horzOverflow="overflow"
          lIns="254000" tIns="0" rIns="0" bIns="190500" anchor="b"/></wps:wsp>
      </wp:anchor></w:drawing></w:r></w:p>
    </w:ftr>"#;

    /// `wrap="none"` keeps the paragraph on one line and lets it hang out of
    /// the text column; `horzOverflow="overflow"` beside it is what permits the
    /// overhang. Ignoring the attribute broke a label 1.33pt wider than its
    /// column into two lines (issue #967).
    #[test]
    fn a_body_pr_declaring_wrap_none_yields_a_non_wrapping_frame() {
        let anchors = scan_hf_anchors(LABEL, &HashMap::new(), &[]);
        let frame = anchors[0].to_text_frame(0);
        assert!(!frame.wraps_text);
    }

    /// `wrap="square"` and an absent attribute both wrap, which is what every
    /// text box did before the attribute was read at all.
    #[test]
    fn every_other_wrap_value_still_wraps() {
        for markup in [
            LABEL.replace(r#"wrap="none""#, r#"wrap="square""#),
            LABEL.replace(r#"wrap="none""#, ""),
        ] {
            let anchors = scan_hf_anchors(&markup, &HashMap::new(), &[]);
            let frame = anchors[0].to_text_frame(0);
            assert!(frame.wraps_text, "{markup}");
        }
    }
}

#[cfg(test)]
mod structured_tag_tests {
    use super::*;

    fn page_field_paragraph() -> docx_rs::Paragraph {
        docx_rs::Paragraph::new().add_run(
            docx_rs::Run::new()
                .add_field_char(docx_rs::FieldCharType::Begin, false)
                .add_instr_text(docx_rs::InstrText::PAGE(docx_rs::InstrPAGE::new()))
                .add_field_char(docx_rs::FieldCharType::Separate, false)
                .add_text("1")
                .add_field_char(docx_rs::FieldCharType::End, false),
        )
    }

    fn nested_sdt_with_page_field() -> docx_rs::StructuredDataTag {
        let inner = docx_rs::StructuredDataTag {
            children: vec![docx_rs::StructuredDataTagChild::Paragraph(Box::new(
                page_field_paragraph(),
            ))],
            ..Default::default()
        };
        docx_rs::StructuredDataTag {
            children: vec![docx_rs::StructuredDataTagChild::StructuredDataTag(
                Box::new(inner),
            )],
            ..Default::default()
        }
    }

    fn contains_page_number(story: &HeaderFooter) -> bool {
        story.paragraphs.iter().any(|paragraph| {
            paragraph
                .elements
                .iter()
                .any(|element| matches!(element, HFInline::PageNumber(_)))
        })
    }

    #[test]
    fn page_field_with_mergeformat_switch_resolves_as_a_page_number() {
        let mut run = docx_rs::Run::new()
            .add_field_char(docx_rs::FieldCharType::Begin, false)
            .add_field_char(docx_rs::FieldCharType::Separate, false)
            .add_text("2")
            .add_field_char(docx_rs::FieldCharType::End, false);
        run.children.insert(
            1,
            docx_rs::RunChild::InstrTextString(" PAGE   \\* MERGEFORMAT ".to_string()),
        );
        let paragraph = docx_rs::Paragraph::new().add_run(run);
        let style_map = StyleMap::new();
        let theme_fonts = ThemeFonts::default();
        let numbering = NumberingContext::default();
        let styles = HeaderFooterStyleContext {
            numbering: &numbering,
            style_map: &style_map,
            theme_fonts: &theme_fonts,
            paragraph_property_defaults_are_declared: false,
            word_compatibility_mode: WordCompatibilityMode::Legacy,
        };

        let converted = convert_hf_paragraph(
            &paragraph,
            &ImageMap::new(),
            false,
            &[],
            styles,
            None,
            &mut Vec::new(),
        );

        assert!(
            converted
                .elements
                .iter()
                .any(|element| matches!(element, HFInline::PageNumber(_))),
            "PAGE's formatting switch should not make its cached result static: {:?}",
            converted.elements
        );
    }

    #[test]
    fn nested_structured_tags_are_transparent_in_headers() {
        let header = docx_rs::Header {
            has_numbering: false,
            children: vec![docx_rs::HeaderChild::StructuredDataTag(Box::new(
                nested_sdt_with_page_field(),
            ))],
        };
        let style_map = StyleMap::new();
        let theme_fonts = ThemeFonts::default();
        let numbering = NumberingContext::default();
        let styles = HeaderFooterStyleContext {
            numbering: &numbering,
            style_map: &style_map,
            theme_fonts: &theme_fonts,
            paragraph_property_defaults_are_declared: false,
            word_compatibility_mode: WordCompatibilityMode::Legacy,
        };

        let converted = convert_docx_header(&header, &ImageMap::new(), &[], &[], styles)
            .expect("header SDT paragraph should be retained");

        assert!(contains_page_number(&converted.content));
    }

    #[test]
    fn structured_tags_are_transparent_in_footers() {
        let footer = docx_rs::Footer {
            has_numbering: false,
            children: vec![docx_rs::FooterChild::StructuredDataTag(Box::new(
                nested_sdt_with_page_field(),
            ))],
        };
        let style_map = StyleMap::new();
        let theme_fonts = ThemeFonts::default();
        let numbering = NumberingContext::default();
        let styles = HeaderFooterStyleContext {
            numbering: &numbering,
            style_map: &style_map,
            theme_fonts: &theme_fonts,
            paragraph_property_defaults_are_declared: false,
            word_compatibility_mode: WordCompatibilityMode::Legacy,
        };

        let converted = convert_docx_footer(&footer, &ImageMap::new(), &[], &[], &[], styles)
            .expect("footer SDT paragraph should be retained");

        assert!(contains_page_number(&converted.content));
    }
}

#[cfg(test)]
mod horizontal_rule_scan_tests {
    use super::*;
    use crate::ir::{Alignment, HorizontalRulePaint, HorizontalRuleWidth};

    /// One entry per paragraph the story converts as its own, in order: a
    /// table's cell paragraphs, a text box's and an `mc:Fallback` copy's are
    /// not among them, a content control's are, and an empty `<w:p/>` counts.
    /// Each entry holds the rules its direct runs' `w:pict` draw (issue
    /// #2251).
    #[test]
    fn scans_each_story_paragraphs_own_rules_in_story_order() {
        let xml = r##"<w:hdr xmlns:w="urn:w" xmlns:v="urn:v" xmlns:o="urn:o" xmlns:mc="urn:mc">
          <w:p><w:r><w:t>Title</w:t></w:r></w:p>
          <w:tbl><w:tr><w:tc><w:p><w:r><w:pict>
            <v:rect style="width:0;height:3pt" o:hr="t"/>
          </w:pict></w:r></w:p></w:tc></w:tr></w:tbl>
          <w:p/>
          <w:p><w:r><mc:AlternateContent><mc:Choice Requires="wps"><w:t>Choice</w:t></mc:Choice>
            <mc:Fallback><w:pict><v:rect style="width:0;height:3pt" o:hr="t"/></w:pict></mc:Fallback>
          </mc:AlternateContent></w:r></w:p>
          <w:p><w:r><w:pict><v:shape><v:textbox><w:txbxContent>
            <w:p><w:r><w:pict><v:rect style="width:0;height:3pt" o:hr="t"/></w:pict></w:r></w:p>
          </w:txbxContent></v:textbox></v:shape></w:pict></w:r></w:p>
          <w:sdt><w:sdtContent><w:p><w:r><w:pict>
            <v:rect style="width:0;height:1.5pt" o:hralign="center" o:hr="t" fillcolor="#a0a0a0"/>
          </w:pict></w:r></w:p></w:sdtContent></w:sdt>
          <w:p><w:r><w:pict><v:rect style="width:100pt;height:20pt"/></w:pict></w:r><w:r><w:pict>
            <v:rect style="width:0;height:2pt" o:hrpct="500" o:hralign="right" o:hr="t"/>
          </w:pict></w:r></w:p>
        </w:hdr>"##;

        let shaded = |width: f64, height: f64, alignment: Alignment| HorizontalRule {
            width: HorizontalRuleWidth::Fraction(width),
            height,
            alignment,
            paint: HorizontalRulePaint::Shaded,
        };
        assert_eq!(
            scan_story_horizontal_rules(xml),
            vec![
                Vec::new(),
                Vec::new(),
                Vec::new(),
                Vec::new(),
                vec![shaded(1.0, 1.5, Alignment::Center)],
                vec![shaded(0.5, 2.0, Alignment::Right)],
            ]
        );
    }
}
