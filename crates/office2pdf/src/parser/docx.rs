use crate::parser::xml_util::OOXML_XML_VERSION;
use std::borrow::Cow;
use std::collections::HashMap;
use std::io::Read;

use crate::config::ConvertOptions;
use crate::error::{ConvertError, ConvertWarning};

/// Maximum nesting depth for tables-within-tables.  Deeper nesting is silently
/// truncated to prevent stack overflow on pathological documents.
const MAX_TABLE_DEPTH: usize = 64;
use crate::ir::{
    Alignment, Block, BorderLineStyle, BorderSide, Caption, CellBorder, CellVerticalAlign, Color,
    ColumnLayout, Document, DocumentLanguage, FloatingImage, FloatingImageVerticalAnchor,
    FloatingShape, FloatingTable, FloatingTextBox, Footnote, FootnoteMark, FrameAnchor,
    HorizontalRule, ImageData, ImageFormat, ImageParagraphIndent, ImageParagraphSpacing,
    InlineTextBox, Insets, Ligatures, LineCap, LineJoin, LineSpacing, LinkTarget, NOTE_NUMBER_CHAR,
    Page, PageNumbering, PairKerning, Paragraph, ParagraphPagination, ParagraphStyle, Run,
    StyleSheet, TabAlignment, TabLeader, TabStop, Table, TableCell, TableOfContents, TableRow,
    TextDirection, TextFrame, TextStyle, VerticalTextAlign, WordCompatibilityMode,
    WordTrailingSpaces, WrapMode,
};
use crate::parser::Parser;
use crate::parser::metafile::{decode_metafile, has_metafile_extension};

use self::body_frames::{BodyFrames, FlowChild};
#[cfg(test)]
use self::contexts::scan_table_headers;
use self::contexts::{
    AnchorRun, BidiContext, ChartContext, ContextualSpacingContext, DocxConversionContext,
    DrawingShapeContext, DrawingTextBoxContext, DrawingTextBoxInfo, FieldContent, FieldContext,
    NoteContent, NoteContext, PageFieldScan, PaginationContext, ParagraphContextualSpacing,
    ParagraphMarkContext, ParagraphRunScan, ParagraphShadingContext, PictureCropContext,
    PlacedCharts, ReferencedNote, RunScan, RunScanContext, ScannedNoteReference,
    TableHeaderContext, TableParagraphSpacing, TableStyleContext, VmlTextBoxContext,
    VmlTextBoxInfo, WordWrapContext, WpgDrawingInfo, WrapContext, build_chart_context_from_xml,
    build_note_context_from_xml, build_wrap_context_from_xml, content_length,
    extract_column_layout_from_section_property, is_note_reference_run, place_drawing,
    read_zip_text, scan_column_layouts, scan_line_numbering, scan_page_borders,
    scan_page_numbering, scan_section_alignment, scan_style_paragraph_shading,
    scan_style_word_wrap, seq_identifier, toc_caption_identifier, toc_heading_depth,
};
use self::font_table::{FontTable, parse_font_table};
use self::inline_picture::turned_extents_stay_upright;
use self::lists::{
    ListNumber, NumInfo, NumberingContext, NumberingMap, StyleSuppliedIndents, TaggedElement,
    build_numbering_map, group_into_lists, label_paragraph,
};
use self::media::{
    DrawingTextBoxPlacement, describe_group, extract_drawing_image,
    extract_drawing_text_box_blocks, extract_shape_image, extract_vml_shape_text_box,
    group_picture_frame, hold_picture_lines, inline_drawing_box, inline_group_box,
    inline_picture_box, is_inline_shape_picture,
};
#[cfg(test)]
use self::sections::extract_page_size;
use self::sections::{
    HeaderFooterAssets, HeaderFooterStyleContext, LinkedStories, SectionHeaderFooterInputs,
    SectionOverrides, body_text_frame, build_flow_page_from_section, build_header_footer_assets,
    fixed_text_frame, section_page_numbering, top_margin_frame_box,
};
#[cfg(test)]
use self::styles::parse_ligatures_value;
use self::styles::{
    DOC_DEFAULT_STYLE_ID, LigatureRules, PairKerningRules, ResolvedStyle, StyleMap,
    TabStopOverride, apply_tab_stop_overrides, build_style_map, effective_frame_property,
    get_paragraph_style_id, merge_paragraph_style, merge_text_style, paragraph_style_frames,
    resolve_doc_default_text_style,
};
use self::tables::{ColumnsAtTable, convert_table, convert_table_in_text_box};
#[cfg(test)]
use self::text::{
    RunFontFamilies, extract_pair_kerning, extract_tab_stops, resolve_highlight_color,
};
use self::text::{
    ThemeFonts, WORD_SIZE_WITHOUT_RUN_DEFAULTS_HALF_POINTS, WORD_UNSTATED_FONT_SIZE_PT,
    extract_doc_default_paragraph_style, extract_doc_default_text_style_with_theme, extract_indent,
    extract_paragraph_style, extract_run_style, extract_run_style_id, extract_run_text,
    extract_run_text_reading_fields, extract_tab_stop_overrides, insert_east_asian_auto_space,
    is_column_break, is_page_break, is_set_on_baseline, pair_kerning_from_half_points,
    parse_hex_color, parse_theme_fonts, resolve_hyperlink_url, states_automatic_color,
    take_clearing_break_markers, word_built_in_doc_defaults,
};

#[path = "docx_automatic_colors.rs"]
mod automatic_colors;
#[path = "docx_body_frames.rs"]
mod body_frames;
#[path = "docx_cell_decimal_tabs.rs"]
mod cell_decimal_tabs;
#[path = "docx_cell_diagonals.rs"]
mod cell_diagonals;
#[path = "docx_contexts.rs"]
mod contexts;
#[path = "docx_font_table.rs"]
mod font_table;
#[path = "docx_image_assets.rs"]
mod image_assets;
#[path = "docx_inline_picture.rs"]
mod inline_picture;
#[path = "docx_lists.rs"]
mod lists;
#[path = "docx_media.rs"]
mod media;
#[path = "docx_sections.rs"]
mod sections;
#[path = "docx_shading.rs"]
mod shading;
#[path = "docx_smartart.rs"]
mod smartart;
#[path = "docx_styles.rs"]
mod styles;
#[path = "docx_tables.rs"]
mod tables;
#[path = "docx_text.rs"]
mod text;

pub(super) use sections::parse_docx_shape_gradient;

/// Parser for DOCX (Office Open XML Word) documents.
pub struct DocxParser;

/// The gap Word's built-in `Normal` opens below a paragraph that states no
/// `w:spacing w:after` anywhere in its style hierarchy — `w:after="160"`.
///
/// Measured on native Word exports of a package that states no `w:spacing` at
/// all (Malgun Gothic 10.5pt, intra-paragraph pitch 18.24pt, paragraph pitch
/// 26.16pt): patching every `w:pPr` to `w:after="160"` reproduces the
/// untouched export exactly, `w:after="0"` pulls the page up 24.00pt over the
/// three gaps and `w:after="240"` pushes it down 12.00pt. Issue #1085, probe
/// `issue-1085-space-after-declared`.
pub(super) const WORD_BUILT_IN_NORMAL_SPACE_AFTER_PT: f64 = 8.0;

/// The same gap once the document declares `w:docDefaults/w:pPrDefault`:
/// ECMA-376 leaves an unstated `w:after` at zero, and the declaration is the
/// document taking the defaults over from Word's built-in `Normal`.
///
/// The element's mere presence is the whole signal — `<w:pPrDefault/>`,
/// `<w:pPrDefault><w:pPr/></w:pPrDefault>` and a `w:pPr` carrying only
/// `w:before` all export at the same baselines an explicit `w:after="0"` does,
/// while a `Normal` style carrying its own `w:pPr` keeps the 8pt (issue #1085,
/// probes `issue-1085-space-after-pprdefault` and `-default-shape`).
pub(super) const WORD_DECLARED_DEFAULT_SPACE_AFTER_PT: f64 = 0.0;

/// The `w:spacing w:after` to fall back on, by what `styles.xml` declares.
///
/// Recording it explicitly (rather than leaving `space_after` unset) also pins
/// the paragraph block's `below`, so Typst's own 1.2em default block spacing
/// cannot leak into the gap.
///
/// Line height is left to the renderer, which derives Word's single-spacing
/// pitch from the actual font metrics (issues #354, #452).
pub(super) fn word_compatible_paragraph_space_after_pt(
    paragraph_property_defaults_are_declared: bool,
) -> f64 {
    if paragraph_property_defaults_are_declared {
        WORD_DECLARED_DEFAULT_SPACE_AFTER_PT
    } else {
        WORD_BUILT_IN_NORMAL_SPACE_AFTER_PT
    }
}

fn apply_word_compatible_paragraph_defaults(
    style: &mut ParagraphStyle,
    paragraph_property_defaults_are_declared: bool,
) {
    style
        .space_after
        .get_or_insert(word_compatible_paragraph_space_after_pt(
            paragraph_property_defaults_are_declared,
        ));
}

#[derive(Clone)]
struct DocxImageAsset {
    data: Vec<u8>,
    format: ImageFormat,
}

/// Map from relationship ID to normalized image assets.
type ImageMap = HashMap<String, DocxImageAsset>;

/// Map from relationship ID → hyperlink URL.
type HyperlinkMap = HashMap<String, String>;

/// Build a lookup map from the DOCX's hyperlinks (reader-populated field).
/// The reader stores hyperlinks as `(rid, url, type)` in `docx.hyperlinks`.
fn build_hyperlink_map(docx: &docx_rs::Docx) -> HyperlinkMap {
    docx.hyperlinks
        .iter()
        .map(|(rid, url, _type)| (rid.clone(), url.clone()))
        .collect()
}

/// Build a lookup map from the DOCX's embedded images.
///
/// Metafiles are left to `build_document_metafile_image_map`.
fn build_image_map(docx: &docx_rs::Docx, warnings: &mut Vec<ConvertWarning>) -> ImageMap {
    docx.images
        .iter()
        .filter_map(|(id, _path, image, _png)| {
            let asset = image_assets::image_asset(&image.0, id, warnings)?;
            Some((id.clone(), asset))
        })
        .collect()
}

fn build_document_metafile_image_map<R: Read + std::io::Seek>(
    archive: &mut zip::ZipArchive<R>,
) -> ImageMap {
    let Some(relationships_xml) = read_zip_text(archive, "word/_rels/document.xml.rels") else {
        return ImageMap::new();
    };
    let mut reader = quick_xml::Reader::from_str(&relationships_xml);
    let mut relationships: Vec<(String, String)> = Vec::new();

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
                if is_image
                    && let (Some(id), Some(target)) = (id, target)
                    && has_metafile_extension(&target)
                {
                    relationships.push((id, target));
                }
            }
            Ok(quick_xml::events::Event::Eof) | Err(_) => break,
            _ => {}
        }
    }

    relationships
        .into_iter()
        .filter_map(|(id, target)| {
            let path = format!("word/{}", target.trim_start_matches('/'));
            let mut data: Vec<u8> = Vec::new();
            archive.by_name(&path).ok()?.read_to_end(&mut data).ok()?;
            let (data, format) = decode_metafile(&data)?;
            Some((id, DocxImageAsset { data, format }))
        })
        .collect()
}

/// Pre-parsed assets extracted from the DOCX ZIP archive before docx-rs parsing.
struct ZipPreParseAssets {
    metadata: crate::ir::Metadata,
    ctx: DocxConversionContext,
    chart_ctx: ChartContext,
    column_layouts: Vec<Option<ColumnLayout>>,
    page_numbering: Vec<Option<PageNumbering>>,
    page_borders: Vec<Option<crate::ir::PageBorders>>,
    line_numbering: Vec<Option<crate::ir::LineNumbering>>,
    section_alignment: Vec<Option<crate::ir::PageVerticalAlignment>>,
    metafile_images: ImageMap,
    theme_fonts: ThemeFonts,
    default_paragraph_style_id: Option<String>,
    style_paragraph_backgrounds: HashMap<String, Color>,
    style_word_wraps: HashMap<String, bool>,
    settings: LayoutSettings,
    /// Read from the raw `word/styles.xml` because docx-rs has no field for
    /// `w:kern` (issue #628).
    pair_kerning: PairKerningRules,
    /// Read from the raw `word/styles.xml` because docx-rs has no field for
    /// `w14:ligatures` (issue #2205).
    ligatures: LigatureRules,
    /// Read from the raw `word/styles.xml` because docx-rs has no field for
    /// `w:lang`.
    default_language: Option<DocumentLanguage>,
    /// Whether the package has a `word/styles.xml`; one without it takes
    /// Word's built-in document defaults (issue #2215).
    styles_part_is_present: bool,
    /// Whether `word/styles.xml` exists and declares no `w:rPrDefault`.
    run_defaults_are_missing: bool,
}

/// Build all pre-parse contexts from the DOCX ZIP in a single pass.
/// Falls back to empty contexts if the ZIP cannot be opened, letting
/// docx-rs produce a proper parse error downstream.
fn build_zip_preparse_assets(data: &[u8], warnings: &mut Vec<ConvertWarning>) -> ZipPreParseAssets {
    match crate::parser::open_zip(data) {
        Ok(mut archive) => {
            let metadata = crate::parser::metadata::extract_metadata_from_zip(&mut archive);
            let doc_xml = read_zip_text(&mut archive, "word/document.xml");
            let styles_xml = read_zip_text(&mut archive, "word/styles.xml");
            let default_paragraph_style_id = styles_xml
                .as_deref()
                .and_then(styles::scan_default_paragraph_style_id);
            let style_paragraph_backgrounds = scan_style_paragraph_shading(styles_xml.as_deref());
            let style_word_wraps = scan_style_word_wrap(styles_xml.as_deref());
            // Word writes the default paragraph style as `Normal`; docx-rs
            // writes it without the `w:default` flag.
            let default_language: Option<DocumentLanguage> =
                styles_xml.as_deref().and_then(|xml| {
                    styles::scan_default_language(
                        xml,
                        default_paragraph_style_id.as_deref().unwrap_or("Normal"),
                    )
                });
            let theme_xml = read_zip_text(&mut archive, "word/theme/theme1.xml");
            let settings_xml = read_zip_text(&mut archive, "word/settings.xml").unwrap_or_default();
            let settings = LayoutSettings::from_xml(&settings_xml);
            let theme_language =
                setting_attribute(&settings_xml, &["settings", "themeFontLang"], b"eastAsia")
                    .flatten();
            let word_compatibility_mode = extract_compatibility_mode(settings.declared_mode);
            let theme_fonts = theme_xml
                .as_deref()
                .map(|theme_xml| parse_theme_fonts(theme_xml, theme_language.as_deref()))
                .unwrap_or_default();
            let notes = build_note_context_from_xml(
                doc_xml.as_deref(),
                &mut archive,
                &theme_fonts,
                warnings,
            );
            let wraps = build_wrap_context_from_xml(doc_xml.as_deref());
            let drawing_text_boxes = DrawingTextBoxContext::from_xml_with_theme(
                doc_xml.as_deref(),
                theme_xml.as_deref(),
            );
            let drawing_shapes =
                DrawingShapeContext::from_xml_with_theme(doc_xml.as_deref(), theme_xml.as_deref());
            let table_headers = TableHeaderContext::from_xml(doc_xml.as_deref());
            let table_styles =
                TableStyleContext::from_xml(doc_xml.as_deref(), styles_xml.as_deref());
            let vml_text_boxes = VmlTextBoxContext::from_xml(doc_xml.as_deref());
            let mut chart_ctx = build_chart_context_from_xml(doc_xml.as_deref(), &mut archive);
            let picture_crops = PictureCropContext::from_xml(doc_xml.as_deref())
                .with_upright_turned_extents(turned_extents_stay_upright(settings.declared_mode));
            let placed_charts = chart_ctx.take_placed(&picture_crops);
            let column_layouts = doc_xml
                .as_deref()
                .map(scan_column_layouts)
                .unwrap_or_default();
            let page_borders = doc_xml
                .as_deref()
                .map(scan_page_borders)
                .unwrap_or_default();
            let section_alignment = doc_xml
                .as_deref()
                .map(scan_section_alignment)
                .unwrap_or_default();
            let line_numbering = doc_xml
                .as_deref()
                .map(scan_line_numbering)
                .unwrap_or_default();
            let page_numbering = doc_xml
                .as_deref()
                .map(scan_page_numbering)
                .unwrap_or_default();
            let bidi = BidiContext::from_xml(doc_xml.as_deref(), styles_xml.as_deref());
            let metafile_images = build_document_metafile_image_map(&mut archive);
            let ctx = DocxConversionContext {
                theme_fonts: theme_fonts.clone(),
                // Read with the document's body below.
                numbering: NumberingContext::default(),
                smartart: smartart::SmartArtContext::from_archive(
                    doc_xml.as_deref(),
                    theme_xml.as_deref(),
                    &mut archive,
                ),
                notes,
                wraps,
                picture_crops,
                placed_charts,
                drawing_text_boxes,
                drawing_shapes,
                table_headers,
                table_styles,
                vml_text_boxes,
                bidi,
                run_scan: RunScanContext::from_xml(doc_xml.as_deref()),
                paragraph_shading: ParagraphShadingContext::from_xml(doc_xml.as_deref()),
                word_wraps: WordWrapContext::from_xml(doc_xml.as_deref()),
                contextual_spacing: ContextualSpacingContext::from_xml(
                    doc_xml.as_deref(),
                    styles_xml.as_deref(),
                )
                .with_gaps_that_add_up(settings.gaps_add_up),
                // Modern Word ignores the switch that puts the mark on the next page.
                page_breaks_move_the_mark: word_compatibility_mode == WordCompatibilityMode::Legacy
                    && setting_is_on(
                        &settings_xml,
                        &["settings", "compat", "splitPgBreakAndParaMark"],
                    ),
                column_breaks_move_the_mark: std::cell::Cell::new(false),
                columns_at_table: std::cell::Cell::new(None),
                pagination: PaginationContext::from_xml(doc_xml.as_deref(), styles_xml.as_deref()),
                paragraph_marks: ParagraphMarkContext::from_xml(doc_xml.as_deref()),
                fields: FieldContext::for_body(doc_xml.as_deref()),
                default_paragraph_style_is_defined: styles_xml
                    .as_deref()
                    .is_some_and(styles::scan_defines_default_paragraph_style),
                // A package with no `word/styles.xml` at all declares no
                // paragraph defaults either, so it takes the built-in gap.
                paragraph_property_defaults_are_declared: styles_xml
                    .as_deref()
                    .is_some_and(styles::scan_declares_paragraph_property_defaults),
                word_compatibility_mode,
            };
            ZipPreParseAssets {
                metadata,
                ctx,
                chart_ctx,
                column_layouts,
                page_numbering,
                page_borders,
                line_numbering,
                section_alignment,
                metafile_images,
                theme_fonts,
                default_paragraph_style_id,
                style_paragraph_backgrounds,
                style_word_wraps,
                settings,
                pair_kerning: PairKerningRules::from_styles_xml(styles_xml.as_deref()),
                ligatures: LigatureRules::from_styles_xml(styles_xml.as_deref()),
                default_language,
                styles_part_is_present: styles_xml.is_some(),
                run_defaults_are_missing: styles_xml
                    .as_deref()
                    .is_some_and(|xml| !styles::scan_declares_run_property_defaults(xml)),
            }
        }
        Err(_) => ZipPreParseAssets {
            metadata: crate::ir::Metadata::default(),
            ctx: DocxConversionContext {
                theme_fonts: ThemeFonts::default(),
                numbering: NumberingContext::default(),
                smartart: smartart::SmartArtContext::default(),
                notes: NoteContext::empty(),
                wraps: WrapContext::empty(),
                picture_crops: PictureCropContext::default(),
                placed_charts: PlacedCharts::default(),
                drawing_text_boxes: DrawingTextBoxContext::from_xml(None),
                drawing_shapes: DrawingShapeContext::from_xml(None),
                table_headers: TableHeaderContext::from_xml(None),
                table_styles: TableStyleContext::from_xml(None, None),
                vml_text_boxes: VmlTextBoxContext::from_xml(None),
                bidi: BidiContext::from_xml(None, None),
                run_scan: RunScanContext::from_xml(None),
                paragraph_shading: ParagraphShadingContext::from_xml(None),
                word_wraps: WordWrapContext::from_xml(None),
                contextual_spacing: ContextualSpacingContext::from_xml(None, None),
                page_breaks_move_the_mark: false,
                column_breaks_move_the_mark: std::cell::Cell::new(false),
                columns_at_table: std::cell::Cell::new(None),
                pagination: PaginationContext::from_xml(None, None),
                paragraph_marks: ParagraphMarkContext::from_xml(None),
                fields: FieldContext::default(),
                default_paragraph_style_is_defined: false,
                paragraph_property_defaults_are_declared: false,
                word_compatibility_mode: WordCompatibilityMode::Legacy,
            },
            chart_ctx: ChartContext::default(),
            column_layouts: Vec::new(),
            page_numbering: Vec::new(),
            page_borders: Vec::new(),
            line_numbering: Vec::new(),
            section_alignment: Vec::new(),
            metafile_images: ImageMap::new(),
            theme_fonts: ThemeFonts::default(),
            default_paragraph_style_id: None,
            style_paragraph_backgrounds: HashMap::new(),
            style_word_wraps: HashMap::new(),
            settings: LayoutSettings::default(),
            pair_kerning: PairKerningRules::default(),
            ligatures: LigatureRules::default(),
            default_language: None,
            // docx-rs rejects a package that is not a ZIP, so nothing reads it.
            styles_part_is_present: true,
            run_defaults_are_missing: false,
        },
    }
}

impl Parser for DocxParser {
    fn parse(
        &self,
        data: &[u8],
        options: &ConvertOptions,
    ) -> Result<(Document, Vec<ConvertWarning>), ConvertError> {
        let (expanded, mut warnings) = super::docx_alt_chunk::expand(data)?;
        let (rewritten, equations) = super::docx_story_parts::rewrite(expanded.as_ref())?;
        let data = rewritten.as_ref();
        let ZipPreParseAssets {
            metadata,
            mut ctx,
            mut chart_ctx,
            column_layouts,
            page_numbering,
            page_borders,
            line_numbering,
            section_alignment,
            metafile_images,
            theme_fonts,
            default_paragraph_style_id,
            style_paragraph_backgrounds,
            style_word_wraps,
            settings,
            pair_kerning,
            ligatures,
            default_language,
            styles_part_is_present,
            run_defaults_are_missing,
        } = build_zip_preparse_assets(data, &mut warnings);

        warnings.append(&mut ctx.smartart.warnings);
        let word_compatibility_mode: WordCompatibilityMode = ctx.word_compatibility_mode;

        if section_alignment
            .iter()
            .flatten()
            .any(|alignment| *alignment == crate::ir::PageVerticalAlignment::Justified)
        {
            tracing::warn!(
                format = "DOCX",
                feature = "section vertical justification",
                fallback = "top",
                "Unsupported section alignment"
            );
            warnings.push(ConvertWarning::ParseSkipped {
                format: "DOCX".to_string(),
                reason: "Section vertical justification is unsupported; rendering at the top"
                    .to_string(),
            });
        }
        let mut docx = docx_rs::read_docx_with_options(
            data,
            docx_rs::ReadDocxOptions::default().with_image_previews(false),
        )
        .map_err(|e| crate::parser::parse_err(format!("Failed to parse DOCX (docx-rs): {e}")))?;
        // docx-rs leaves `Styles` empty when it finds no styles part; the
        // comparison keeps a part it found elsewhere through its relationship.
        if !styles_part_is_present && docx.styles == docx_rs::Styles::new() {
            tracing::debug!(
                format = "DOCX",
                "No styles part; applying Word's built-in document defaults"
            );
            docx.styles.doc_defaults = word_built_in_doc_defaults(&theme_fonts);
        }
        if run_defaults_are_missing {
            docx.styles.doc_defaults = docx
                .styles
                .doc_defaults
                .size(WORD_SIZE_WITHOUT_RUN_DEFAULTS_HALF_POINTS);
        }

        let numbering_xml = zip::ZipArchive::new(std::io::Cursor::new(data))
            .ok()
            .and_then(|mut archive| read_zip_text(&mut archive, "word/numbering.xml"));
        if let Some(xml) = numbering_xml {
            contexts::normalize_legal_numbering(&xml, &mut docx.numberings);
        }

        // Populate locale-specific footnote/endnote style IDs from docx styles
        ctx.notes.populate_style_ids(&docx.styles);

        let mut images = build_image_map(&docx, &mut warnings);
        images.extend(metafile_images);
        let hyperlinks = build_hyperlink_map(&docx);
        let style_map = build_style_map(
            &docx.styles,
            &theme_fonts,
            default_paragraph_style_id.as_deref(),
            &style_paragraph_backgrounds,
            &style_word_wraps,
            &pair_kerning,
            &ligatures,
        );
        ctx.numbering = NumberingContext::new(
            build_numbering_map(&docx.numberings, &style_map, &theme_fonts),
            &docx.styles,
        );

        let header_footer_styles = HeaderFooterStyleContext {
            numbering: &ctx.numbering,
            style_map: &style_map,
            theme_fonts: &theme_fonts,
            paragraph_property_defaults_are_declared: ctx.paragraph_property_defaults_are_declared,
            word_compatibility_mode,
        };

        // Reopen the archive after building the style map so headers and
        // footers resolve `w:spacing w:after` through the same style cascade
        // as body paragraphs (#1195).
        let header_footer_assets: HeaderFooterAssets = crate::parser::open_zip(data)
            .map(|mut archive| {
                build_header_footer_assets(
                    &mut archive,
                    header_footer_styles,
                    turned_extents_stay_upright(settings.declared_mode),
                    &mut warnings,
                )
            })
            .unwrap_or_default();
        let mut elements: Vec<TaggedElement> = Vec::new();
        let mut pages: Vec<Page> = Vec::new();
        // Each section's headers and footers as the next section links to them,
        // kept apart from `pages` because a section passes on types it does not
        // show, such as a `first` one without `w:titlePg` (issue #2224).
        let mut linked_stories = LinkedStories::default();
        let LayoutSettings {
            even_pages_differ,
            gutter_at_top,
            line_grid_snaps_cell_lines,
            ..
        } = settings;
        let mut section_layout_index: usize = 0;
        // The body index the current section's first child sits at.
        let mut section_start: usize = 0;
        // The paragraphs, tables and content controls before the child.
        let mut block_index: usize = 0;
        // The `w:after` of an empty section mark that took no line before a
        // continuous section, until that section's first block takes it.
        let mut section_mark_after: Option<f64> = None;
        let mut body_frames = BodyFrames::new(
            &docx.document.children,
            &paragraph_style_frames(&docx.styles),
            default_paragraph_style_id.as_deref(),
            word_compatibility_mode == WordCompatibilityMode::Word2013OrLater,
        );
        let page_setup = |section: &docx_rs::SectionProperty| {
            let (size, margins) = sections::extract_page_setup(section, gutter_at_top);
            (options.resolve_page_size(size), margins)
        };
        let relative_boxes = ctx.drawing_text_boxes.needs_page_setup();
        let mut section_starts_continuously = false;
        for (idx, child) in docx.document.children.iter().enumerate() {
            // Read the opening break and dimensions from the closing mark
            // once for the body loop. The first section starts at the page
            // top, so only relative boxes need its dimensions early.
            if idx == section_start && (idx > 0 || relative_boxes) {
                let section = section_properties(&docx.document.children[idx..])
                    .next()
                    .unwrap_or(&docx.document.section_property);
                section_starts_continuously =
                    idx > 0 && section.section_type == Some(docx_rs::SectionType::Continuous);
                ctx.drawing_text_boxes.page_setup = Some(page_setup(section));
            }
            // A removed paragraph mark merges into the next paragraph; zero-width
            // bookmark/comment markers leave it pending. Tables, TOCs, and
            // section boundaries start separate flow blocks, so flush it here.
            if matches!(
                child,
                docx_rs::DocumentChild::Table(_)
                    | docx_rs::DocumentChild::TableOfContents(_)
                    | docx_rs::DocumentChild::Section(_)
            ) && let Some(block) = withheld_paragraph_block(&ctx)
            {
                elements.push(TaggedElement::Plain(vec![block]));
            }
            let columns: Option<&ColumnLayout> = column_layouts
                .get(section_layout_index)
                .and_then(Option::as_ref);
            // TODO(#1874): the mark takes that line in columns of equal width as well, where
            // it is still dropped.
            ctx.column_breaks_move_the_mark
                .set(columns.is_some_and(ColumnLayout::columns_differ));
            ctx.columns_at_table.set(
                columns
                    .filter(|_| matches!(child, docx_rs::DocumentChild::Table(_)))
                    .and_then(|columns| ColumnsAtTable::after(columns, &elements)),
            );
            let mut dropped_mark_after: Option<f64> = None;
            let is_at_page_top: bool = stands_at_page_top(&elements, !section_starts_continuously);
            let mut charts_below: Vec<TaggedElement> = Vec::new();
            if is_body_block(child) {
                charts_below.extend(
                    chart_ctx
                        .take(block_index)
                        .into_iter()
                        .map(|chart| TaggedElement::Plain(vec![Block::Chart(Box::new(chart))])),
                );
                block_index += 1;
            }
            let result = std::panic::catch_unwind(std::panic::AssertUnwindSafe(|| match child {
                docx_rs::DocumentChild::Paragraph(para) => {
                    let mut tagged: Vec<TaggedElement> = convert_paragraph_element(
                        para,
                        &images,
                        &hyperlinks,
                        &style_map,
                        &ctx,
                        is_at_page_top,
                    );
                    let flow_index: usize = body_frames.flow_range(idx).start;
                    tagged = body_frames.place_paragraph(&mut elements, para, tagged, flow_index);
                    tagged.append(&mut charts_below);
                    if para.property.section_property.is_some()
                        && !body_frames.is_framed(flow_index)
                        && is_blank_paragraph_output(&tagged)
                        && !empty_section_mark_keeps_line(
                            &docx.document.children,
                            section_start,
                            idx,
                            elements.last(),
                            word_compatibility_mode,
                            &docx.document.section_property,
                        )
                    {
                        tracing::debug!(
                            format = "DOCX",
                            body_index = idx,
                            "Empty section mark takes no line"
                        );
                        // After a page or column break the next section opens
                        // at a page or column top, which has no gap to share.
                        if next_section_starts_continuously(
                            &docx.document.children,
                            idx,
                            &docx.document.section_property,
                        ) && !ends_with_layout_break(elements.last())
                        {
                            dropped_mark_after = blank_paragraph_space_after(&tagged);
                        }
                        tagged.clear();
                    }
                    tagged
                }
                docx_rs::DocumentChild::Table(table) => {
                    let tagged: Vec<TaggedElement> =
                        vec![TaggedElement::Plain(vec![convert_body_table_block(
                            table,
                            &images,
                            &hyperlinks,
                            &style_map,
                            &ctx,
                        )])];
                    let flow_index: usize = body_frames.flow_range(idx).start;
                    let mut placed: Vec<TaggedElement> =
                        body_frames.place_table(&mut elements, tagged, flow_index);
                    placed.append(&mut charts_below);
                    placed
                }
                docx_rs::DocumentChild::StructuredDataTag(_) => {
                    for flow_index in body_frames.flow_range(idx) {
                        let mut placed: Vec<TaggedElement> = match body_frames.child(flow_index) {
                            FlowChild::Paragraph(para) => {
                                let is_at_page_top: bool =
                                    stands_at_page_top(&elements, !section_starts_continuously);
                                let tagged: Vec<TaggedElement> = convert_paragraph_element(
                                    para,
                                    &images,
                                    &hyperlinks,
                                    &style_map,
                                    &ctx,
                                    is_at_page_top,
                                );
                                body_frames.place_paragraph(&mut elements, para, tagged, flow_index)
                            }
                            FlowChild::Table(table) => {
                                let tagged: Vec<TaggedElement> =
                                    vec![TaggedElement::Plain(vec![convert_body_table_block(
                                        table,
                                        &images,
                                        &hyperlinks,
                                        &style_map,
                                        &ctx,
                                    )])];
                                body_frames.place_table(&mut elements, tagged, flow_index)
                            }
                            FlowChild::Other => Vec::new(),
                        };
                        if let Some(mark_after) = section_mark_after.take() {
                            pass_on_section_mark_after(&mut placed, mark_after);
                        }
                        // The next child joins the frame that it shares with this one only
                        // while that frame is the last element.
                        elements.extend(placed);
                    }
                    charts_below
                }
                docx_rs::DocumentChild::BookmarkStart(_)
                | docx_rs::DocumentChild::BookmarkEnd(_)
                | docx_rs::DocumentChild::CommentStart(_)
                | docx_rs::DocumentChild::CommentEnd(_) => vec![],
                _ => vec![TaggedElement::Plain(vec![])],
            }));

            match result {
                Ok(mut elems) => {
                    if is_body_block(child)
                        && let Some(mark_after) = section_mark_after.take()
                    {
                        pass_on_section_mark_after(&mut elems, mark_after);
                    }
                    elements.extend(elems);
                }
                Err(panic_info) => {
                    let detail = if let Some(s) = panic_info.downcast_ref::<String>() {
                        s.clone()
                    } else if let Some(s) = panic_info.downcast_ref::<&str>() {
                        (*s).to_string()
                    } else {
                        "unknown panic".to_string()
                    };
                    warnings.push(ConvertWarning::ParseSkipped {
                        format: "DOCX".to_string(),
                        reason: format!(
                            "upstream panic caught (docx-rs): element at index {idx}: {detail}"
                        ),
                    });
                }
            }
            if dropped_mark_after.is_some() {
                section_mark_after = dropped_mark_after;
            }

            if let docx_rs::DocumentChild::Paragraph(para) = child
                && let Some(section_prop) = para.property.section_property.as_ref()
            {
                // The section closes here, so a paragraph still withheld has no
                // later paragraph in this flow to merge into (issue #1710).
                if let Some(block) = withheld_paragraph_block(&ctx) {
                    elements.push(TaggedElement::Plain(vec![block]));
                }
                let column_layout = match column_layouts.get(section_layout_index) {
                    Some(layout) => layout.clone(),
                    None => extract_column_layout_from_section_property(section_prop),
                };
                let (flow_page, section_stories) = build_flow_page_from_section(
                    section_prop,
                    std::mem::take(&mut elements),
                    ctx.numbering.numberings(),
                    SectionHeaderFooterInputs {
                        assets: &header_footer_assets,
                        inherited: &linked_stories,
                        even_pages_differ,
                    },
                    SectionOverrides {
                        column_layout,
                        page_numbering: section_page_numbering(
                            page_numbering.get(section_layout_index).copied().flatten(),
                            section_prop.section_type,
                            pages.is_empty(),
                            even_pages_differ,
                        ),
                        page_borders: page_borders.get(section_layout_index).cloned().flatten(),
                        line_numbering: line_numbering.get(section_layout_index).cloned().flatten(),
                        vertical_alignment: section_alignment
                            .get(section_layout_index)
                            .copied()
                            .flatten(),
                        page_setup: ctx
                            .drawing_text_boxes
                            .page_setup
                            .take()
                            .unwrap_or_else(|| page_setup(section_prop)),
                        line_grid_snaps_cell_lines,
                    },
                    header_footer_styles,
                    &mut warnings,
                );
                linked_stories = section_stories;
                section_start = idx + 1;
                pages.push(
                    if section_prop.section_type == Some(docx_rs::SectionType::Continuous) {
                        Page::FlowContinuous(flow_page)
                    } else {
                        Page::Flow(flow_page)
                    },
                );
                section_layout_index += 1;
            }
        }

        // The body ends, so nothing is left to merge a withheld paragraph into.
        if let Some(block) = withheld_paragraph_block(&ctx) {
            elements.push(TaggedElement::Plain(vec![block]));
        }
        let final_column_layout = match column_layouts.get(section_layout_index) {
            Some(layout) => layout.clone(),
            None => extract_column_layout_from_section_property(&docx.document.section_property),
        };
        let (final_flow_page, _) = build_flow_page_from_section(
            &docx.document.section_property,
            elements,
            ctx.numbering.numberings(),
            SectionHeaderFooterInputs {
                assets: &header_footer_assets,
                inherited: &linked_stories,
                even_pages_differ,
            },
            SectionOverrides {
                column_layout: final_column_layout,
                page_numbering: section_page_numbering(
                    page_numbering.get(section_layout_index).copied().flatten(),
                    docx.document.section_property.section_type,
                    pages.is_empty(),
                    even_pages_differ,
                ),
                page_borders: page_borders.get(section_layout_index).cloned().flatten(),
                line_numbering: line_numbering.get(section_layout_index).cloned().flatten(),
                vertical_alignment: section_alignment
                    .get(section_layout_index)
                    .copied()
                    .flatten(),
                page_setup: ctx
                    .drawing_text_boxes
                    .page_setup
                    .take()
                    .unwrap_or_else(|| page_setup(&docx.document.section_property)),
                line_grid_snaps_cell_lines,
            },
            header_footer_styles,
            &mut warnings,
        );
        pages.push(
            if docx.document.section_property.section_type == Some(docx_rs::SectionType::Continuous)
            {
                Page::FlowContinuous(final_flow_page)
            } else {
                Page::Flow(final_flow_page)
            },
        );

        // The renderer can isolate explicit pages, but has no physical-page
        // boundaries for automatic flow inside differing continuous sections.
        let alignment = |page: &Page| match page {
            Page::Flow(flow) | Page::FlowContinuous(flow) => match flow.vertical_alignment {
                Some(crate::ir::PageVerticalAlignment::Center) => {
                    crate::ir::PageVerticalAlignment::Center
                }
                Some(crate::ir::PageVerticalAlignment::Bottom) => {
                    crate::ir::PageVerticalAlignment::Bottom
                }
                _ => crate::ir::PageVerticalAlignment::Top,
            },
            _ => crate::ir::PageVerticalAlignment::Top,
        };
        if pages.windows(2).any(|pair| {
            matches!(pair[1], Page::FlowContinuous(_)) && alignment(&pair[0]) != alignment(&pair[1])
        }) {
            tracing::warn!(
                format = "DOCX",
                feature = "mixed continuous section alignment",
                fallback = "top within shared explicit segment",
                "Automatic pagination alignment is approximate"
            );
            warnings.push(ConvertWarning::ParseSkipped {
                format: "DOCX".to_string(),
                reason: "Mixed continuous section alignment is approximate during automatic pagination; explicit page breaks delimit the top-aligned shared segment".to_string(),
            });
        }

        let font_table: FontTable = crate::parser::open_zip(data)
            .ok()
            .and_then(|mut archive| read_zip_text(&mut archive, "word/fontTable.xml"))
            .map(|xml| parse_font_table(&xml))
            .unwrap_or_default();

        equations.set_in(&mut pages);
        if settings.gaps_add_up {
            super::docx_paragraph_gaps::add_up_paragraph_gaps(&mut pages);
        }
        automatic_colors::resolve_automatic_colors(&mut pages);

        Ok((
            Document {
                metadata,
                pages,
                styles: StyleSheet {
                    default_tab_stop_pt: settings.default_tab_stop_pt,
                    default_text: Some(resolve_doc_default_text_style(
                        &docx.styles,
                        &theme_fonts,
                        &pair_kerning,
                        &ligatures,
                    )),
                    word_compatibility_mode: Some(word_compatibility_mode),
                    word_trailing_spaces: Some(settings.trailing_spaces),
                    default_language,
                    hyphenates_automatically: settings.hyphenates_automatically,
                    declared_font_classes: font_table.classes,
                    alternate_font_names: font_table.alternate_names,
                    ..StyleSheet::default()
                },
            },
            warnings,
        ))
    }
}

/// `w:defaultTabStop w:val` from `word/settings.xml`, in points. Read from
/// the raw part because docx-rs substitutes its own default when the
/// element is absent, erasing the absent-vs-explicit distinction the
/// East Asian fallback depends on (issue #393).
fn extract_default_tab_stop_pt(settings_xml: &str) -> Option<f64> {
    let element_start: usize = settings_xml.find("<w:defaultTabStop")?;
    let rest: &str = &settings_xml[element_start..];
    let value_start: usize = rest.find("w:val=\"")? + 7;
    let value_end: usize = rest[value_start..].find('"')? + value_start;
    let twips: f64 = rest[value_start..value_end].parse().ok()?;
    (twips > 0.0).then_some(twips / 20.0)
}

/// The layout engine Word lays this package out with, from the
/// `compatibilityMode` compatibility setting in `word/settings.xml`.
///
/// Read from the raw part for the same reason `w:defaultTabStop` is: docx-rs
/// models `w:compat` only as the flags it writes itself, so the setting cannot
/// be reached through its document tree.
///
/// A package that carries no setting — no `word/settings.xml` at all, or one
/// with no `compatibilityMode` — is a pre-2013 document to Word, so absence is
/// [`WordCompatibilityMode::Legacy`] rather than an unknown. The attribute
/// order is not fixed: native Word writes `w:val` first, docx-rs writes it
/// last.
fn extract_compatibility_mode(declared_mode: Option<u32>) -> WordCompatibilityMode {
    if declared_mode.is_some_and(|mode| mode >= 15) {
        WordCompatibilityMode::Word2013OrLater
    } else {
        WordCompatibilityMode::Legacy
    }
}

/// The layout choices needed again after parsing the body. Read these from
/// the same settings part as the theme language so the revision history
/// that Word stores there is decompressed only once for these lookups.
#[derive(Default)]
struct LayoutSettings {
    declared_mode: Option<u32>,
    default_tab_stop_pt: Option<f64>,
    trailing_spaces: WordTrailingSpaces,
    even_pages_differ: bool,
    gutter_at_top: bool,
    line_grid_snaps_cell_lines: bool,
    /// Keep both the space below a paragraph and the space above the next one.
    gaps_add_up: bool,
    /// TODO(docx-rs parses no hyphenation controls): the paragraph-level
    /// `w:suppressAutoHyphens` and the document's `w:doNotHyphenateCaps`,
    /// `w:hyphenationZone` and `w:consecutiveHyphenLimit` are not honoured yet.
    hyphenates_automatically: bool,
}

impl LayoutSettings {
    fn from_xml(xml: &str) -> Self {
        let compat = |name: &str| setting_is_on(xml, &["settings", "compat", name]);
        Self {
            declared_mode: compatibility_mode_of_settings(xml),
            default_tab_stop_pt: extract_default_tab_stop_pt(xml),
            trailing_spaces: WordTrailingSpaces {
                wrap: compat("wrapTrailSpaces"),
                underline: compat("ulTrailSpace"),
            },
            even_pages_differ: setting_is_on(xml, &["settings", "evenAndOddHeaders"]),
            gutter_at_top: setting_is_on(xml, &["settings", "gutterAtTop"]),
            line_grid_snaps_cell_lines: compat("adjustLineHeightInTable"),
            gaps_add_up: compat("doNotUseHTMLParagraphAutoSpacing"),
            hyphenates_automatically: setting_is_on(xml, &["settings", "autoHyphenation"]),
        }
    }
}

/// Whether `word/settings.xml` enables the flag at `path`. Reading the raw
/// part gives all flags the same path, namespace and explicit-value checks,
/// including those that docx-rs does not expose.
fn setting_is_on(settings_xml: &str, path: &[&str]) -> bool {
    let Some(value) = setting_attribute(settings_xml, path, b"val") else {
        return false;
    };
    let enabled: bool = value
        .as_deref()
        .is_none_or(|value| matches!(value, "1" | "true" | "on"));
    tracing::debug!(setting = path.last().copied(), enabled, "Read DOCX setting");
    enabled
}

/// The attribute `attribute` of the setting that stands at `path` from the root
/// of `word/settings.xml`: `None` without the setting, and `Some(None)` where
/// the setting does not state the attribute.
fn setting_attribute(
    settings_xml: &str,
    path: &[&str],
    attribute: &[u8],
) -> Option<Option<String>> {
    use quick_xml::events::Event;
    use quick_xml::name::ResolveResult;

    // Most flags are absent. A negative search avoids parsing thousands
    // of revision IDs. Only the namespace-aware parser can confirm a match.
    if !settings_xml.contains(*path.last()?) {
        return None;
    }
    let is_word_namespace = |namespace: ResolveResult<'_>| {
        matches!(namespace, ResolveResult::Bound(namespace) if matches!(
            namespace.as_ref(),
            b"http://schemas.openxmlformats.org/wordprocessingml/2006/main"
                | b"http://purl.oclc.org/ooxml/wordprocessingml/main"
        ))
    };
    let mut reader = quick_xml::reader::NsReader::from_str(settings_xml);
    let mut depth: usize = 0;
    // How many of the open elements are the ones that `path` names. A setting
    // is never text in a comment or an identically named element elsewhere.
    let mut on_path: usize = 0;
    loop {
        match reader.read_event() {
            Ok(event @ (Event::Start(_) | Event::Empty(_))) => {
                let has_children: bool = matches!(event, Event::Start(_));
                let (Event::Start(element) | Event::Empty(element)) = event else {
                    unreachable!("matched above");
                };
                let (namespace, name) = reader.resolver().resolve_element(element.name());
                let is_on_path: bool = on_path == depth
                    && is_word_namespace(namespace)
                    && path
                        .get(depth)
                        .is_some_and(|kind| kind.as_bytes() == name.as_ref());
                if depth == 0 && !is_on_path {
                    return None;
                }
                if is_on_path && depth + 1 == path.len() {
                    return Some(element.attributes().flatten().find_map(|stated| {
                        let (namespace, name) = reader.resolver().resolve_attribute(stated.key);
                        (is_word_namespace(namespace) && name.as_ref() == attribute)
                            .then(|| {
                                stated
                                    .normalized_value(OOXML_XML_VERSION)
                                    .ok()
                                    .map(|value| value.into_owned())
                            })
                            .flatten()
                    }));
                }
                if has_children {
                    on_path += usize::from(is_on_path);
                    depth += 1;
                }
            }
            Ok(Event::End(_)) => {
                depth = depth.saturating_sub(1);
                on_path = on_path.min(depth);
                if depth == 0 {
                    return None;
                }
            }
            Ok(Event::Eof) | Err(_) => return None,
            _ => {}
        }
    }
}

fn compatibility_mode_of_settings(settings_xml: &str) -> Option<u32> {
    settings_xml
        .split("<w:compatSetting")
        .skip(1)
        // Split on the tag's own end so a setting written open rather than
        // self-closing cannot swallow the ones after it.
        .filter_map(|element| element.split_once('>').map(|(attributes, _)| attributes))
        .find(|attributes| attributes.contains(r#"w:name="compatibilityMode""#))
        .and_then(|attributes| {
            let value_start: usize = attributes.find(r#"w:val=""#)? + r#"w:val=""#.len();
            let rest: &str = &attributes[value_start..];
            let value_end: usize = rest.find('"')?;
            rest[..value_end].parse().ok()
        })
}

/// Which indents a paragraph with a direct `w:numPr` takes from its style
/// chain because its own `w:ind` does not state them. None when the numbering
/// comes from the style.
fn style_supplied_indents(para: &docx_rs::Paragraph, style_map: &StyleMap) -> StyleSuppliedIndents {
    if !para.has_numbering {
        return StyleSuppliedIndents::default();
    }
    let (left, _, first_line) = extract_indent(&para.property.indent);
    let style: Option<&ParagraphStyle> = get_paragraph_style_id(&para.property)
        .and_then(|id| style_map.get(id))
        .or_else(|| style_map.get(DOC_DEFAULT_STYLE_ID))
        .map(|resolved| &resolved.paragraph);
    StyleSuppliedIndents {
        left: left.is_none() && style.is_some_and(|style| style.indent_left.is_some()),
        first_line: first_line.is_none()
            && style.is_some_and(|style| style.indent_first_line.is_some()),
    }
}

fn convert_body_table_block(
    source_table: &docx_rs::Table,
    images: &ImageMap,
    hyperlinks: &HyperlinkMap,
    style_map: &StyleMap,
    ctx: &DocxConversionContext,
) -> Block {
    // Read before the conversion consumes the table's scan entry.
    let vertical_from_text_twips: (Option<f64>, Option<f64>) =
        ctx.table_headers.next_vertical_from_text_twips();
    let table: Table = convert_table(source_table, images, hyperlinks, style_map, ctx, 0);
    match sections::floating_table_frame(source_table, &table, vertical_from_text_twips) {
        Some(frame) => Block::FloatingTable(Box::new(FloatingTable { table, frame })),
        None => Block::Table(table),
    }
}

/// The formatting a numbered paragraph's list label takes before its level's
/// own `w:rPr`: the paragraph mark's run properties, resolved through the
/// cascade a run takes, so `w:pPr/w:rPr` outranks the `w:pStyle` and both
/// outrank `w:rPrDefault`. Word formats the label this way whatever the
/// item's runs state (issue #2337).
///
/// The mark's underline, shading, vertical position and small capitals stay off
/// the label, as LibreOffice's `IsIgnoredCharFormatForNumbering` and
/// `checkApplyParagraphMarkFormatToNumbering` record for Word.
fn numbering_label_style(
    para: &docx_rs::Paragraph,
    style_map: &StyleMap,
    theme_fonts: &ThemeFonts,
) -> TextStyle {
    let resolved_style: Option<&ResolvedStyle> = get_paragraph_style_id(&para.property)
        .and_then(|id| style_map.get(id))
        .or_else(|| style_map.get(DOC_DEFAULT_STYLE_ID));
    let mut style: TextStyle = resolve_run_style(
        &para.property.run_property,
        resolved_style,
        style_map,
        theme_fonts,
    );
    style.underline = None;
    style.shading = None;
    style.vertical_align = None;
    style.baseline_shift = None;
    style.raise_pt = None;
    style.small_caps = None;
    style
}

/// A list paragraph's level, and which indents its style chain states over it.
fn list_level_of(
    para: &docx_rs::Paragraph,
    style_map: &StyleMap,
    ctx: &DocxConversionContext,
) -> Option<NumInfo> {
    let mut info: NumInfo = ctx.numbering.num_info(para)?;
    info.style_supplied_indents = style_supplied_indents(para, style_map);
    Some(info)
}

/// Which of the blocks a list paragraph became starts with its label: the first with
/// text, or the first paragraph when none has any.
fn labelled_block_index(blocks: &[Block]) -> Option<usize> {
    let paragraph_index = |has_text: bool| {
        blocks.iter().position(|block| {
            matches!(block, Block::Paragraph(paragraph) if !has_text || !paragraph.runs.is_empty())
        })
    };
    paragraph_index(true).or_else(|| paragraph_index(false))
}

/// [`convert_paragraph_blocks`], with the label of a list paragraph drawn in its first
/// line. For table cells and text boxes, whose paragraphs are not grouped into lists.
///
/// `counts_empty` is false in a cell a vertical merge hides: Word counts the list
/// paragraphs there that have text, but not an empty one (measured in Word for Mac
/// 16.118).
#[allow(clippy::too_many_arguments)]
fn convert_labelled_paragraph_blocks(
    para: &docx_rs::Paragraph,
    out: &mut Vec<Block>,
    images: &ImageMap,
    hyperlinks: &HyperlinkMap,
    style_map: &StyleMap,
    ctx: &DocxConversionContext,
    table_spacing: Option<TableParagraphSpacing>,
    counts_empty: bool,
) {
    let start: usize = out.len();
    convert_paragraph_blocks(
        para,
        out,
        images,
        hyperlinks,
        style_map,
        ctx,
        ParagraphPlace {
            table_spacing,
            ..ParagraphPlace::default()
        },
    );
    if ctx.paragraph_marks.is_withholding() {
        count_hidden_list_paragraph(para, style_map, ctx);
        return;
    }
    let Some(info) = list_level_of(para, style_map, ctx) else {
        return;
    };
    let blocks: &mut [Block] = &mut out[start..];
    let is_empty: bool =
        matches!(blocks, [Block::Paragraph(paragraph)] if paragraph.runs.is_empty());
    if is_empty && !counts_empty {
        return;
    }
    let number = ctx.numbering.count(&info);
    // TODO(floating shapes): a paragraph of only an anchored shape or a break has no line
    // for its label.
    let Some(Block::Paragraph(paragraph)) =
        labelled_block_index(blocks).map(|index| &mut blocks[index])
    else {
        return;
    };
    paragraph.style.numbering_label_style = Some(Box::new(numbering_label_style(
        para,
        style_map,
        &ctx.theme_fonts,
    )));
    label_paragraph(paragraph, &info, number, ctx.numbering.numberings());
}

/// Whether nothing of a paragraph shows, not even its line, although the document needs
/// it. [`super::docx_hidden_text`] leaves a `w:vanish` in the mark of only such a one.
fn is_hidden(para: &docx_rs::Paragraph) -> bool {
    para.property.run_property.vanish.is_some()
}

/// Give a hidden paragraph its place in its list, where Word skips its number.
fn count_hidden_list_paragraph(
    para: &docx_rs::Paragraph,
    style_map: &StyleMap,
    ctx: &DocxConversionContext,
) {
    if is_hidden(para)
        && para.property.section_property.is_none()
        && let Some(info) = list_level_of(para, style_map, ctx)
    {
        ctx.numbering.count_hidden(&info);
    }
}

/// Convert one docx-rs paragraph into its ordered plain blocks and list paragraph.
/// A numbered paragraph can produce multiple elements when breaks or images surround its text.
/// `is_at_page_top` says that nothing is above the paragraph on its page.
fn convert_paragraph_element(
    para: &docx_rs::Paragraph,
    images: &ImageMap,
    hyperlinks: &HyperlinkMap,
    style_map: &StyleMap,
    ctx: &DocxConversionContext,
    is_at_page_top: bool,
) -> Vec<TaggedElement> {
    let num_info: Option<NumInfo> = list_level_of(para, style_map, ctx);

    // Build the paragraph IR
    let mut blocks = Vec::new();
    let place = ParagraphPlace {
        is_in_page_flow: true,
        is_at_page_top,
        ..ParagraphPlace::default()
    };
    convert_paragraph_blocks(para, &mut blocks, images, hyperlinks, style_map, ctx, place);

    // A paragraph whose mark a tracked deletion or move removed is held back
    // for the paragraph it merges into, so it contributes no element of its own
    // here. An empty one would do: `group_into_lists` ends the list it is
    // grouping at any element, so the items after the origin would start a
    // second list (issue #1710).
    if ctx.paragraph_marks.is_withholding() {
        count_hidden_list_paragraph(para, style_map, ctx);
        return if blocks.is_empty() {
            Vec::new()
        } else {
            vec![TaggedElement::Plain(blocks)]
        };
    }

    let Some(info) = num_info else {
        return vec![TaggedElement::Plain(blocks)];
    };

    // Word neither counts nor labels an empty paragraph that ends a section (measured
    // in Word for Mac 16.118).
    if para.property.section_property.is_some() && paint_nothing(&blocks) {
        return vec![TaggedElement::Plain(blocks)];
    }

    let number: ListNumber = ctx.numbering.count(&info);
    let labelled_index: Option<usize> = labelled_block_index(&blocks);
    let mut tagged: Vec<TaggedElement> = Vec::new();
    let mut plain_blocks: Vec<Block> = Vec::new();
    for (index, block) in blocks.into_iter().enumerate() {
        let mut paragraph: Paragraph = match block {
            Block::Paragraph(paragraph) if labelled_index == Some(index) => paragraph,
            other => {
                plain_blocks.push(other);
                continue;
            }
        };

        if !plain_blocks.is_empty() {
            tagged.push(TaggedElement::Plain(std::mem::take(&mut plain_blocks)));
        }
        apply_word_compatible_paragraph_defaults(
            &mut paragraph.style,
            ctx.paragraph_property_defaults_are_declared,
        );
        paragraph.style.numbering_label_style = Some(Box::new(numbering_label_style(
            para,
            style_map,
            &ctx.theme_fonts,
        )));
        tagged.push(TaggedElement::ListParagraph {
            info: info.clone(),
            number: number.clone(),
            paragraph: Box::new(paragraph),
        });
    }
    if !plain_blocks.is_empty() {
        tagged.push(TaggedElement::Plain(plain_blocks));
    }
    tagged
}

/// Build a text `Run` from extracted text, merging explicit run styling with the
/// resolved paragraph style. Returns `None` when the text is empty, so callers
/// can skip empty runs without duplicating the emptiness check.
fn build_text_run(
    text: String,
    run_property: &docx_rs::RunProperty,
    resolved_style: Option<&ResolvedStyle>,
    style_map: &StyleMap,
    theme_fonts: &ThemeFonts,
    href: Option<String>,
) -> Option<Run> {
    if text.is_empty() {
        return None;
    }
    Some(Run {
        text,
        style: resolve_run_style(run_property, resolved_style, style_map, theme_fonts),
        href: href.map(LinkTarget::Url),
        footnote: None,
        inline_box: None,
    })
}

/// A run's formatting with everything it inherits already folded in: the
/// referenced character style beneath its explicit properties, then the
/// paragraph style beneath both.
///
/// Header and footer runs resolve through here too, so a `w:pStyle`'s `w:sz`
/// reaches a running head exactly as it reaches body copy (issue #1822).
fn resolve_run_style(
    run_property: &docx_rs::RunProperty,
    resolved_style: Option<&ResolvedStyle>,
    style_map: &StyleMap,
    theme_fonts: &ThemeFonts,
) -> TextStyle {
    let mut explicit_style: TextStyle = extract_run_style(run_property, theme_fonts);
    // Layer the referenced character style (`<w:rStyle>`, e.g. a syntax
    // highlighting token) beneath the run's explicit properties so its color
    // and weight apply while explicit run formatting still wins (issue #176).
    if let Some(char_style) = extract_run_style_id(run_property).and_then(|id| style_map.get(&id)) {
        let mut combined: TextStyle = char_style.text.clone();
        combined.merge_from(&explicit_style);
        explicit_style = combined;
    }
    let mut merged: TextStyle = merge_text_style(&explicit_style, resolved_style);
    if is_set_on_baseline(run_property) {
        merged.vertical_align = None;
    }
    if states_automatic_color(run_property) {
        merged.color = None;
    }
    merged
}

/// What of `style` counts for a text box: how far its run is raised.
fn only_raise(style: &TextStyle) -> TextStyle {
    TextStyle {
        raise_pt: style.raise_pt,
        ..TextStyle::default()
    }
}

/// Lay a run's own `w14:ligatures` over its resolved style. A run's direct
/// formatting outranks every style it inherits from, so this needs no merge
/// (issue #2205).
fn apply_direct_ligatures(style: &mut TextStyle, direct_ligatures: Option<Ligatures>) {
    if direct_ligatures.is_some() {
        style.ligatures = direct_ligatures;
    }
}

/// Intermediate results from scanning a run segment for media and text boxes.
struct RunChildrenMedia {
    text_box_blocks: Vec<Block>,
    /// The `wp:inline` text boxes this run anchors. They belong on the anchor
    /// paragraph's own line, so they ride the run rather than becoming flow
    /// blocks beneath it (issue #1690).
    inline_text_boxes: Vec<InlineTextBox>,
    /// The pictures without a position that this run holds, each boxed at its
    /// extent. Word sets them on the line like glyphs, as it does the text
    /// boxes (issues #2227, #2503 and #3032).
    inline_pictures: Vec<InlineTextBox>,
}

/// The ordered pieces of a run around structural layout breaks.
enum RunLayoutPart {
    Content(Box<docx_rs::Run>),
    PageBreak,
    ColumnBreak,
    Note(ScannedNoteReference),
}

/// What stands between the note references of a run, and the references.
enum NotePart<'a> {
    Content(Box<Cow<'a, docx_rs::Run>>),
    Note(ScannedNoteReference),
}

/// Split `run` where it references a note. docx-rs drops the references, so
/// the run scan tells their places (issue #2136).
fn split_run_at_note_references<'a>(
    run: &'a docx_rs::Run,
    note_references: Option<&[ScannedNoteReference]>,
) -> Vec<NotePart<'a>> {
    let mut rest: &[docx_rs::RunChild] = &run.children;
    let mut position: usize = 0;
    let mut parts: Vec<NotePart> = Vec::new();
    let content = |children: &[docx_rs::RunChild]| -> Option<NotePart<'a>> {
        (!children.is_empty()).then(|| {
            NotePart::Content(Box::new(Cow::Owned(docx_rs::Run {
                run_property: run.run_property.clone(),
                children: children.to_vec(),
            })))
        })
    };
    for note in note_references.unwrap_or_default() {
        let mut split_at: usize = 0;
        while position < note.position && split_at < rest.len() {
            position += content_length(&rest[split_at]);
            split_at += 1;
        }
        let (before, after) = rest.split_at(split_at);
        parts.extend(content(before));
        parts.push(NotePart::Note(*note));
        rest = after;
    }
    if parts.is_empty() {
        return vec![NotePart::Content(Box::new(Cow::Borrowed(run)))];
    }
    parts.extend(content(rest));
    parts
}

/// Give each `wp:inline` picture of a content part a part of its own, so a
/// picture riding its paragraph's line keeps its place among the run's text
/// (issue #2227). The picture of an embedded object without a position is one
/// too (issue #2503). Other parts pass through unchanged.
fn split_content_at_inline_pictures(part: RunLayoutPart) -> Vec<RunLayoutPart> {
    let RunLayoutPart::Content(run) = part else {
        return vec![part];
    };
    let is_inline_picture = |child: &docx_rs::RunChild| match child {
        docx_rs::RunChild::Drawing(drawing) => matches!(
            &drawing.data,
            Some(docx_rs::DrawingData::Pic(pic))
                if pic.position_type == docx_rs::DrawingPositionType::Inline
        ),
        docx_rs::RunChild::Shape(shape) => is_inline_shape_picture(shape),
        _ => false,
    };
    if run.children.len() < 2 || !run.children.iter().any(is_inline_picture) {
        return vec![RunLayoutPart::Content(run)];
    }

    let mut parts: Vec<RunLayoutPart> = Vec::new();
    let mut pending: Vec<docx_rs::RunChild> = Vec::new();
    let flush = |children: Vec<docx_rs::RunChild>, parts: &mut Vec<RunLayoutPart>| {
        if !children.is_empty() {
            let mut content_run: docx_rs::Run = (*run).clone();
            content_run.children = children;
            parts.push(RunLayoutPart::Content(Box::new(content_run)));
        }
    };
    for child in &run.children {
        if is_inline_picture(child) {
            flush(std::mem::take(&mut pending), &mut parts);
            flush(vec![child.clone()], &mut parts);
        } else {
            pending.push(child.clone());
        }
    }
    flush(pending, &mut parts);
    parts
}

/// Split only at page and column breaks so all content on either side keeps the
/// run's properties and is emitted on the page or column where Word places it.
fn split_run_at_layout_breaks(run: &docx_rs::Run) -> Vec<RunLayoutPart> {
    let mut parts: Vec<RunLayoutPart> = Vec::new();
    let mut content_children: Vec<docx_rs::RunChild> = Vec::new();

    for child in &run.children {
        let layout_break: Option<RunLayoutPart> = match child {
            docx_rs::RunChild::Break(br) if is_page_break(br) => Some(RunLayoutPart::PageBreak),
            docx_rs::RunChild::Break(br) if is_column_break(br) => Some(RunLayoutPart::ColumnBreak),
            _ => None,
        };

        if let Some(layout_break) = layout_break {
            if !content_children.is_empty() {
                let mut content_run: docx_rs::Run = run.clone();
                content_run.children = std::mem::take(&mut content_children);
                parts.push(RunLayoutPart::Content(Box::new(content_run)));
            }
            parts.push(layout_break);
        } else {
            content_children.push(child.clone());
        }
    }

    if !content_children.is_empty() {
        let mut content_run: docx_rs::Run = run.clone();
        content_run.children = content_children;
        parts.push(RunLayoutPart::Content(Box::new(content_run)));
    }

    parts
}

/// A blank paragraph fragment still paints these paragraph-level decorations
/// before a leading page or column break.
fn paragraph_has_visible_background(
    para: &docx_rs::Paragraph,
    resolved_style: Option<&ResolvedStyle>,
    flow: ParagraphFlow<'_>,
) -> bool {
    let explicit_style: ParagraphStyle = extract_paragraph_style(&para.property);
    flow.background.is_some()
        || explicit_style.background.is_some()
        || resolved_style.is_some_and(|style| style.paragraph.background.is_some())
}

/// Scan a run segment's children for drawings and VML shapes.
/// Extracted images are pushed to `inline_images`, except that a sized
/// picture without a position is returned in `RunChildrenMedia`, as are the
/// text boxes. `anchor_run` says where the drawings of the run are anchored.
#[allow(clippy::too_many_arguments)]
fn extract_run_children_media(
    run: &docx_rs::Run,
    images: &ImageMap,
    hyperlinks: &HyperlinkMap,
    style_map: &StyleMap,
    ctx: &DocxConversionContext,
    inline_images: &mut Vec<Block>,
    anchor_run: AnchorRun,
) -> RunChildrenMedia {
    let mut text_box_blocks: Vec<Block> = Vec::new();
    let mut inline_text_boxes: Vec<InlineTextBox> = Vec::new();
    let mut inline_pictures: Vec<InlineTextBox> = Vec::new();

    for run_child in &run.children {
        if let docx_rs::RunChild::Drawing(drawing) = run_child {
            let geometry_shape: Option<FloatingShape> = ctx.drawing_shapes.consume_next();
            let wpg_drawing: Option<WpgDrawingInfo> = ctx.drawing_shapes.consume_wpg_drawing();
            let canvas_image_offset: Option<(f64, f64)> =
                ctx.drawing_shapes.consume_canvas_image_offset();
            let metadata = ctx.picture_crops.next_drawing(false);
            let wrap_mode: WrapMode = ctx.wraps.consume_next();
            let group_size_pt: Option<(f64, f64)> = wpg_drawing.as_ref().map(|group| group.size_pt);
            let emitted: [usize; 4] = [
                text_box_blocks.len(),
                inline_text_boxes.len(),
                inline_pictures.len(),
                inline_images.len(),
            ];
            if let Some(mut group) = ctx.smartart.consume_next() {
                group.description = metadata.description.clone();
                if let Some(anchor) = group.anchor.as_mut() {
                    anchor.wrap_mode = wrap_mode;
                    text_box_blocks.push(Block::DrawingGroup(Box::new(group)));
                } else {
                    inline_text_boxes.push(inline_drawing_box(group));
                }
            } else if let Some(chart) = ctx.placed_charts.take(metadata.chart) {
                if chart.anchor.is_some() {
                    text_box_blocks.push(Block::DrawingGroup(Box::new(chart)));
                } else {
                    inline_text_boxes.push(inline_drawing_box(chart));
                }
            } else if let Some(wpg_drawing) = wpg_drawing {
                // docx-rs represents only one child from a WPG group. Use the
                // complete raw-XML group instead to avoid dropping its siblings.
                let inline_extent = wpg_drawing.inline_extent;
                let mut group: Vec<Block> =
                    convert_wpg_drawing_blocks(wpg_drawing, images, hyperlinks, style_map, ctx);
                describe_group(&mut group, &metadata.description);
                match inline_extent {
                    Some(extent) => inline_text_boxes.push(inline_group_box(extent, group)),
                    None => text_box_blocks.extend(group),
                }
            } else {
                match extract_drawing_image(
                    drawing,
                    images,
                    wrap_mode,
                    canvas_image_offset,
                    &metadata,
                ) {
                    Some(Block::Image(image)) => {
                        put_on_line(image, &mut inline_pictures, inline_images);
                    }
                    Some(img_block) => inline_images.push(img_block),
                    None => {}
                }
                match extract_drawing_text_box_blocks(
                    drawing, images, hyperlinks, style_map, wrap_mode, ctx,
                ) {
                    DrawingTextBoxPlacement::Absent => {}
                    DrawingTextBoxPlacement::Floating(blocks) => {
                        text_box_blocks.extend(blocks);
                    }
                    DrawingTextBoxPlacement::Inline(inline_box) => {
                        inline_text_boxes.push(*inline_box);
                    }
                }
                if drawing.data.is_none()
                    && let Some(shape) = geometry_shape
                {
                    // docx-rs leaves geometry-only `wps:wsp` drawings unclassified.
                    text_box_blocks.push(Block::FloatingShape(shape));
                }
            }
            for blocks in [
                &mut text_box_blocks[emitted[0]..],
                &mut inline_images[emitted[3]..],
            ] {
                place_drawing(blocks, metadata.anchor.as_ref(), group_size_pt, anchor_run);
            }
            if metadata.hidden {
                // Converted anyway, so every side-channel cursor steps past
                // the drawing and its nested ones; then nothing of it stays,
                // not even the wrap it would reserve (issue #2299).
                text_box_blocks.truncate(emitted[0]);
                inline_text_boxes.truncate(emitted[1]);
                inline_pictures.truncate(emitted[2]);
                inline_images.truncate(emitted[3]);
            }
        }
        if let docx_rs::RunChild::Shape(shape) = run_child {
            let mut vml_text_box: VmlTextBoxInfo = ctx.vml_text_boxes.consume_next();
            let description = std::mem::take(&mut vml_text_box.description);
            if let Some(floating_text_box) = extract_vml_shape_text_box(shape, &vml_text_box) {
                text_box_blocks.push(Block::FloatingTextBox(floating_text_box));
            } else {
                text_box_blocks.extend(vml_text_box.into_blocks());
            }

            match extract_shape_image(shape, images, description) {
                Some(Block::Image(image)) if is_inline_shape_picture(shape) => {
                    put_on_line(image, &mut inline_pictures, inline_images);
                }
                Some(img_block) => inline_images.push(img_block),
                None => {}
            }
        }
    }

    RunChildrenMedia {
        text_box_blocks,
        inline_text_boxes,
        inline_pictures,
    }
}

/// Box a picture for the line of its run. One without a size stays a block.
fn put_on_line(
    image: ImageData,
    inline_pictures: &mut Vec<InlineTextBox>,
    inline_images: &mut Vec<Block>,
) {
    match (image.width, image.height) {
        (Some(width), Some(height)) => {
            inline_pictures.push(inline_picture_box(image, width, height));
        }
        _ => inline_images.push(Block::Image(image)),
    }
}

fn convert_wpg_drawing_blocks(
    drawing: WpgDrawingInfo,
    images: &ImageMap,
    hyperlinks: &HyperlinkMap,
    style_map: &StyleMap,
    ctx: &DocxConversionContext,
) -> Vec<Block> {
    let mut result: Vec<Block> = Vec::new();
    for child in drawing.children {
        if let Some(picture) = &child.picture {
            result.extend(group_picture_frame(picture, &child, images).map(Block::FloatingTextBox));
            continue;
        }
        let shape_fill: Option<Color> = child.shape.as_ref().and_then(|shape| shape.shape.fill);
        if let Some(shape) = child.shape {
            result.push(Block::FloatingShape(shape));
        }

        let _text_box = ctx.numbering.enter_text_box();
        let mut content: Vec<Block> = Vec::new();
        for document_child in &child.content {
            body_frames::visit_flow_children(document_child, |item| match item {
                // A shape's text frame has its own flow even when anchored in a cell.
                FlowChild::Paragraph(paragraph) => convert_labelled_paragraph_blocks(
                    paragraph,
                    &mut content,
                    images,
                    hyperlinks,
                    style_map,
                    ctx,
                    None,
                    true,
                ),
                FlowChild::Table(table) => content.push(Block::Table(convert_table(
                    table, images, hyperlinks, style_map, ctx, 0,
                ))),
                FlowChild::Other => {}
            });
        }
        // The shape's flow ends with its own content (issue #1710).
        content.extend(withheld_paragraph_block(ctx));
        if let Some(text_color) = child.text_color {
            apply_default_text_color(&mut content, text_color);
        }
        // The shape is a block of its own, which the pass over the pages cannot tell from others.
        automatic_colors::resolve_automatic_colors_in(&mut content, shape_fill);
        if !content.is_empty() {
            result.push(Block::FloatingTextBox(FloatingTextBox {
                content,
                wrap_mode: child.wrap_mode,
                width: child.width,
                height: child.height,
                fill: None,
                stroke: None,
                shape_rotation_deg: child.rotation_deg,
                padding: child.padding,
                vertical_align: child.vertical_align,
                clip_text: child.clip_text,
                vertical_anchor: FrameAnchor::Text,
                vertical_position_align: None,
                horizontal_align: None,
                horizontal_anchor: FrameAnchor::Text,
                offset_x: child.offset_x,
                offset_y: child.offset_y,
            }));
        }
    }
    result
}

fn apply_default_text_color(blocks: &mut [Block], color: Color) {
    for block in blocks {
        match block {
            Block::Paragraph(paragraph) => {
                for run in &mut paragraph.runs {
                    run.style.color.get_or_insert(color);
                }
            }
            Block::List(list) => {
                for item in &mut list.items {
                    for paragraph in &mut item.content {
                        for run in &mut paragraph.runs {
                            run.style.color.get_or_insert(color);
                        }
                    }
                }
            }
            Block::Table(table) => {
                for row in &mut table.rows {
                    for cell in &mut row.cells {
                        apply_default_text_color(&mut cell.content, color);
                    }
                }
            }
            Block::FloatingTextBox(text_box) => {
                apply_default_text_color(&mut text_box.content, color);
            }
            _ => {}
        }
    }
}

/// The list a paragraph's `TOC` field produces, if it carries one.
///
/// A dirty `TOC` field is stored as its instruction and nothing else, so the
/// paragraph holding it has no text to render and the contents page came out
/// blank. The field becomes a block the renderer resolves against the
/// document itself instead — `\o` against its headings, `\a` against the
/// captions of one `SEQ` sequence (issue #576).
fn toc_field(para: &docx_rs::Paragraph) -> Option<TableOfContents> {
    let contents = |instruction: &str| {
        toc_caption_identifier(instruction)
            .map(|identifier| TableOfContents::Captions { identifier })
            .or_else(|| {
                toc_heading_depth(instruction).map(|depth| TableOfContents::Headings { depth })
            })
    };
    field_instructions(para)
        .iter()
        .find_map(|instruction| contents(instruction))
}

/// The identifier that the last `SEQ` field of a paragraph counts, if it holds one. Its
/// number is text by now (see `docx_sequence_fields`).
fn caption_identifier(para: &docx_rs::Paragraph) -> Option<String> {
    field_instructions(para)
        .iter()
        .rev()
        .find_map(|instruction| seq_identifier(instruction))
        .map(str::to_string)
}

/// The instructions of the fields in the runs of a paragraph. Word can split one into
/// several runs.
fn field_instructions(para: &docx_rs::Paragraph) -> Vec<String> {
    let mut instructions: Vec<String> = Vec::new();
    let mut instruction = String::new();
    for child in para
        .children
        .iter()
        .filter_map(|child| match child {
            docx_rs::ParagraphChild::Run(run) => Some(run),
            _ => None,
        })
        .flat_map(|run| run.children.iter())
    {
        match child {
            docx_rs::RunChild::InstrText(part) => {
                if let docx_rs::InstrText::Unsupported(text) = part.as_ref() {
                    instruction.push_str(text);
                }
            }
            docx_rs::RunChild::InstrTextString(text) => instruction.push_str(text),
            docx_rs::RunChild::FieldChar(_) if !instruction.is_empty() => {
                instructions.push(std::mem::take(&mut instruction));
            }
            _ => {}
        }
    }
    instructions.push(instruction);
    instructions
}

/// Resolve a note's runs against the styles that its paragraphs name.
///
/// A note is read from `footnotes.xml` before the stylesheet is, so its runs
/// arrive carrying only their own `w:rPr`. Word resolves them through the same
/// cascade as the body: the `w:pStyle` — `FootnoteText` and friends —
/// supplies the size, colour, and family the runs leave unstated, and falls
/// back to the document defaults when the note names no style (issue #580). A
/// character style stands between the two (issue #3044).
fn resolve_note_runs(content: &NoteContent, style_map: &StyleMap) -> Vec<Run> {
    content
        .runs
        .iter()
        .map(|note_run| {
            let paragraph_style = note_run
                .paragraph_style_id
                .as_deref()
                .and_then(|style_id| style_map.get(style_id))
                .or_else(|| style_map.get(DOC_DEFAULT_STYLE_ID));
            let mut stated: TextStyle = note_run
                .character_style_id
                .as_deref()
                .and_then(|id| style_map.get(id))
                .map(|character_style| character_style.text.clone())
                .unwrap_or_default();
            stated.merge_from(&note_run.explicit);
            let mut style: TextStyle = merge_text_style(&stated, paragraph_style);
            if note_run.is_set_on_baseline {
                style.vertical_align = None;
            }
            if note_run.states_automatic_color {
                style.color = None;
            }
            Run {
                text: note_run.text.clone(),
                style,
                href: None,
                footnote: None,
                inline_box: note_run.inline_box.clone(),
            }
        })
        .collect()
}

/// A paragraph child once tracked changes have been resolved away.
///
/// Callers match only the variants they render; the body ignores the two field variants
/// a header uses.
pub(super) enum ParagraphItem<'a> {
    Run(&'a docx_rs::Run),
    Hyperlink(&'a docx_rs::Hyperlink),
    PageNum,
    NumPages,
}

/// Resolve a paragraph's tracked changes to the final document.
///
/// Word shows two views of a document with change tracking on. The review
/// view marks up both sides; the final view — what "No Markup" shows, what
/// accepting every revision produces, and what a converter is expected to
/// render — keeps the insertions and drops the deletions.
///
/// `w:ins` and `w:del` were both falling through the paragraph child match's
/// catch-all arm, so both sides vanished. Dropping `w:del` is right; dropping
/// `w:ins` silently lost ordinary document text whose only distinction was
/// having been typed while tracking was on (issue #583).
///
/// A `w:del` nested inside a `w:ins` is text that was inserted and then
/// deleted again, so it is absent from the final document too and is dropped
/// with the rest.
///
/// A tracked move is both kinds at once: its destination (`w:moveTo`) is
/// kept like an insertion and its origin (`w:moveFrom`) is dropped like a
/// deletion.
pub(super) fn flatten_tracked_changes(
    children: &[docx_rs::ParagraphChild],
) -> Vec<ParagraphItem<'_>> {
    let mut items: Vec<ParagraphItem<'_>> = Vec::with_capacity(children.len());
    for child in children {
        match child {
            docx_rs::ParagraphChild::Run(run) => items.push(ParagraphItem::Run(run)),
            docx_rs::ParagraphChild::Hyperlink(hyperlink) => {
                items.push(ParagraphItem::Hyperlink(hyperlink))
            }
            docx_rs::ParagraphChild::PageNum(_) => items.push(ParagraphItem::PageNum),
            docx_rs::ParagraphChild::NumPages(_) => items.push(ParagraphItem::NumPages),
            docx_rs::ParagraphChild::Insert(insert) => {
                for inserted in &insert.children {
                    if let docx_rs::InsertChild::Run(run) = inserted {
                        items.push(ParagraphItem::Run(run));
                    }
                }
            }
            docx_rs::ParagraphChild::MoveTo(move_to) => {
                for moved in &move_to.children {
                    if let docx_rs::MoveToChild::Run(run) = moved {
                        items.push(ParagraphItem::Run(run));
                    }
                }
            }
            docx_rs::ParagraphChild::MoveFrom(_) => {}
            _ => {}
        }
    }
    items
}

/// The runs of a link in the final document, those inserted or moved into it included
/// (issue #2976).
pub(super) fn hyperlink_runs(hyperlink: &docx_rs::Hyperlink) -> Vec<&docx_rs::Run> {
    flatten_tracked_changes(&hyperlink.children)
        .into_iter()
        .flat_map(|item| match item {
            ParagraphItem::Run(run) => vec![run],
            ParagraphItem::Hyperlink(nested) => hyperlink_runs(nested),
            ParagraphItem::PageNum | ParagraphItem::NumPages => Vec::new(),
        })
        .collect()
}

/// The runs of a paragraph in the final document, each with the target of the link it
/// stands in. Everything that a run can hold, a run of a link can hold too (issue #2976).
fn linked_runs<'a>(
    children: &'a [docx_rs::ParagraphChild],
    hyperlinks: &HyperlinkMap,
) -> Vec<(&'a docx_rs::Run, Option<String>)> {
    flatten_tracked_changes(children)
        .into_iter()
        .flat_map(|item| match item {
            ParagraphItem::Run(run) => vec![(run, None)],
            ParagraphItem::Hyperlink(hyperlink) => {
                let href: Option<String> = resolve_hyperlink_url(hyperlink, hyperlinks);
                hyperlink_runs(hyperlink)
                    .into_iter()
                    .map(|run| (run, href.clone()))
                    .collect()
            }
            ParagraphItem::PageNum | ParagraphItem::NumPages => Vec::new(),
        })
        .collect()
}

/// The run that carries `note` to the renderer, for the reference in `run`. Its number has
/// the format of `run`, as in Word (issue #2137). That of a hidden one is invisible.
fn note_run(
    run: &docx_rs::Run,
    note: &ReferencedNote,
    resolved_style: Option<&ResolvedStyle>,
    style_map: &StyleMap,
    ctx: &DocxConversionContext,
) -> Run {
    let mut style: TextStyle = resolve_run_style(
        &run.run_property,
        resolved_style,
        style_map,
        &ctx.theme_fonts,
    );
    if run.run_property.vanish.is_some() {
        style.color_alpha = Some(0.0);
    }
    let mut content: Vec<Run> = resolve_note_runs(&note.content, style_map);
    let mark: FootnoteMark = if note.has_custom_mark {
        if let FootnoteMark::Number(number) = &note.number {
            for run in &mut content {
                run.text = run.text.replace(NOTE_NUMBER_CHAR, number);
            }
        }
        FootnoteMark::Custom(String::new())
    } else {
        note.number.clone()
    };
    Run {
        text: String::new(),
        style,
        href: None,
        footnote: Some(Box::new(Footnote { content, mark })),
        inline_box: None,
    }
}

/// How much of the text behind a reference can be its mark. The rest of a longer one is
/// ordinary text, which looks the same but does not lead to the note.
const CUSTOM_MARK_CHARACTERS: usize = 10;

/// Move the mark from the start of `text`, the run behind the last of `runs`, to that run if
/// it references a note without a number. The mark ends at a blank, since other text can
/// stand in its run (issue #2143).
///
/// The text of a hidden reference is gone, so what follows one is no mark.
fn take_custom_mark(runs: &mut [Run], text: &mut Run) {
    let Some(reference) = runs.last_mut() else {
        return;
    };
    let Some(note) = &mut reference.footnote else {
        return;
    };
    if note.mark != FootnoteMark::Custom(String::new()) || reference.style.color_alpha == Some(0.0)
    {
        return;
    }
    let mark: String = text
        .text
        .chars()
        .take_while(|character| !character.is_whitespace())
        .take(CUSTOM_MARK_CHARACTERS)
        .collect();
    text.text.drain(..mark.len());
    reference.style = text.style.clone();
    note.mark = FootnoteMark::Custom(mark);
}

/// Context shared by the output blocks generated from one source `<w:p>`:
/// document theme fonts used by run and paragraph-mark resolution, plus its
/// inherited direction, shading, wrapping, contextual spacing, and style state.
///
/// Resolved once per `<w:p>` because the paragraph cursors (bidi, shading,
/// `w:wordWrap`, `w:contextualSpacing`) advance on read, then reused by every
/// output paragraph the source `<w:p>` splits into.
#[derive(Clone, Copy)]
struct ParagraphFlow<'a> {
    theme_fonts: &'a ThemeFonts,
    is_rtl: bool,
    background: Option<Color>,
    /// The paragraph's own `w:wordWrap`, recovered from the raw XML — the
    /// published docx-rs does not parse it (issue #1041).
    word_wrap: Option<bool>,
    /// What `w:contextualSpacing` takes from this paragraph's `w:spacing`
    /// gaps (issue #1684).
    contextual_spacing: ParagraphContextualSpacing<'a>,
    /// Whether the style this paragraph takes its formatting from is
    /// explicitly defined in `word/styles.xml` — a resolvable `w:pStyle`, or
    /// the document's own default-style definition for a bare paragraph.
    /// False means the paragraph falls through to Word's built-in Normal,
    /// which is what suppresses the East Asian auto space (issue #732) and
    /// what breaks Hangul lines at character level rather than keeping each
    /// eojeol whole (issue #833).
    effective_style_is_defined: bool,
    /// Whether `word/styles.xml` declares `w:docDefaults/w:pPrDefault`, which
    /// decides the `w:spacing w:after` an unstated gap falls back to
    /// (issue #1085).
    paragraph_property_defaults_are_declared: bool,
    word_compatibility_mode: WordCompatibilityMode,
    /// The cell's paragraph spacing, between document defaults and paragraph styles.
    table_spacing: Option<TableParagraphSpacing>,
}

/// Where a paragraph stands, as far as its conversion depends on it. The default is a place
/// where no page can start, as a text box or a table cell.
#[derive(Clone, Copy, Default)]
struct ParagraphPlace {
    /// Whole-table and conditional spacing for the containing cell.
    table_spacing: Option<TableParagraphSpacing>,
    /// Whether the paragraph is in the body's own flow, where a page can start.
    // TODO(#2904): in Word, the first paragraph of a row's first cell moves the row to a new
    // page.
    is_in_page_flow: bool,
    /// Whether nothing is above the paragraph on its page, so that `w:pageBreakBefore` starts
    /// no further one.
    is_at_page_top: bool,
}

/// Convert a docx-rs Paragraph to IR blocks, handling page breaks and inline images.
/// If the paragraph starts a page through `w:pageBreakBefore`, a `Block::PageBreak` is emitted
/// first.
/// A picture without a position that states a size rides the paragraph's runs as
/// `Run::inline_box` (issues #2227, #3032). Consecutive `Block::Image` values
/// share one wrapping container. Floating pictures keep their own positions.
/// Style formatting from the document's style definitions is merged with explicit formatting.
fn convert_paragraph_blocks(
    para: &docx_rs::Paragraph,
    out: &mut Vec<Block>,
    images: &ImageMap,
    hyperlinks: &HyperlinkMap,
    style_map: &StyleMap,
    ctx: &DocxConversionContext,
    place: ParagraphPlace,
) {
    let paragraph_block_start: usize = out.len();
    // Every paragraph cursor advances here, exactly once per XML <w:p>, and
    // each checks this paragraph's `w:pStyle` against the one its scan
    // recorded at the same index (issue #1689).
    let style_id: Option<&str> = get_paragraph_style_id(&para.property);
    let flow = ParagraphFlow {
        theme_fonts: &ctx.theme_fonts,
        is_rtl: ctx.bidi.next_is_bidi(style_id),
        background: ctx.paragraph_shading.next_background(style_id),
        word_wrap: ctx.word_wraps.next_word_wrap(style_id),
        contextual_spacing: ctx.contextual_spacing.next_paragraph(style_id),
        // A `w:pStyle` naming a style the document never defines falls back
        // to the default style, the same as carrying no `w:pStyle` at all.
        effective_style_is_defined: match style_id {
            Some(id) if style_map.contains_key(id) => true,
            _ => ctx.default_paragraph_style_is_defined,
        },
        paragraph_property_defaults_are_declared: ctx.paragraph_property_defaults_are_declared,
        word_compatibility_mode: ctx.word_compatibility_mode,
        table_spacing: place.table_spacing,
    };
    // A paragraph mark a tracked deletion or move removed is not in the final
    // document, so this paragraph has no break of its own: it merges into the
    // paragraph after it (issue #1710). So does a hidden paragraph, which has at most a
    // note to give to that one.
    let is_hidden: bool = is_hidden(para);
    let mark_is_removed: bool = ctx.paragraph_marks.next_mark_is_removed(style_id) || is_hidden;
    let run_scan: ParagraphRunScan<'_> = ctx.run_scan.next_paragraph(style_id);

    // A removed mark leaves its paragraph the properties of the one it merges into.
    let (starts_page, pagination) = ctx.pagination.next(style_id).unwrap_or((
        para.property.page_break_before == Some(true),
        Default::default(),
    ));
    if starts_page && place.is_in_page_flow && !place.is_at_page_top && !mark_is_removed {
        out.push(Block::PageBreak);
    }

    // A dirty `TOC` field is stored as its instruction and nothing else, so
    // the paragraph carrying it has no text of its own to render (issue #576).
    // A field Word has already computed keeps its cached entries instead:
    // those are the result, and recomputing over them would drop the numbers
    // the document shipped.
    if let Some(contents) = toc_field(para)
        && !ctx.fields.next_contents_are_stored()
        && linked_runs(&para.children, hyperlinks)
            .iter()
            .all(|(run, _)| extract_run_text(run).trim().is_empty())
    {
        out.push(Block::TableOfContents(contents));
        return;
    }

    // Look up the paragraph's referenced style
    let resolved_style = get_paragraph_style_id(&para.property)
        .and_then(|id| style_map.get(id))
        .or_else(|| style_map.get(DOC_DEFAULT_STYLE_ID));

    // Collect text runs and detect inline images. A paragraph whose
    // predecessor's mark was removed opens with that paragraph's surviving
    // runs, because the two are one paragraph in the final view (issue #1710).
    let mut runs: Vec<Run> = ctx.paragraph_marks.take_merged_runs();
    // The pictures that stay blocks: those with a position, and those without a
    // size, which cannot stand on a line.
    let mut inline_images: Vec<Block> = Vec::new();
    let mut emitted_paragraph: bool = false;
    let mut emitted_media_blocks: bool = false;
    let mut emitted_floating_anchor: bool = false;
    let mut emitted_layout_break: bool = false;
    let mut empty_break_fragment_indices: Vec<usize> = Vec::new();
    let mut emitted_content_paragraph: bool = false;
    // Marks the finished paragraph as a caption that a `TOC \a` list collects (issue #576).
    let caption_identifier: Option<String> = caption_identifier(para);
    // Word's horizontal lines, which docx-rs drops from the runs (issue #2251), in the
    // stretch of the paragraph since its last page or column break. The blocks of that
    // stretch start at `stretch_block_start`.
    let mut horizontal_rules: Vec<HorizontalRule> = Vec::new();
    let mut stretch_block_start: usize = out.len();
    // A header or footer table's `PAGE` field spans runs (issue #2338).
    let mut page_fields: PageFieldScan = ctx.fields.page_field_scan();

    // `w:pgNum` and `w:numPages` are header and footer fields; the body resolves its
    // page numbers through `w:fldSimple` instead.
    for (run, href) in linked_runs(&para.children, hyperlinks) {
        // Taken once per docx-rs run, before the run is split, so a
        // note reference still keeps the paragraph's runs in step.
        let scanned: RunScan<'_> = run_scan.next_run(run);
        let rules_after_break = |layout_breaks: usize| {
            scanned
                .horizontal_rules
                .iter()
                .filter(move |scanned| scanned.layout_breaks_before == layout_breaks)
                .map(|scanned| scanned.rule)
        };
        let mut run_layout_breaks: usize = 0;
        horizontal_rules.extend(rules_after_break(run_layout_breaks));
        // The run's line breaks in order; its split parts keep that
        // order.
        let mut line_break_clears = scanned.line_break_clears.iter().copied();

        if scanned.note_references.is_none() && is_note_reference_run(run, &ctx.notes) {
            if let Some(note) = ctx.notes.consume_next() {
                runs.push(note_run(run, &note, resolved_style, style_map, ctx));
            }
            continue;
        }

        for part in split_run_at_note_references(run, scanned.note_references)
            .iter()
            .flat_map(|part| match part {
                NotePart::Content(run) => split_run_at_layout_breaks(run),
                NotePart::Note(note) => vec![RunLayoutPart::Note(*note)],
            })
            .flat_map(split_content_at_inline_pictures)
        {
            match part {
                break_part @ (RunLayoutPart::PageBreak | RunLayoutPart::ColumnBreak) => {
                    // Flush queued inline media even when no text run
                    // precedes the break; images are run children too.
                    push_inline_images(out, &mut inline_images, para, resolved_style, flow);
                    let ends_on_rule_line: bool =
                        is_rule_line(&horizontal_rules, &runs, &out[stretch_block_start..]);
                    if !runs.is_empty() || ends_on_rule_line {
                        clear_paragraph_fragment_borders(out, &empty_break_fragment_indices);
                        push_paragraph_from_runs(
                            out,
                            para,
                            resolved_style,
                            style_map,
                            flow,
                            &mut runs,
                            caption_identifier.as_deref(),
                        );
                        if ends_on_rule_line && let Some(rule_line) = out.last_mut() {
                            attach_horizontal_rule(rule_line, &horizontal_rules);
                        }
                        emitted_paragraph = true;
                        emitted_content_paragraph = true;
                    } else if !emitted_content_paragraph
                        && !emitted_media_blocks
                        && paragraph_has_visible_background(para, resolved_style, flow)
                    {
                        // A break-only paragraph paints a line-sized shaded fragment
                        // before each break. Word leaves earlier fragments borderless
                        // and applies the paragraph border to the final fragment.
                        let is_continuation_fragment: bool =
                            !empty_break_fragment_indices.is_empty();
                        if let Some(previous_fragment_index) =
                            empty_break_fragment_indices.last().copied()
                        {
                            clear_paragraph_fragment_border(out, previous_fragment_index);
                        }
                        let mut fragment: Block = build_paragraph_block(
                            para,
                            resolved_style,
                            style_map,
                            flow,
                            &mut runs,
                            caption_identifier.as_deref(),
                        );
                        let fragment_style: &mut ParagraphStyle = match &mut fragment {
                            Block::Paragraph(paragraph) => &mut paragraph.style,
                            Block::Caption(caption) => &mut caption.paragraph.style,
                            _ => unreachable!("a paragraph must build a paragraph block"),
                        };
                        fragment_style.space_before = None;
                        fragment_style.decoration_before_spacing = None;
                        fragment_style.starts_after_layout_break = is_continuation_fragment;
                        out.push(fragment);
                        if !is_continuation_fragment {
                            let fragment_index: usize = out.len() - 1;
                            clear_paragraph_fragment_border(out, fragment_index);
                        }
                        empty_break_fragment_indices.push(out.len() - 1);
                        emitted_paragraph = true;
                    }
                    out.push(match break_part {
                        RunLayoutPart::PageBreak => Block::PageBreak,
                        RunLayoutPart::ColumnBreak => Block::ColumnBreak,
                        RunLayoutPart::Content(_) | RunLayoutPart::Note(_) => {
                            unreachable!()
                        }
                    });
                    emitted_layout_break = true;
                    run_layout_breaks += 1;
                    horizontal_rules.clear();
                    horizontal_rules.extend(rules_after_break(run_layout_breaks));
                    stretch_block_start = out.len();
                }
                RunLayoutPart::Note(note) => {
                    if let Some(note) = ctx.notes.consume(note.reference) {
                        runs.push(note_run(run, &note, resolved_style, style_map, ctx));
                    }
                }
                RunLayoutPart::Content(run_segment) => {
                    let anchor_run = AnchorRun {
                        is_in_page_flow: place.is_in_page_flow,
                        line_x_pt: if runs.is_empty() {
                            anchored_line_start_pt(&run_segment, para, resolved_style, flow.is_rtl)
                        } else {
                            0.0
                        },
                    };
                    let media = extract_run_children_media(
                        &run_segment,
                        images,
                        hyperlinks,
                        style_map,
                        ctx,
                        &mut inline_images,
                        anchor_run,
                    );

                    // A picture that takes space in the flow already accounts
                    // for its paragraph's line (#496). Check for unwrapped
                    // anchors once all the pictures on the line are known.
                    emitted_media_blocks |= !inline_images.is_empty();

                    if !media.text_box_blocks.is_empty() {
                        emitted_media_blocks = true;
                        emitted_floating_anchor |= media.text_box_blocks.iter().any(|block| {
                            matches!(block, Block::FloatingShape(_) | Block::FloatingTextBox(_))
                        });
                        if !runs.is_empty() {
                            clear_paragraph_fragment_borders(out, &empty_break_fragment_indices);
                            push_inline_images(out, &mut inline_images, para, resolved_style, flow);
                            push_paragraph_from_runs(
                                out,
                                para,
                                resolved_style,
                                style_map,
                                flow,
                                &mut runs,
                                caption_identifier.as_deref(),
                            );
                            emitted_paragraph = true;
                            emitted_content_paragraph = true;
                        } else if !inline_images.is_empty() {
                            push_inline_images(out, &mut inline_images, para, resolved_style, flow);
                        }
                        out.extend(media.text_box_blocks);
                    }

                    let text: String = extract_run_text_reading_fields(
                        &run_segment,
                        &mut line_break_clears,
                        &mut page_fields,
                    );
                    if let Some(mut ir_run) = build_text_run(
                        text,
                        &run_segment.run_property,
                        resolved_style,
                        style_map,
                        &ctx.theme_fonts,
                        href.clone(),
                    ) {
                        apply_direct_ligatures(&mut ir_run.style, scanned.ligatures);
                        take_custom_mark(&mut runs, &mut ir_run);
                        if !ir_run.text.is_empty() {
                            runs.push(ir_run);
                        }
                    }

                    // An inline text box sits on this paragraph's line, after
                    // whatever text its own `w:r` carried, so it joins the runs
                    // rather than becoming a flow block (issue #1690).
                    let object_style = || {
                        resolve_run_style(
                            &run_segment.run_property,
                            resolved_style,
                            style_map,
                            &ctx.theme_fonts,
                        )
                    };
                    for inline_box in media.inline_text_boxes {
                        // A drawing paints no host-run glyphs, but the
                        // resolved font still sizes automatic spacing.
                        let style: TextStyle = if inline_box.is_drawing() {
                            object_style()
                        } else {
                            only_raise(&object_style())
                        };
                        runs.push(Run {
                            text: String::new(),
                            style,
                            href: None,
                            footnote: None,
                            inline_box: Some(Box::new(inline_box)),
                        });
                    }

                    // A picture on the line is a box of its extent whose
                    // bottom edge sits on the baseline. The font of its run
                    // counts where the line holds no text: see
                    // `hold_picture_lines`.
                    for picture in media.inline_pictures {
                        runs.push(Run {
                            text: String::new(),
                            style: object_style(),
                            href: None,
                            footnote: None,
                            inline_box: Some(Box::new(picture)),
                        });
                    }
                }
            }
        }
    }

    // Unwrapped pictures are placed independently of the body text. If
    // they are alone on a line, its height still comes from the single
    // paragraph mark, even when several pictures share it (#3184).
    emitted_floating_anchor |= place.is_in_page_flow
        && runs.is_empty()
        && !inline_images.is_empty()
        && inline_images.iter().all(|block| {
            matches!(block, Block::FloatingImage(picture)
                if matches!(picture.wrap_mode, WrapMode::Behind | WrapMode::InFront | WrapMode::None))
        });
    push_inline_images(out, &mut inline_images, para, resolved_style, flow);

    // A rule alone behind the last break is a line there, and the paragraph's mark ends it.
    let ends_on_rule_line: bool =
        is_rule_line(&horizontal_rules, &runs, &out[stretch_block_start..]);

    if emitted_layout_break
        && runs.is_empty()
        && !ends_on_rule_line
        && !emitted_content_paragraph
        && !emitted_media_blocks
        && paragraph_has_visible_background(para, resolved_style, flow)
        && matches!(
            out.get(paragraph_block_start..)
                .and_then(|blocks| blocks.last()),
            Some(Block::ColumnBreak)
        )
    {
        let mut continuation: Block = build_paragraph_block(
            para,
            resolved_style,
            style_map,
            flow,
            &mut runs,
            caption_identifier.as_deref(),
        );
        let continuation_style: &mut ParagraphStyle = match &mut continuation {
            Block::Paragraph(paragraph) => &mut paragraph.style,
            Block::Caption(caption) => &mut caption.paragraph.style,
            _ => unreachable!("a paragraph must build a paragraph block"),
        };
        continuation_style.starts_after_layout_break = true;
        out.push(continuation);
    }

    // A paragraph whose remaining content is just the mark left behind by a
    // page or column break is a break carrier: Word uses it only to force the
    // break, so it must not add a line box on the new page. An empty paragraph
    // with no break is a deliberate blank line and is still kept. So is the mark
    // that a compatibility setting moves to the page the break starts, and the
    // one after a column break.
    let mark_moves_with_break: bool = place.is_in_page_flow
        && !mark_is_removed
        && runs.is_empty()
        && !ends_on_rule_line
        && match out[paragraph_block_start..].last() {
            Some(Block::PageBreak) => ctx.page_breaks_move_the_mark,
            Some(Block::ColumnBreak) => ctx.column_breaks_move_the_mark.get(),
            _ => false,
        };
    let is_layout_break_carrier: bool =
        emitted_layout_break && runs.is_empty() && !ends_on_rule_line && !mark_moves_with_break;

    if !is_layout_break_carrier
        && (!runs.is_empty()
            || !emitted_media_blocks
            || ends_on_rule_line
            || (emitted_floating_anchor && !emitted_paragraph))
    {
        if !runs.is_empty() || ends_on_rule_line {
            clear_paragraph_fragment_borders(out, &empty_break_fragment_indices);
        }
        // Keep paragraph marks for floating drawing anchors. The drawing itself
        // is positioned by offsets, but the source paragraph still contributes
        // to flow spacing between the drawing cluster and following content.
        let mut block: Block = build_paragraph_block(
            para,
            resolved_style,
            style_map,
            flow,
            &mut runs,
            caption_identifier.as_deref(),
        );
        attach_horizontal_rule(&mut block, &horizontal_rules);
        match block {
            // The following paragraph's mark is the one that survives, so it
            // supplies the merged paragraph's style, its numbering and its
            // line — this one contributes only its runs (issue #1710).
            Block::Paragraph(paragraph) if mark_is_removed => {
                ctx.paragraph_marks.withhold(paragraph)
            }
            block => out.push(block),
        }
    }

    let pagination = if place.is_in_page_flow && !mark_is_removed {
        pagination
    } else {
        ParagraphPagination::default()
    };
    normalize_split_paragraph_styles(out, paragraph_block_start, pagination);
    if mark_moves_with_break {
        match &mut out[paragraph_block_start..] {
            // The break takes a line of its own before it.
            [Block::ColumnBreak, Block::Paragraph(mark)] => {
                mark.style.starts_after_layout_break = true;
            }
            fragments => move_gap_below_to_mark(fragments),
        }
    }
}

/// Give the last of a paragraph's `fragments`, its mark alone on the page after a break, the
/// `w:after` that the paragraph's text would have. The mark takes no `w:before`: Word for Mac
/// 16.118 starts the next paragraph the mark's line and its `w:after` below the page's top.
fn move_gap_below_to_mark(fragments: &mut [Block]) {
    let mut styles = fragments.iter_mut().rev().filter_map(|block| match block {
        Block::Paragraph(paragraph) => Some(&mut paragraph.style),
        Block::Caption(caption) => Some(&mut caption.paragraph.style),
        _ => None,
    });
    let Some(mark) = styles.next() else {
        return;
    };
    mark.space_before = None;
    if let Some(gap) = styles.next().and_then(|text| text.space_after.take()) {
        mark.space_after = Some(gap);
    }
}

/// Whether the stretch of a paragraph since its last page or column break, or since its
/// start, holds nothing but one horizontal rule: `runs` and `blocks` are the text and the
/// blocks of that stretch. The rule is a line of its own there, on its side of the break,
/// also in the `w:r` of the break itself (Word for Mac 16.118, issue #2251).
fn is_rule_line(horizontal_rules: &[HorizontalRule], runs: &[Run], blocks: &[Block]) -> bool {
    horizontal_rules.len() == 1 && runs.is_empty() && blocks.is_empty()
}

/// Give a paragraph, or a stretch of one ([`is_rule_line`]), whose only content is a
/// horizontal rule that rule, which is drawn on the paragraph's line (issue #2251).
///
/// TODO(rule beside text): Word gives a rule a line of its own beside text or
/// another rule that no page or column break parts it from. That line is not
/// laid out, so such a rule is not drawn rather than drawn over the text.
///
/// Header and footer stories convert through their own path, which gives
/// their rules to their paragraphs itself (`attach_story_horizontal_rule`).
///
/// TODO(#2251 text box rules): a VML text box's paragraphs are rebuilt from
/// the raw XML, so they never reach this and their rules are not drawn yet.
fn attach_horizontal_rule(block: &mut Block, horizontal_rules: &[HorizontalRule]) {
    let [rule] = horizontal_rules else {
        if !horizontal_rules.is_empty() {
            tracing::debug!(
                rules = horizontal_rules.len(),
                "paragraph holds several horizontal rules; drawing none"
            );
        }
        return;
    };
    let paragraph: &mut Paragraph = match block {
        Block::Paragraph(paragraph) => paragraph,
        Block::Caption(caption) => &mut caption.paragraph,
        _ => return,
    };
    if paragraph.runs.is_empty() {
        paragraph.style.horizontal_rule = Some(Box::new(*rule));
    } else {
        tracing::debug!("horizontal rule shares its paragraph with text; drawing none");
    }
}

fn clear_paragraph_fragment_borders(blocks: &mut [Block], fragment_indices: &[usize]) {
    for fragment_index in fragment_indices {
        clear_paragraph_fragment_border(blocks, *fragment_index);
    }
}

fn clear_paragraph_fragment_border(blocks: &mut [Block], fragment_index: usize) {
    let style: &mut ParagraphStyle = match &mut blocks[fragment_index] {
        Block::Paragraph(paragraph) => &mut paragraph.style,
        Block::Caption(caption) => &mut caption.paragraph.style,
        _ => unreachable!("empty paragraph fragment indices point to paragraphs"),
    };
    style.border = None;
    style.border_space = None;
}

/// Keep paragraph-wide spacing and first-line indentation on the paragraph's
/// first line of text or rule. A hard layout break does not begin a new
/// paragraph, so its continuation must not repeat those edges or its
/// first-line indent.
fn normalize_split_paragraph_styles(
    blocks: &mut [Block],
    start: usize,
    pagination: ParagraphPagination,
) {
    let fragments: Vec<usize> = blocks[start..]
        .iter()
        .enumerate()
        .filter_map(|(offset, block)| {
            matches!(block, Block::Paragraph(_) | Block::Caption(_)).then_some(start + offset)
        })
        .collect();
    // An explicit page or column break wins. Only the final fragment
    // can keep the following paragraph with it, even for an empty mark.
    if pagination != ParagraphPagination::default() {
        for &index in &fragments {
            let style = match &mut blocks[index] {
                Block::Paragraph(p) => &mut p.style,
                Block::Caption(c) => &mut c.paragraph.style,
                _ => unreachable!("paragraph or caption"),
            };
            style.pagination = pagination;
            style.pagination.keep_next &= Some(&index) == fragments.last();
        }
    }
    let content_fragments: Vec<usize> = fragments
        .iter()
        .copied()
        .filter(|index| match &blocks[*index] {
            Block::Paragraph(paragraph) => has_line_content(paragraph),
            Block::Caption(caption) => has_line_content(&caption.paragraph),
            _ => false,
        })
        .collect();
    let Some(first_content) = content_fragments.first().copied() else {
        return;
    };
    let last_content: usize = *content_fragments.last().expect("first content exists");
    let blocks_before_first_content: &[Block] = &blocks[start..first_content];
    let starts_after_layout_break: bool = blocks_before_first_content
        .iter()
        .any(|block| matches!(block, Block::PageBreak | Block::ColumnBreak))
        && blocks_before_first_content.iter().all(|block| {
            is_empty_paragraph_block(block)
                || matches!(block, Block::PageBreak | Block::ColumnBreak)
        });
    // Word for Mac 16.118 starts the line of a rule that opens its page or column at the
    // top, shaded or not: the next line stands as if the paragraph had no space before it.
    let opens_on_rule_line: bool =
        starts_after_layout_break && is_empty_paragraph_block(&blocks[first_content]);

    for index in fragments {
        let style: &mut ParagraphStyle = match &mut blocks[index] {
            Block::Paragraph(paragraph) => &mut paragraph.style,
            Block::Caption(caption) => &mut caption.paragraph.style,
            _ => unreachable!("fragment indices only include paragraphs and captions"),
        };
        if !content_fragments.contains(&index) {
            style.space_before = None;
            style.space_after = None;
            move_hanging_line_to_frame(style);
            style.starts_after_layout_break = false;
            continue;
        }
        style.starts_after_layout_break = index == first_content && starts_after_layout_break;
        if index != first_content {
            style.space_before = None;
            move_hanging_line_to_frame(style);
        } else if opens_on_rule_line {
            style.space_before = None;
            style.decoration_before_spacing = None;
        }
        if index != last_content {
            style.space_after = None;
        }
    }
}

/// Give a fragment without the first line of its paragraph no first-line indent of its own. Its
/// shading and borders still start where that line hangs out to, as in Word (issue #2318).
fn move_hanging_line_to_frame(style: &mut ParagraphStyle) {
    let first_line: f64 = style.indent_first_line.take().unwrap_or(0.0);
    style.frame_hanging = (-first_line).max(0.0);
}

/// Whether a fragment of a split paragraph is a line of its text or of a rule, and not the
/// shading or the mark that an empty one leaves.
fn has_line_content(paragraph: &Paragraph) -> bool {
    !paragraph.runs.is_empty() || paragraph.style.horizontal_rule.is_some()
}

fn is_empty_paragraph_block(block: &Block) -> bool {
    match block {
        Block::Paragraph(paragraph) => paragraph.runs.is_empty(),
        Block::Caption(caption) => caption.paragraph.runs.is_empty(),
        _ => false,
    }
}

/// Emit whatever a removed paragraph mark held back, because what comes next is
/// not the paragraph it would have merged into — a table, the end of a cell, or
/// the end of the flow. Word never removes a container's last paragraph mark, so
/// this keeps malformed input from losing text rather than serving a real shape.
/// An empty withheld paragraph is dropped: that is the case issue #1710 is
/// about, and it has no text to rescue.
fn withheld_paragraph_block(ctx: &DocxConversionContext) -> Option<Block> {
    ctx.paragraph_marks
        .take_withheld()
        .filter(|paragraph| !paragraph.runs.is_empty())
        .map(Block::Paragraph)
}

/// Whether an empty paragraph carrying a `w:sectPr` (a section mark), at body
/// index `index` of a section whose first child is at `section_start`, is
/// laid out as a line. Word decides by the mark's place in its section, not
/// by its `w:pPr`, following docxide-pdf's Word-probed rule (issue #2232):
///
/// - The first block of its section keeps its line, as Word's export of
///   docxide-pdf's `page-header-ordinary-marker` shows for a bare mark.
/// - After other blocks it takes no height: `paragraph-offset-frame-no-frame`
///   drops a 14pt mark with 4pt after, and `section-mark-after-table-float-*`
///   a 1.5-line one after a floating table.
/// - In compatibility mode 15, a mark right after an inline table keeps its
///   line when the next section starts continuously
///   (`section-mark-after-table-inline-compat15`); mode 14 drops it.
///
/// `last_output` is the converted output of the body child before the mark.
///
/// A mark that takes no line before a continuous section still has a say in
/// the gap: see [`pass_on_section_mark_after`].
fn empty_section_mark_keeps_line(
    body: &[docx_rs::DocumentChild],
    section_start: usize,
    index: usize,
    last_output: Option<&TaggedElement>,
    compatibility_mode: WordCompatibilityMode,
    final_section: &docx_rs::SectionProperty,
) -> bool {
    let Some(previous) = body[section_start..index]
        .iter()
        .rev()
        .find(|child| is_body_block(child))
    else {
        return true;
    };
    compatibility_mode == WordCompatibilityMode::Word2013OrLater
        && matches!(previous, docx_rs::DocumentChild::Table(_))
        && matches!(
            last_output,
            Some(TaggedElement::Plain(blocks)) if matches!(blocks.last(), Some(Block::Table(_)))
        )
        && next_section_starts_continuously(body, index, final_section)
}

/// A body child Word lays out as a block of its section; bookmark and
/// comment markers take no place.
fn is_body_block(child: &docx_rs::DocumentChild) -> bool {
    matches!(
        child,
        docx_rs::DocumentChild::Paragraph(_)
            | docx_rs::DocumentChild::Table(_)
            | docx_rs::DocumentChild::StructuredDataTag(_)
            | docx_rs::DocumentChild::TableOfContents(_)
    )
}

/// Whether the section after the one the mark at body index `index` closes
/// starts on the same page. That is the next section's own `w:type`, on the
/// next section mark or else on the body's closing `w:sectPr`.
fn next_section_starts_continuously(
    body: &[docx_rs::DocumentChild],
    index: usize,
    final_section: &docx_rs::SectionProperty,
) -> bool {
    let next_section = section_properties(&body[index + 1..])
        .next()
        .unwrap_or(final_section);
    next_section.section_type == Some(docx_rs::SectionType::Continuous)
}

fn section_properties(
    body: &[docx_rs::DocumentChild],
) -> impl Iterator<Item = &docx_rs::SectionProperty> {
    body.iter().filter_map(|child| match child {
        docx_rs::DocumentChild::Paragraph(paragraph) => {
            paragraph.property.section_property.as_ref()
        }
        _ => None,
    })
}

/// The `w:after` of a converted blank paragraph, as
/// [`is_blank_paragraph_output`] accepts it; an unstated one is zero.
fn blank_paragraph_space_after(converted: &[TaggedElement]) -> Option<f64> {
    match converted {
        [TaggedElement::Plain(blocks)] => match blocks.as_slice() {
            [Block::Paragraph(paragraph)] => Some(paragraph.style.space_after.unwrap_or(0.0)),
            _ => None,
        },
        _ => None,
    }
}

/// Whether the converted output ends at a page or column break, so a section
/// mark after it opens the next section at the top of a page or column.
fn ends_with_layout_break(output: Option<&TaggedElement>) -> bool {
    matches!(
        output,
        Some(TaggedElement::Plain(blocks))
            if matches!(blocks.last(), Some(Block::PageBreak | Block::ColumnBreak))
    )
}

/// Whether the next paragraph after `converted` starts at the top of a page without a break of
/// its own: right after a page break, or first in a flow that starts at one
/// (`flow_starts_at_page_top`).
fn stands_at_page_top(converted: &[TaggedElement], flow_starts_at_page_top: bool) -> bool {
    converted
        .iter()
        .rev()
        .find(|element| !matches!(element, TaggedElement::Plain(blocks) if blocks.is_empty()))
        .map_or(flow_starts_at_page_top, |element| {
            matches!(
                element,
                TaggedElement::Plain(blocks) if matches!(blocks.last(), Some(Block::PageBreak))
            )
        })
}

/// Hand the `w:after` of an empty section mark that took no line to the first
/// paragraph of `converted`, the first block of the continuous section after
/// it. Word lays that paragraph out after the previous paragraph's whole
/// `w:after`, plus only the part of its own `w:before` beyond the mark's
/// `w:after`: `after + max(0, before − mark after)`, not the larger of the two
/// (docxide-pdf's `section_break_spacing`, from Word probes; Word's export of
/// docxide-pdf's `scraped/covid_insomnia_mental_health` starts its numbered
/// heading 12 + 10pt below the paragraph before its 0pt mark).
fn pass_on_section_mark_after(converted: &mut [TaggedElement], mark_after: f64) {
    let style: Option<&mut ParagraphStyle> = match converted.first_mut() {
        Some(TaggedElement::Plain(blocks)) => blocks.iter_mut().find_map(|block| match block {
            Block::Paragraph(paragraph) => Some(&mut paragraph.style),
            Block::Caption(caption) => Some(&mut caption.paragraph.style),
            _ => None,
        }),
        Some(TaggedElement::ListParagraph { paragraph, .. }) => Some(&mut paragraph.style),
        None => None,
    };
    if let Some(style) = style {
        style.section_mark_after = Some(mark_after);
    }
}

/// Whether a body paragraph converted to one that paints nothing.
fn is_blank_paragraph_output(converted: &[TaggedElement]) -> bool {
    matches!(converted, [TaggedElement::Plain(blocks)] if paint_nothing(blocks))
}

/// Whether the blocks of a paragraph are one paragraph that paints nothing: no text,
/// link, note or inline box, and no border or shading.
fn paint_nothing(blocks: &[Block]) -> bool {
    matches!(
        blocks,
        [Block::Paragraph(paragraph)] if paragraph.runs.iter().all(|run| {
            run.text.is_empty() && run_shows_only_spaces(run)
        }) && paragraph.style.background.is_none()
            && paragraph.style.border.is_none()
    )
}

/// A body paragraph in a `w:framePr` frame that Word lifts out of the flow,
/// whose converted paragraph is undecorated and has no text but spaces, in a
/// frame that shows nothing. Adjacent paragraphs with an identical
/// `w:framePr` share one frame, as does a table whose cell paragraphs carry
/// it, so the frame shows nothing when none of them does. Such a paragraph
/// leaves no line in the flow: Word's exports of docxide-pdf's
/// `empty-frame-control` and `cont-first-first-fits` advance the next text as
/// if it were absent (issue #2161), and those of `empty-margin-frame-14-*` do
/// the same for groups of two and three (issue #2231). An empty paragraph in a
/// frame with text or a table is a line of the frame's own content, so it
/// keeps it.
///
/// The other paragraphs of the frame are judged on their source runs, which
/// cannot tell a paragraph style's border or shading.
///
/// `frames` holds each flow child's [`leading_frame_property`].
fn is_empty_lifted_frame(
    converted: &[TaggedElement],
    body: &[FlowChild<'_>],
    frames: &[Option<docx_rs::FrameProperty>],
    index: usize,
) -> bool {
    let Some(frame) = frames[index].as_ref() else {
        return false;
    };
    let shares_frame = |mate: &usize| frames[*mate].as_ref() == Some(frame);
    let mut frame_mates = (0..index)
        .rev()
        .take_while(shares_frame)
        .chain((index + 1..body.len()).take_while(shares_frame))
        .map(|mate| &body[mate]);
    frame_lifts_out_of_flow(frame)
        && matches!(
            converted,
            [TaggedElement::Plain(blocks)] if matches!(
                blocks.as_slice(),
                [Block::Paragraph(paragraph)] if paragraph
                    .runs
                    .iter()
                    .all(run_shows_only_spaces)
                    && paragraph.style.background.is_none()
                    && paragraph.style.border.is_none()
            )
        )
        && frame_mates
            .all(|child| matches!(child, FlowChild::Paragraph(mate) if shows_only_spaces(mate)))
}

/// Keep an empty framed paragraph's line in the box Word 2013 and later keep
/// for its frame at the top margin ([`top_margin_frame_box`]), returning the
/// box when this paragraph opens it. The frame's first paragraph with a line
/// opens the box, and its later lines join it. A paragraph that ends its
/// section adds no line: Word's export of docxide-pdf's
/// `empty-margin-frame-15-one-empty` keeps one line for an empty paragraph
/// and the section mark after it (issue #2231).
///
/// `open_box` is the flow index the frame of the box opened last starts at.
fn keep_line_in_top_margin_frame_box(
    elements: &mut [TaggedElement],
    open_box: &mut Option<usize>,
    para: &docx_rs::Paragraph,
    converted: Vec<TaggedElement>,
    frames: &[Option<docx_rs::FrameProperty>],
    index: usize,
) -> Vec<TaggedElement> {
    let Some(frame_property) = frames[index].as_ref() else {
        return Vec::new();
    };
    if para.property.section_property.is_some() {
        return Vec::new();
    }
    let Some(mut frame) = top_margin_frame_box(frame_property) else {
        return Vec::new();
    };
    let lines: Vec<Block> = converted
        .into_iter()
        .flat_map(|element| match element {
            TaggedElement::Plain(blocks) => blocks,
            TaggedElement::ListParagraph { .. } => Vec::new(),
        })
        .collect();
    let frame_start: usize = frame_start(frames, index);
    if *open_box == Some(frame_start)
        && let Some(TaggedElement::Plain(blocks)) = elements.last_mut()
        && let [Block::TextFrame(open)] = blocks.as_mut_slice()
    {
        open.content.extend(lines);
        return Vec::new();
    }
    tracing::debug!(
        format = "DOCX",
        flow_index = index,
        x_pt = frame.x,
        width_pt = frame.width,
        "Empty frame keeps its box at the top margin"
    );
    frame.content = lines;
    *open_box = Some(frame_start);
    vec![TaggedElement::Plain(vec![Block::TextFrame(Box::new(
        frame,
    ))])]
}

fn run_shows_only_spaces(run: &Run) -> bool {
    run.text.bytes().all(|byte| byte == b' ')
        && run.href.is_none()
        && run.footnote.is_none()
        && run.inline_box.is_none()
}

/// Whether a source paragraph holds nothing but spaces: runs of space-only
/// text and zero-width bookmark and comment markers. A tab, a break, a
/// picture, a field or a link is content.
fn shows_only_spaces(para: &docx_rs::Paragraph) -> bool {
    para.children.iter().all(|child| match child {
        docx_rs::ParagraphChild::Run(run) => run.children.iter().all(|run_child| {
            matches!(run_child, docx_rs::RunChild::Text(text) if text.text.bytes().all(|byte| byte == b' '))
        }),
        docx_rs::ParagraphChild::BookmarkStart(_)
        | docx_rs::ParagraphChild::BookmarkEnd(_)
        | docx_rs::ParagraphChild::CommentStart(_)
        | docx_rs::ParagraphChild::CommentEnd(_) => true,
        _ => false,
    })
}

/// A body paragraph alone in a `w:framePr` frame hung below its own place in
/// the flow, as [`body_text_frame`] describes, carrying the paragraph's
/// converted blocks. Adjacent paragraphs, or a table, that share an identical
/// frame stay in the flow, as does a list paragraph or one holding a page or
/// column break, which a placed frame cannot hold.
///
/// TODO(frames shared by several paragraphs): Word draws a group of
/// paragraphs with an identical `w:framePr` in one frame.
fn lifted_text_frame(
    converted: &[TaggedElement],
    frames: &[Option<docx_rs::FrameProperty>],
    index: usize,
) -> Option<TextFrame> {
    let frame_property: &docx_rs::FrameProperty = frames[index].as_ref()?;
    let mut frame: TextFrame = body_text_frame(frame_property)?;
    let shares_frame = |neighbour: Option<&Option<docx_rs::FrameProperty>>| {
        neighbour.and_then(Option::as_ref) == Some(frame_property)
    };
    if shares_frame(
        index
            .checked_sub(1)
            .and_then(|previous| frames.get(previous)),
    ) || shares_frame(frames.get(index + 1))
    {
        return None;
    }
    for element in converted {
        let TaggedElement::Plain(blocks) = element else {
            return None;
        };
        if blocks
            .iter()
            .any(|block| matches!(block, Block::PageBreak | Block::ColumnBreak))
        {
            return None;
        }
        frame.content.extend(blocks.iter().cloned());
    }
    (!frame.content.is_empty()).then_some(frame)
}

/// The run of adjacent flow children that share a frame Word keeps at a
/// fixed place on its page, as [`join_fixed_text_frame`] last saw it.
struct FixedFrameGroup {
    /// The flow index the run starts at.
    start: usize,
    /// Whether the run is drawn in its frame, or stays in the flow because one
    /// of its children holds what a placed frame cannot.
    lifted: bool,
}

/// Draw a flow child in the `w:framePr` frame Word keeps at a fixed place on
/// its page ([`fixed_text_frame`]), together with the adjacent children that
/// share the frame: the first opens it, and the others join it while it is
/// still the last element. Returns what the flow keeps: the frame when this
/// child opens it, nothing when it joins one, and the child's own blocks when
/// its frame stays in the flow.
///
/// A frame whose children show nothing but spaces stays in the flow, each
/// empty paragraph keeping its line: no Word reference shows such a frame
/// that keeps text off its sides leaving no line, as [`frame_lifts_out_of_flow`]
/// notes.
///
/// A frame holds paragraphs, tables and inline pictures. A child holding
/// anything else — a list paragraph, a page or column break, a floating or
/// grouped drawing — keeps the whole frame in the flow, its earlier children
/// included, as before frames were lifted: a drawing group's zero-size
/// anchor boxes spread across a placed block's line instead of stacking at
/// their anchor.
///
/// TODO(lists and drawings in a fixed frame): Word draws them in the frame
/// too.
///
/// `frames` holds each flow child's [`leading_frame_property`].
fn join_fixed_text_frame(
    elements: &mut Vec<TaggedElement>,
    group: &mut Option<FixedFrameGroup>,
    mut frame: TextFrame,
    converted: Vec<TaggedElement>,
    body: &[FlowChild<'_>],
    frames: &[Option<docx_rs::FrameProperty>],
    index: usize,
) -> Vec<TaggedElement> {
    let start: usize = frame_start(frames, index);
    let fits_in_frame: bool = converted.iter().all(|element| {
        matches!(element, TaggedElement::Plain(blocks) if blocks.iter().all(|block| matches!(
            block,
            Block::Paragraph(_)
                | Block::Caption(_)
                | Block::Table(_)
                | Block::Image(_)
                | Block::InlineImages(_)
        )))
    });
    if let Some(open) = group.as_mut()
        && open.start == start
    {
        if !open.lifted {
            return converted;
        }
        let open_frame: Option<&mut TextFrame> = match elements.last_mut() {
            Some(TaggedElement::Plain(blocks)) => match blocks.as_mut_slice() {
                [Block::TextFrame(open_frame)] => Some(open_frame),
                _ => None,
            },
            _ => None,
        };
        if let Some(open_frame) = open_frame {
            if fits_in_frame {
                open_frame
                    .content
                    .extend(converted.into_iter().flat_map(plain_blocks));
                return Vec::new();
            }
            let earlier: Vec<Block> = std::mem::take(&mut open_frame.content);
            elements.pop();
            elements.push(TaggedElement::Plain(earlier));
            open.lifted = false;
            return converted;
        }
    }
    let frame_shows_something: bool = (start..body.len())
        .take_while(|&mate| frames[mate] == frames[start])
        .any(|mate| match body[mate] {
            FlowChild::Paragraph(paragraph) => !shows_only_spaces(paragraph),
            _ => true,
        });
    if !fits_in_frame || !frame_shows_something {
        *group = Some(FixedFrameGroup {
            start,
            lifted: false,
        });
        return converted;
    }
    tracing::debug!(
        format = "DOCX",
        flow_index = index,
        x_pt = frame.x,
        y_pt = frame.y,
        width_pt = frame.width,
        "Framed body content drawn at its place on the page"
    );
    frame.content = converted.into_iter().flat_map(plain_blocks).collect();
    *group = Some(FixedFrameGroup {
        start,
        lifted: true,
    });
    vec![TaggedElement::Plain(vec![Block::TextFrame(Box::new(
        frame,
    ))])]
}

/// A plain element's blocks. A list paragraph has none here:
/// [`join_fixed_text_frame`] keeps those in the flow.
fn plain_blocks(element: TaggedElement) -> Vec<Block> {
    match element {
        TaggedElement::Plain(blocks) => blocks,
        TaggedElement::ListParagraph { .. } => Vec::new(),
    }
}

/// The flow index at which the run of children sharing the frame of the
/// child at `index` starts.
fn frame_start(frames: &[Option<docx_rs::FrameProperty>], index: usize) -> usize {
    index
        - frames[..index]
            .iter()
            .rev()
            .take_while(|frame| *frame == &frames[index])
            .count()
}

/// The `w:framePr` a flow child would sit in: a paragraph's, or a table's
/// first cell paragraph's, which is how Word frames a table, merged over its
/// paragraph style's ([`effective_frame_property`]). A paragraph that names
/// no style takes the default paragraph style's, `default_style_id`.
fn leading_frame_property(
    child: FlowChild<'_>,
    style_frames: &HashMap<String, docx_rs::FrameProperty>,
    default_style_id: Option<&str>,
) -> Option<docx_rs::FrameProperty> {
    let paragraph: &docx_rs::Paragraph = match child {
        FlowChild::Paragraph(paragraph) => paragraph,
        FlowChild::Table(table) => {
            let docx_rs::TableChild::TableRow(row) = table.rows.first()?;
            let docx_rs::TableRowChild::TableCell(cell) = row.cells.first()?;
            match cell.children.first()? {
                docx_rs::TableCellContent::Paragraph(paragraph) => paragraph,
                _ => return None,
            }
        }
        FlowChild::Other => return None,
    };
    let style_id: Option<&str> = get_paragraph_style_id(&paragraph.property).or(default_style_id);
    effective_frame_property(
        &paragraph.property,
        style_id.and_then(|style_id| style_frames.get(style_id)),
    )
}

/// Whether Word lays an empty paragraph's `w:framePr` frame outside the body
/// flow, following docxide-pdf's Word-probed `is_empty_wrapping_frame`. A
/// frame stating only its `w:wrap` flows as a plain paragraph, and an inline
/// one sits in the flow. One that keeps text off its sides (`none`,
/// `notBeside`) or states its own height is not judged here: no reference
/// shows those leaving no line, and [`fixed_text_frame`] draws those it
/// places.
fn frame_lifts_out_of_flow(frame: &docx_rs::FrameProperty) -> bool {
    let placement = docx_rs::FrameProperty {
        wrap: None,
        ..frame.clone()
    };
    placement != docx_rs::FrameProperty::default()
        && frame.y_align.as_deref() != Some("inline")
        && !matches!(frame.wrap.as_deref(), Some("none" | "notBeside"))
        && frame.h.is_none_or(|height| height == 0)
}

fn push_inline_images(
    out: &mut Vec<Block>,
    inline_images: &mut Vec<Block>,
    para: &docx_rs::Paragraph,
    resolved_style: Option<&ResolvedStyle>,
    flow: ParagraphFlow<'_>,
) {
    if inline_images.is_empty() {
        return;
    }
    let alignment: Option<Alignment> = paragraph_alignment(para);
    let style: ParagraphStyle = merge_paragraph_style(
        &extract_paragraph_style(&para.property),
        None,
        resolved_style,
    );
    let spacing: Option<ImageParagraphSpacing> = paragraph_image_spacing(&style, flow);
    let indent: Option<ImageParagraphIndent> = paragraph_image_indent(&style);
    let mut grouped: Vec<ImageData> = Vec::new();

    for block in inline_images.drain(..) {
        match block {
            Block::Image(mut image) => {
                // Inline images inherit the containing paragraph's alignment,
                // `w:spacing` and `w:ind`: the picture consumes the paragraph,
                // so the gaps Word draws around it (issue #499) and the indents
                // it starts from (issue #2201) have to travel with the picture
                // instead.
                if image.alignment.is_none() {
                    image.alignment = alignment;
                }
                if image.paragraph_spacing.is_none() {
                    image.paragraph_spacing = spacing;
                }
                if image.paragraph_indent.is_none() {
                    image.paragraph_indent = indent;
                }
                grouped.push(image)
            }
            other => {
                flush_inline_image_group(out, &mut grouped);
                out.push(other);
            }
        }
    }
    flush_inline_image_group(out, &mut grouped);
}

fn flush_inline_image_group(out: &mut Vec<Block>, grouped: &mut Vec<ImageData>) {
    match grouped.len() {
        0 => {}
        1 => out.push(Block::Image(grouped.pop().expect("one inline image"))),
        _ => out.push(Block::InlineImages(std::mem::take(grouped))),
    }
}

/// The paragraph's explicit horizontal alignment, if any.
fn paragraph_alignment(para: &docx_rs::Paragraph) -> Option<Alignment> {
    extract_paragraph_style(&para.property).alignment
}

/// The `w:spacing` a picture paragraph contributes to the flow.
///
/// Read from the same style merge a text paragraph uses, so spacing
/// inherited from `styles.xml` counts as well as direct formatting, and a gap
/// that nothing states falls back to the same one (issue #2109).
fn paragraph_image_spacing(
    style: &ParagraphStyle,
    flow: ParagraphFlow<'_>,
) -> Option<ImageParagraphSpacing> {
    let unstated_after: f64 =
        word_compatible_paragraph_space_after_pt(flow.paragraph_property_defaults_are_declared);
    let mut spacing = ImageParagraphSpacing {
        before: style.space_before,
        after: style
            .space_after
            .or_else(|| (unstated_after > 0.0).then_some(unstated_after)),
    };
    flow.contextual_spacing
        .apply(&mut spacing.before, &mut spacing.after);
    (spacing != ImageParagraphSpacing::default()).then_some(spacing)
}

/// The `w:ind` a picture paragraph places its pictures by, from the same
/// style merge as [`paragraph_image_spacing`]: a text paragraph's indents,
/// because Word lays an inline picture out like a glyph (issue #2201).
fn paragraph_image_indent(style: &ParagraphStyle) -> Option<ImageParagraphIndent> {
    let indent = ImageParagraphIndent {
        left: style.indent_left.unwrap_or(0.0),
        right: style.indent_right.unwrap_or(0.0),
        first_line: style.indent_first_line.unwrap_or(0.0),
    };
    (indent != ImageParagraphIndent::default()).then_some(indent)
}

/// Where the first line of a paragraph starts in its column, for a run of its
/// drawings before any text.
///
/// TODO(position in the line): a centred, right-aligned or right-to-left line
/// and one of a list count as if they started at the column.
fn anchored_line_start_pt(
    run: &docx_rs::Run,
    para: &docx_rs::Paragraph,
    resolved_style: Option<&ResolvedStyle>,
    is_rtl: bool,
) -> f64 {
    let has_drawing: bool = run
        .children
        .iter()
        .any(|child| matches!(child, docx_rs::RunChild::Drawing(_)));
    if !has_drawing {
        return 0.0;
    }
    let style: ParagraphStyle = merge_paragraph_style(
        &extract_paragraph_style(&para.property),
        None,
        resolved_style,
    );
    let starts_at_left: bool = !is_rtl
        && matches!(
            style.alignment,
            None | Some(Alignment::Left | Alignment::Justify)
        );
    if !starts_at_left {
        return 0.0;
    }
    paragraph_image_indent(&style).map_or(0.0, |indent| indent.left + indent.first_line)
}

fn push_paragraph_from_runs(
    out: &mut Vec<Block>,
    para: &docx_rs::Paragraph,
    resolved_style: Option<&ResolvedStyle>,
    style_map: &StyleMap,
    flow: ParagraphFlow<'_>,
    runs: &mut Vec<Run>,
    caption_identifier: Option<&str>,
) {
    out.push(build_paragraph_block(
        para,
        resolved_style,
        style_map,
        flow,
        runs,
        caption_identifier,
    ));
}

/// The block a paragraph's collected runs become: a caption when the paragraph
/// carries a `SEQ` field a `TOC \a` list collects, an ordinary paragraph
/// otherwise. Built rather than pushed so a paragraph whose mark was removed can
/// be held back for the next one instead (issue #1710).
fn build_paragraph_block(
    para: &docx_rs::Paragraph,
    resolved_style: Option<&ResolvedStyle>,
    style_map: &StyleMap,
    flow: ParagraphFlow<'_>,
    runs: &mut Vec<Run>,
    caption_identifier: Option<&str>,
) -> Block {
    let mut explicit_para_style = extract_paragraph_style(&para.property);
    explicit_para_style.background = flow.background;
    explicit_para_style.word_wrap = flow.word_wrap;
    let explicit_tab_overrides = extract_tab_stop_overrides(&para.property.tabs);
    let mut style = merge_paragraph_style(
        &explicit_para_style,
        explicit_tab_overrides.as_deref(),
        resolved_style,
    );
    // Before anything reads the runs' text, which must see only `'\n'`.
    style.clearing_breaks = take_clearing_break_markers(runs);
    if let Some(spacing) = flow.table_spacing {
        if explicit_para_style.space_after.is_none()
            && !resolved_style.is_some_and(|s| s.paragraph_space_after_is_explicit)
        {
            style.space_after = spacing.after.or(style.space_after);
        }
        if explicit_para_style.line_spacing.is_none()
            && !resolved_style.is_some_and(|s| s.paragraph_line_spacing_is_explicit)
        {
            style.line_spacing = spacing.line.or(style.line_spacing);
        }
    }
    if flow.is_rtl {
        style.direction = Some(TextDirection::Rtl);
    }
    apply_word_compatible_paragraph_defaults(
        &mut style,
        flow.paragraph_property_defaults_are_declared,
    );
    // After the fallback gap is in place, so a dropped `w:after` includes it.
    flow.contextual_spacing
        .apply(&mut style.space_before, &mut style.space_after);
    // Word's built-in Korean Normal — in force exactly when no document-defined
    // style resolves for the paragraph — breaks Hangul lines at character
    // level, where a document-defined style keeps each eojeol whole. Measured
    // by the #833 probe series: the same bare sentence flips between breaking
    // `표시되어야` after `표` and declining that syllable at 524.1pt of a
    // 524.45pt measure when only a default-style definition is added, a
    // referenced `ListParagraph` or `Heading6` flips it alone, and `w:numPr`
    // without a style does not. Same trigger as the auto space below
    // (issue #732); every paragraph #626 measured as eojeol-whole is
    // `ListParagraph`-styled. Recorded as an effective `w:wordWrap` default so
    // an explicit `w:val` keeps outranking it either way (issue #730).
    if style.word_wrap.is_none() && !flow.effective_style_is_defined {
        style.word_wrap = Some(false);
    }
    // Word's automatic East Asian/Latin space, applied once per paragraph so a
    // boundary falling between two runs is caught too. It goes only to
    // paragraphs whose effective style the document defines: Word's built-in
    // Korean Normal suppresses the space, and any explicit definition — the
    // paragraph's own resolvable `w:pStyle`, or a defined default style —
    // replaces that built-in and restores the spec default of on
    // (issue #732). This one predicate is what the earlier container and
    // alignment readings were each seeing a slice of: the corpus cells
    // (issue #627), its centred date line (issue #728) and its justified
    // paragraphs are all *bare* paragraphs in packages that define no default
    // style, while its widened list items and #521's all-widening probe are
    // styled or Normal-defining.
    let entry_text: Option<String> = caption_identifier.map(|_| caption_entry_text(runs));
    // Alignment is not part of the predicate. A one-factor probe that patched
    // only `w:jc` in a Normal-defining package measured left, centred,
    // justified and right at the same +2.588pt per boundary, and a stretch
    // sweep showed why the earlier justified reading looked different: Word
    // hands a line's justification demand to its word spaces first, widening
    // the auto space only once they reach half an em. Our quarter em is
    // therefore what Word draws for every line whose demand its word spaces
    // absorb, and it is the natural width Word breaks lines on either way
    // (issue #1053).
    if flow.effective_style_is_defined {
        insert_east_asian_auto_space(runs);
    }
    // Word gives a `<w:p>` with no runs a full line of its own, sized from the
    // paragraph mark's resolved run formatting — so a table row of nothing but
    // empty paragraphs is as tall as a row of text (issue #1700). Nothing
    // downstream can rebuild that resolution: the mark paints no glyph, so it
    // reaches codegen as no run at all. Resolved through the same cascade a
    // run takes, so `w:pPr/w:rPr` outranks the `w:pStyle` and both outrank
    // `w:rPrDefault`.
    // A last line that holds only tabs is as tall as that mark too.
    if runs.is_empty() || crate::render::typst_gen::ends_with_tab(runs) {
        style.paragraph_mark_text_style = Some(Box::new(resolve_run_style(
            &para.property.run_property,
            resolved_style,
            style_map,
            flow.theme_fonts,
        )));
    }
    let mark_style = || {
        resolve_run_style(
            &para.property.run_property,
            resolved_style,
            style_map,
            flow.theme_fonts,
        )
    };
    hold_picture_lines(
        runs,
        style.line_spacing,
        flow.word_compatibility_mode,
        mark_style,
    );
    super::docx_blank_runs::leave_spaces_out_of_line_heights(runs, mark_style);
    let paragraph = Paragraph {
        style,
        runs: std::mem::take(runs),
    };
    match (caption_identifier, entry_text) {
        (Some(identifier), Some(entry_text)) => Block::Caption(Caption {
            identifier: identifier.to_string(),
            entry_text,
            paragraph,
        }),
        _ => Block::Paragraph(paragraph),
    }
}

/// The text a `TOC \a` list shows for a caption.
///
/// Word lists the caption without the label and the number that precede it —
/// `종전 헤드리스 변환 스택과 …`, not `그림 1  종전 헤드리스 변환 스택과 …`.
/// The number is its own run, produced by the `SEQ` field, so everything from
/// the run after it onward is the caption proper.
///
/// Read before `insert_east_asian_auto_space` rewrites the runs: those markers
/// are an instruction about the caption's own layout, and the list entry is a
/// separate piece of text that gets its own. Taking the text afterwards
/// carried them into the entry, where they rendered as stray glyphs.
fn caption_entry_text(runs: &[Run]) -> String {
    let after_number = runs
        .iter()
        .position(|run| !run.text.is_empty() && run.text.chars().all(|c| c.is_ascii_digit()))
        .map(|index| index + 1)
        .unwrap_or(0);
    runs[after_number..]
        .iter()
        .flat_map(|run| run.text.chars())
        .filter(|ch| !crate::render::typst_gen::is_check_box(*ch))
        .collect::<String>()
        .trim()
        .to_string()
}

#[cfg(test)]
#[path = "docx_tests.rs"]
mod tests;

#[cfg(test)]
#[path = "docx_alt_chunk_tests.rs"]
mod alt_chunk_tests;
