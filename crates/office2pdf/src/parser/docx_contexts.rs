#[path = "docx_context_anchor.rs"]
mod anchor;
#[path = "docx_context_bidi.rs"]
mod bidi;
#[path = "docx_context_chart.rs"]
mod chart;
#[path = "docx_context_columns.rs"]
mod columns;
#[path = "docx_context_contextual_spacing.rs"]
mod contextual_spacing;
#[path = "docx_context_shape.rs"]
mod docx_context_shape;
#[path = "docx_context_drawing.rs"]
mod drawing;
#[path = "docx_context_fields.rs"]
mod fields;
#[path = "docx_context_note_numbers.rs"]
mod note_numbers;
#[path = "docx_context_notes.rs"]
mod notes;
#[path = "docx_context_page_borders.rs"]
mod page_borders;
#[path = "docx_context_page_break_before.rs"]
mod page_break_before;
#[path = "docx_context_page_numbers.rs"]
mod page_numbers;
#[path = "docx_context_paragraph_cursor.rs"]
mod paragraph_cursor;
#[path = "docx_context_paragraph_flag.rs"]
mod paragraph_flag;
#[path = "docx_context_paragraph_mark.rs"]
mod paragraph_mark;
#[path = "docx_context_paragraph_shading.rs"]
mod paragraph_shading;
#[path = "docx_context_picture.rs"]
mod picture;
#[path = "docx_context_run_scan.rs"]
mod run_scan;
#[path = "docx_context_table_header.rs"]
mod table_header;
#[path = "docx_context_table_style.rs"]
mod table_style;
#[path = "docx_context_vml.rs"]
mod vml;
#[path = "docx_context_word_wrap.rs"]
mod word_wrap;
#[path = "docx_context_wrap.rs"]
mod wrap;

pub(super) use anchor::{
    AnchorRun, frame_align as anchor_frame_align, frame_anchor as anchor_frame, place_drawing,
};
pub(super) use bidi::{BidiContext, BidiStyles, scan_story_bidi_paragraphs};
pub(super) use chart::{ChartContext, PlacedCharts, build_chart_context_from_xml};
pub(super) use columns::{extract_column_layout_from_section_property, scan_column_layouts};
pub(super) use contextual_spacing::{ContextualSpacingContext, ParagraphContextualSpacing};
pub(super) use docx_context_shape::{
    DrawingShapeContext, InlineGroupExtent, WpgDrawingInfo, WpgPicture, WpgShapeInfo,
};
pub(super) use drawing::{DrawingTextBoxContext, DrawingTextBoxInfo};
pub(super) use fields::{
    FieldContent, FieldContext, PageFieldScan, seq_identifier, toc_caption_identifier,
    toc_heading_depth,
};
pub(super) use notes::{
    NoteContent, NoteContext, NoteReference, ReferencedNote, build_note_context_from_xml,
    is_note_reference_run, read_zip_text,
};
pub(super) use page_borders::scan_page_borders;
pub(super) use page_break_before::PageBreakBeforeContext;
pub(super) use page_numbers::scan_page_numbering;
pub(super) use paragraph_cursor::hides_its_drawings;
pub(super) use paragraph_mark::ParagraphMarkContext;
pub(super) use paragraph_shading::{ParagraphShadingContext, scan_style_paragraph_shading};
pub(super) use picture::{
    AnchorAxisPlacement, AnchorPlacement, DrawingMetadata, PictureCropContext, doc_pr_states_hidden,
};
pub(super) use run_scan::{
    ParagraphRunScan, RunScan, RunScanContext, ScannedNoteReference, content_length,
};
pub(super) use table_header::TableHeaderContext;
#[cfg(test)]
pub(super) use table_header::scan_table_headers;
pub(super) use table_style::{
    ResolvedTableStyle, TableCellPlace, TableStyleContext, apply_table_text_style,
};
pub(super) use vml::{VmlTextBoxContext, VmlTextBoxInfo, horizontal_rule};
pub(super) use word_wrap::{WordWrapContext, scan_style_word_wrap};
pub(super) use wrap::{WrapContext, build_wrap_context_from_xml};

use super::lists::NumberingContext;
use super::sections::HeaderFooterStyleContext;
use super::styles::DOC_DEFAULT_STYLE_ID;
use super::tables::ColumnsAtTable;
use super::text::ThemeFonts;
use crate::ir::WordCompatibilityMode;

/// Bundled conversion contexts threaded through the recursive DOCX call tree.
///
/// Groups the context types that were previously passed as individual
/// parameters, eliminating `#[allow(clippy::too_many_arguments)]` annotations.
pub(super) struct DocxConversionContext {
    pub(super) theme_fonts: ThemeFonts,
    pub(super) numbering: NumberingContext,
    pub(super) notes: NoteContext,
    pub(super) wraps: WrapContext,
    pub(super) picture_crops: PictureCropContext,
    pub(super) placed_charts: PlacedCharts,
    pub(super) drawing_text_boxes: DrawingTextBoxContext,
    pub(super) drawing_shapes: DrawingShapeContext,
    pub(super) smartart: super::smartart::SmartArtContext,
    pub(super) table_headers: TableHeaderContext,
    pub(super) table_styles: TableStyleContext,
    pub(super) vml_text_boxes: VmlTextBoxContext,
    pub(super) bidi: BidiContext,
    /// Each run's own `w14:ligatures` (issue #2205) and its line breaks'
    /// `w:clear` (issue #2230), which docx-rs drops.
    pub(super) run_scan: RunScanContext,
    pub(super) paragraph_shading: ParagraphShadingContext,
    pub(super) word_wraps: WordWrapContext,
    /// Each paragraph's `w:contextualSpacing`, which drops `w:spacing` gaps
    /// between paragraphs of the same style (issue #1684).
    pub(super) contextual_spacing: ContextualSpacingContext,
    /// Which paragraphs start a page through `w:pageBreakBefore` (issue #2903).
    pub(super) page_breaks_before: PageBreakBeforeContext,
    /// Whether the paragraph mark after a page break is a line of the page the break starts
    /// (`w:splitPgBreakAndParaMark`, issue #2907).
    pub(super) page_breaks_move_the_mark: bool,
    /// Whether the paragraph mark after a column break is a line of the column the break
    /// starts, in the section being converted (issue #2273).
    pub(super) column_breaks_move_the_mark: std::cell::Cell<bool>,
    /// The columns around the next table of the body, taken when it is converted.
    pub(super) columns_at_table: std::cell::Cell<Option<ColumnsAtTable>>,
    /// Which paragraph marks a tracked deletion or move removed from the final
    /// document, so those paragraphs merge into the next one (issue #1710).
    pub(super) paragraph_marks: ParagraphMarkContext,
    pub(super) fields: FieldContext,
    /// Whether `word/styles.xml` explicitly defines the default paragraph
    /// style. Decides the East Asian auto space for paragraphs without a
    /// resolvable `w:pStyle` (issue #732).
    pub(super) default_paragraph_style_is_defined: bool,
    /// Whether `word/styles.xml` declares `w:docDefaults/w:pPrDefault`.
    /// Decides the `w:spacing w:after` a paragraph that states none takes:
    /// zero with the element, Word's built-in 8pt without it (issue #1085).
    pub(super) paragraph_property_defaults_are_declared: bool,
    /// The document's compatibility mode, which decides how high the lines are that hold
    /// nothing but pictures (issue #3032).
    pub(super) word_compatibility_mode: WordCompatibilityMode,
}

impl DocxConversionContext {
    /// Build independent cursors for a header or footer, whose tables and text boxes
    /// must not consume the document body's pre-scanned entries. `story_xml` holds, in
    /// a `w:body`, just what is converted with them (see `docx_story_scans`).
    pub(super) fn for_header_footer_story(
        story_xml: &str,
        styles_xml: Option<&str>,
        theme_xml: Option<&str>,
        styles: HeaderFooterStyleContext<'_>,
    ) -> Self {
        let story_xml: Option<&str> = Some(story_xml);
        Self {
            theme_fonts: styles.theme_fonts.clone(),
            numbering: styles.numbering.for_new_story(),
            smartart: super::smartart::SmartArtContext::default(),
            notes: NoteContext::empty(),
            wraps: build_wrap_context_from_xml(story_xml),
            picture_crops: PictureCropContext::from_xml(story_xml),
            placed_charts: PlacedCharts::default(),
            drawing_text_boxes: DrawingTextBoxContext::from_xml_with_theme(story_xml, theme_xml),
            drawing_shapes: DrawingShapeContext::from_xml_with_theme(story_xml, theme_xml),
            table_headers: TableHeaderContext::from_xml(story_xml),
            table_styles: TableStyleContext::from_xml(story_xml, styles_xml),
            vml_text_boxes: VmlTextBoxContext::from_xml(story_xml),
            bidi: BidiContext::from_xml(story_xml, styles_xml),
            run_scan: RunScanContext::from_xml(story_xml),
            paragraph_shading: ParagraphShadingContext::from_xml(story_xml),
            word_wraps: WordWrapContext::from_xml(story_xml),
            contextual_spacing: ContextualSpacingContext::from_xml(story_xml, styles_xml),
            page_breaks_before: PageBreakBeforeContext::from_xml(story_xml, styles_xml),
            // A header or footer starts no page.
            page_breaks_move_the_mark: false,
            column_breaks_move_the_mark: std::cell::Cell::new(false),
            columns_at_table: std::cell::Cell::new(None),
            paragraph_marks: ParagraphMarkContext::from_xml(story_xml),
            fields: FieldContext::for_header_footer_story(),
            default_paragraph_style_is_defined: styles.style_map.contains_key(DOC_DEFAULT_STYLE_ID),
            paragraph_property_defaults_are_declared: styles
                .paragraph_property_defaults_are_declared,
            word_compatibility_mode: styles.word_compatibility_mode,
        }
    }

    /// Crop, anchor and visibility of the next drawing of a header or footer paragraph.
    ///
    /// Those paragraphs have a converter of their own, which reads no other scan of the
    /// drawings. The other scans hold the drawings of the story's tables only.
    pub(super) fn next_story_drawing(&self) -> DrawingMetadata {
        self.picture_crops.next_drawing(true)
    }
}

#[path = "docx_context_line_numbering.rs"]
mod line_numbering;
pub(super) use line_numbering::scan_line_numbering;

#[path = "docx_context_section_alignment.rs"]
mod section_alignment;
pub(super) use section_alignment::scan_section_alignment;

#[path = "docx_context_legal_numbering.rs"]
mod legal_numbering;
pub(super) use legal_numbering::normalize_legal_numbering;
