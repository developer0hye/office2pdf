use super::*;
use crate::ir::{
    ChartSeries, ColumnLayout, GradientFill, GradientStop, HeaderFooterParagraph, ImageData,
    ListItem, ListKind, ListLevelStyle, Metadata, SmartArtNode, StyleSheet,
};
use crate::render::typst_gen::shapes::{SHADOW_BLUR_EXTENT_SIGMA, shadow_blur_sigma};
use std::collections::BTreeMap;

/// Helper to create a minimal Document with one FlowPage.
fn make_doc(pages: Vec<Page>) -> Document {
    Document {
        metadata: Metadata::default(),
        pages,
        styles: StyleSheet::default(),
    }
}

/// Helper to create a FlowPage with default A4 size and margins.
fn make_flow_page(content: Vec<Block>) -> Page {
    Page::Flow(FlowPage {
        first_header: None,
        even_pages: None,
        first_footer: None,
        size: PageSize::default(),
        margins: Margins::default(),
        content,
        header: None,
        footer: None,
        columns: None,
        line_grid_pitch: None,
        line_grid_snaps_lines: false,
        line_grid_snaps_cell_lines: false,
        page_numbering: None,
        page_borders: None,
        line_numbering: None,
        vertical_alignment: None,
    })
}

/// Helper to create a simple paragraph with one plain-text run.
fn make_paragraph(text: &str) -> Block {
    Block::Paragraph(Paragraph {
        style: ParagraphStyle::default(),
        runs: vec![Run {
            text: text.to_string(),
            style: TextStyle::default(),
            href: None,
            footnote: None,
            inline_box: None,
        }],
    })
}

/// The tracked Noto Sans CJK SC face's family, and its `hhea` ascender and
/// descender in em (1160 and -288 of 1000 units). It declares no line gap,
/// which [`noto_sans_cjk_context_with_line_gap`] rewrites.
const NOTO_SANS_CJK_SC: &str = "Noto Sans CJK SC";
const NOTO_SANS_CJK_ASCENDER_EM: f64 = 1.160;
const NOTO_SANS_CJK_DESCENDER_EM: f64 = 0.288;

/// A font context whose only caller-provided face is the tracked Noto Sans
/// CJK SC with its `hhea` line gap rewritten to `line_gap` units — the one
/// factor Batang, Gulim, Dotum and Gungsuh (152/1024) differ from Malgun
/// Gothic (0) by. Held in memory, it outranks any installed copy.
fn noto_sans_cjk_context_with_line_gap(
    line_gap: i16,
) -> crate::render::font_context::FontSearchContext {
    let base: &[u8] = include_bytes!("../../fonts/NotoSansCJKsc-GB2312.otf");
    let face: Vec<u8> = crate::test_support::make_face_with_hhea_line_gap(base.to_vec(), line_gap);
    let fonts = crate::render::pdf::load_fonts_from_bytes([face.as_slice()]);
    crate::render::font_context::resolve_font_search_context_from_fonts(&fonts)
}

/// The `(top_edge_em, bottom_edge_em)` of the first line box the generator
/// emits, or `None` when the source declares no fixed text edges.
fn emitted_line_box_em(source: &str) -> Option<(f64, f64)> {
    emitted_line_box(source, "em")
}

/// The same box for a slide's text, which states its edges in points so they
/// cannot drift with the size in force where the rule lands (issue #1115).
/// `font_size_pt` is the size the paragraph declares, which is what the box was
/// derived from.
fn emitted_slide_line_box_em(source: &str, font_size_pt: f64) -> Option<(f64, f64)> {
    let (top_pt, bottom_pt) = emitted_line_box(source, "pt")?;
    Some((top_pt / font_size_pt, bottom_pt / font_size_pt))
}

fn emitted_line_box(source: &str, unit: &str) -> Option<(f64, f64)> {
    let after_top: &str = source.split_once("top-edge: ")?.1;
    let (top, rest) = after_top.split_once(unit)?;
    let after_bottom: &str = rest.split_once("bottom-edge: -")?.1;
    let (bottom, _) = after_bottom.split_once(unit)?;
    Some((top.parse().ok()?, bottom.parse().ok()?))
}

/// Assert the generated line box spans `expected_pt` and seats the baseline
/// `hhea ascender + lineGap` below its top — a constant that does not scale
/// with the box, so every point the line gains over the font's own metric line
/// falls below the baseline (issues #508, #518). `east_asian_excess_em` is the
/// extra ascent Word adds for a line carrying East Asian text; pass 0 for a
/// Latin line. Compared numerically rather than as a formatted string so float
/// noise in the em split cannot break the assertion.
fn assert_line_advance(
    source: &str,
    family: &str,
    font_size: f64,
    expected_pt: f64,
    east_asian_excess_em: f64,
) {
    let (top, bottom) =
        emitted_line_box_em(source).unwrap_or_else(|| panic!("no line box emitted in: {source}"));
    let advance_pt: f64 = (top + bottom) * font_size;
    assert!(
        (advance_pt - expected_pt).abs() < 0.01,
        "line advance {advance_pt}pt should be {expected_pt}pt in: {source}"
    );
    let (ascender, _descender, _) =
        crate::render::pdf::font_line_metrics_em(family).expect("font metrics should resolve");
    let expected_top: f64 = ascender + east_asian_excess_em;
    assert!(
        (top - expected_top).abs() < 0.001,
        "baseline should sit {expected_top}em below the box top, not {top}em: {source}"
    );
}

/// How far below the top of a line `height_pt` high Word seats the baseline of text in
/// `family` on a line grid: the natural line stands in the middle (issue #2972).
fn ascent_on_a_grid_pt(family: &str, font_size: f64, is_east_asian: bool, height_pt: f64) -> f64 {
    let (ascender, _descender, pitch) =
        crate::render::pdf::font_line_metrics_em(family).expect("font metrics should resolve");
    let (excess, factor): (f64, f64) = if is_east_asian {
        (0.15, 1.3)
    } else {
        (0.0, 1.0)
    };
    (ascender + excess * pitch) * font_size + (height_pt - factor * pitch * font_size) / 2.0
}

fn assert_line_box(line_box: Option<(f64, f64)>, expected: (f64, f64), source: &str) {
    let (top, bottom) = line_box.unwrap_or_else(|| panic!("no line box emitted in: {source}"));
    assert!(
        (top - expected.0).abs() < 0.001 && (bottom - expected.1).abs() < 0.001,
        "the line box is {top}/{bottom}, not {expected:?}: {source}"
    );
}

#[path = "typst_gen_paragraph_tests.rs"]
mod paragraph_tests;

#[path = "typst_gen_table_codegen_tests.rs"]
mod table_codegen_tests;
use self::table_codegen_tests::make_text_cell;

#[path = "typst_gen_image_tests.rs"]
mod image_tests;

// ── FixedPage codegen tests (US-010) ────────────────────────────────

/// Helper to create a FixedPage (slide-like) with given elements.
fn make_fixed_page(width: f64, height: f64, elements: Vec<FixedElement>) -> Page {
    Page::Fixed(FixedPage {
        size: PageSize { width, height },
        elements,
        background_color: None,
        background_gradient: None,
        links: Vec::new(),
    })
}

/// Helper to create a text box FixedElement.
fn make_text_box(x: f64, y: f64, w: f64, h: f64, text: &str) -> FixedElement {
    FixedElement {
        x,
        y,
        width: w,
        height: h,
        kind: FixedElementKind::TextBox(crate::ir::TextBoxData {
            content: vec![Block::Paragraph(Paragraph {
                style: ParagraphStyle::default(),
                runs: vec![Run {
                    text: text.to_string(),
                    style: TextStyle::default(),
                    href: None,
                    footnote: None,
                    inline_box: None,
                }],
            })],
            padding: Insets::default(),
            vertical_align: crate::ir::TextBoxVerticalAlign::Top,
            fill: None,
            opacity: None,
            stroke: None,
            shape_kind: None,
            no_wrap: false,
            auto_fit: false,
            text_rotation_deg: None,
            shape_rotation_deg: None,
        }),
    }
}

/// Helper to create a shape FixedElement.
fn make_shape_element(
    x: f64,
    y: f64,
    w: f64,
    h: f64,
    kind: ShapeKind,
    fill: Option<Color>,
    stroke: Option<BorderSide>,
) -> FixedElement {
    FixedElement {
        x,
        y,
        width: w,
        height: h,
        kind: FixedElementKind::Shape(Shape {
            kind,
            fill,
            gradient_fill: None,
            pattern_fill: None,
            stroke,
            rotation_deg: None,
            opacity: None,
            stroke_opacity: None,
            shadow: None,
            top_bevel: None,
            description: Default::default(),
        }),
    }
}

fn make_fixed_text_box(
    x: f64,
    y: f64,
    w: f64,
    h: f64,
    padding: Insets,
    vertical_align: crate::ir::TextBoxVerticalAlign,
    content: Vec<Block>,
) -> FixedElement {
    FixedElement {
        x,
        y,
        width: w,
        height: h,
        kind: FixedElementKind::TextBox(crate::ir::TextBoxData {
            content,
            padding,
            vertical_align,
            fill: None,
            opacity: None,
            stroke: None,
            shape_kind: None,
            no_wrap: false,
            auto_fit: false,
            text_rotation_deg: None,
            shape_rotation_deg: None,
        }),
    }
}

/// Helper to create an image FixedElement.
fn make_fixed_image(x: f64, y: f64, w: f64, h: f64, format: ImageFormat) -> FixedElement {
    FixedElement {
        x,
        y,
        width: w,
        height: h,
        kind: FixedElementKind::Image(ImageData {
            rotation_deg: None,
            flip_h: false,
            flip_v: false,
            data: vec![0x89, 0x50, 0x4E, 0x47], // PNG header stub
            format,
            width: Some(w),
            height: Some(h),
            crop: None,
            stroke: None,
            alignment: None,
            stroke_outline: None,
            clip_shape: None,
            fill_rect: None,
            shadow: None,
            paragraph_spacing: None,
            paragraph_indent: None,
            description: Default::default(),
        }),
    }
}

#[path = "typst_gen_fixed_page_tests.rs"]
mod fixed_page_tests;

#[path = "typst_gen_fixed_page_textbox_tests.rs"]
mod fixed_page_textbox_tests;

#[cfg(not(target_arch = "wasm32"))]
#[path = "typst_gen_powerpoint_kerning_tests.rs"]
mod powerpoint_kerning_tests;

#[cfg(not(target_arch = "wasm32"))]
#[path = "typst_gen_powerpoint_point_spacing_tests.rs"]
mod powerpoint_point_spacing_tests;

// ── SheetPage codegen tests ──────────────────────────────────────────

/// Helper to create a SheetPage.
fn make_sheet_page(name: &str, width: f64, height: f64, margins: Margins, table: Table) -> Page {
    Page::Sheet(crate::ir::SheetPage {
        name: name.to_string(),
        size: PageSize { width, height },
        margins,
        table,
        header: None,
        footer: None,
        charts: vec![],
        images: Vec::new(),
        text_boxes: Vec::new(),
        shapes: Vec::new(),
        paper_map: None,
    })
}

/// Helper to create a simple Table with text cells.
fn make_simple_table(rows: Vec<Vec<&str>>) -> Table {
    Table {
        rows: rows
            .into_iter()
            .map(|cells| TableRow {
                cant_split: false,
                minimum_height: None,
                cells: cells
                    .into_iter()
                    .map(|text| TableCell {
                        content: vec![Block::Paragraph(Paragraph {
                            style: ParagraphStyle::default(),
                            runs: vec![Run {
                                text: text.to_string(),
                                style: TextStyle::default(),
                                href: None,
                                footnote: None,
                                inline_box: None,
                            }],
                        })],
                        ..TableCell::default()
                    })
                    .collect(),
                height: None,
            })
            .collect(),
        column_widths: vec![],
        ..Table::default()
    }
}

#[path = "typst_gen_table_page_tests.rs"]
mod table_page_tests;

// ----- List codegen tests -----

#[path = "typst_gen_list_tests.rs"]
mod list_tests;

#[cfg(not(target_arch = "wasm32"))]
#[path = "typst_gen_least_line_tests.rs"]
mod least_line_tests;

#[cfg(not(target_arch = "wasm32"))]
#[path = "typst_gen_line_end_hyphen_tests.rs"]
mod line_end_hyphen_tests;

#[cfg(not(target_arch = "wasm32"))]
#[path = "typst_gen_word_line_end_tests.rs"]
mod word_line_end_tests;

#[path = "typst_gen_page_misc_tests.rs"]
mod page_misc_tests;

#[cfg(not(target_arch = "wasm32"))]
#[path = "typst_gen_story_line_box_tests.rs"]
mod story_line_box_tests;

#[cfg(not(target_arch = "wasm32"))]
#[path = "typst_gen_word_tab_tests.rs"]
mod word_tab_tests;

#[cfg(not(target_arch = "wasm32"))]
#[path = "typst_gen_word_justify_tests.rs"]
mod word_justify_tests;

#[cfg(not(target_arch = "wasm32"))]
#[path = "typst_gen_word_script_tests.rs"]
mod word_script_tests;

#[cfg(not(target_arch = "wasm32"))]
#[path = "typst_gen_small_capitals_tests.rs"]
mod small_capitals_tests;

#[path = "typst_gen_visual_tests.rs"]
mod visual_tests;

#[path = "typst_gen_horizontal_rule_tests.rs"]
mod horizontal_rule_tests;

#[path = "typst_gen_diagram_visual_tests.rs"]
mod diagram_visual_tests;

#[path = "typst_gen_advanced_tests.rs"]
mod advanced_tests;

#[path = "typst_gen_text_pipeline_tests.rs"]
mod text_pipeline_tests;

#[test]
fn test_generate_run_superscript() {
    let doc = make_doc(vec![make_flow_page(vec![Block::Paragraph(Paragraph {
        style: ParagraphStyle::default(),
        runs: vec![Run {
            text: "2".to_string(),
            style: TextStyle {
                vertical_align: Some(VerticalTextAlign::Superscript),
                ..TextStyle::default()
            },
            href: None,
            footnote: None,
            inline_box: None,
        }],
    })])]);
    let result = generate_typst(&doc).unwrap().source;
    assert!(
        result.contains("#super(typographic: false, baseline: -"),
        "Superscript should use #super(...)[...]. Got: {result}"
    );
}

#[test]
fn test_generate_run_subscript() {
    let doc = make_doc(vec![make_flow_page(vec![Block::Paragraph(Paragraph {
        style: ParagraphStyle::default(),
        runs: vec![Run {
            text: "2".to_string(),
            style: TextStyle {
                vertical_align: Some(VerticalTextAlign::Subscript),
                ..TextStyle::default()
            },
            href: None,
            footnote: None,
            inline_box: None,
        }],
    })])]);
    let result = generate_typst(&doc).unwrap().source;
    assert!(
        result.contains("#sub(typographic: false, baseline: "),
        "Subscript should use #sub(...)[...]. Got: {result}"
    );
}

#[cfg(not(target_arch = "wasm32"))]
#[test]
fn test_generate_run_baseline_shift_moves_text_by_its_run_size() {
    let doc = make_doc(vec![make_flow_page(vec![Block::Paragraph(Paragraph {
        style: ParagraphStyle::default(),
        runs: vec![
            Run {
                text: "A".to_string(),
                style: TextStyle {
                    font_size: Some(10.0),
                    ..TextStyle::default()
                },
                href: None,
                footnote: None,
                inline_box: None,
            },
            Run {
                text: "1".to_string(),
                style: TextStyle {
                    font_size: Some(10.0),
                    baseline_shift: Some(BaselineShiftEm(0.3)),
                    ..TextStyle::default()
                },
                href: None,
                footnote: None,
                inline_box: None,
            },
            Run {
                text: "B".to_string(),
                style: TextStyle {
                    font_size: Some(10.0),
                    ..TextStyle::default()
                },
                href: None,
                footnote: None,
                inline_box: None,
            },
            Run {
                text: "2".to_string(),
                style: TextStyle {
                    font_size: Some(10.0),
                    baseline_shift: Some(BaselineShiftEm(-0.25)),
                    ..TextStyle::default()
                },
                href: None,
                footnote: None,
                inline_box: None,
            },
        ],
    })])]);
    let output = generate_typst(&doc).unwrap();
    let placed = crate::render::pdf::compiled_text_runs(&output.source, 0)
        .unwrap_or_else(|error| panic!("compile failed: {error}\n{}", output.source));
    let baseline = |needle: &str| -> f64 {
        placed
            .iter()
            .find(|run| run.text == needle)
            .unwrap_or_else(|| panic!("missing {needle:?} in {placed:?}"))
            .baseline_pt
    };
    let body_baseline = baseline("A");

    let second_body_baseline: f64 = baseline("B");
    let superscript_baseline: f64 = baseline("1");
    let subscript_baseline: f64 = baseline("2");
    assert!(
        (second_body_baseline - body_baseline).abs() < 0.01,
        "body baselines differ: {body_baseline} and {second_body_baseline}; {placed:?}\n{}",
        output.source
    );
    assert!(
        (body_baseline - superscript_baseline - 3.0).abs() < 0.01,
        "superscript baseline {superscript_baseline} should be 3pt above {body_baseline}; {placed:?}"
    );
    assert!(
        (subscript_baseline - body_baseline - 2.5).abs() < 0.01,
        "subscript baseline {subscript_baseline} should be 2.5pt below {body_baseline}; {placed:?}"
    );
}

#[cfg(not(target_arch = "wasm32"))]
#[test]
fn continuous_section_columns_do_not_add_typst_block_spacing() {
    let mut first_section: FlowPage = match make_flow_page(vec![make_paragraph("before")]) {
        Page::Flow(page) => page,
        _ => unreachable!(),
    };
    first_section.size = PageSize {
        width: 300.0,
        height: 300.0,
    };
    first_section.margins = Margins {
        top: 20.0,
        bottom: 20.0,
        left: 20.0,
        right: 20.0,
    };

    let mut column_section: FlowPage = match make_flow_page(vec![make_paragraph("middle")]) {
        Page::Flow(page) => page,
        _ => unreachable!(),
    };
    column_section.size = first_section.size;
    column_section.margins = first_section.margins;
    column_section.columns = Some(ColumnLayout {
        num_columns: 2,
        spacing: 20.0,
        column_widths: None,
        column_gaps: None,
        has_separator: false,
    });

    let mut final_section: FlowPage = match make_flow_page(vec![make_paragraph("after")]) {
        Page::Flow(page) => page,
        _ => unreachable!(),
    };
    final_section.size = first_section.size;
    final_section.margins = first_section.margins;

    let document: Document = make_doc(vec![
        Page::Flow(first_section),
        Page::FlowContinuous(column_section),
        Page::FlowContinuous(final_section),
    ]);
    let output: TypstOutput = generate_typst(&document).expect("Typst should generate");
    let placed = crate::render::pdf::compiled_text_runs(&output.source, 0)
        .unwrap_or_else(|error| panic!("compile failed: {error}\n{}", output.source));
    let baseline = |needle: &str| -> f64 {
        placed
            .iter()
            .find(|run| run.text == needle)
            .unwrap_or_else(|| panic!("missing {needle:?} in {placed:?}"))
            .baseline_pt
    };
    let before_baseline: f64 = baseline("before");
    let middle_baseline: f64 = baseline("middle");
    let after_baseline: f64 = baseline("after");
    assert!(
        middle_baseline - before_baseline <= 14.0,
        "continuous section start inserted {}pt before the column text; {placed:?}\n{}",
        middle_baseline - before_baseline,
        output.source
    );
    assert!(
        after_baseline - middle_baseline <= 14.0,
        "continuous section boundary inserted {}pt after the column text; {placed:?}\n{}",
        after_baseline - middle_baseline,
        output.source
    );
}

#[cfg(not(target_arch = "wasm32"))]
#[test]
fn continuous_section_start_does_not_add_typst_paragraph_spacing() {
    let mut before_paragraph: Block = make_paragraph("before");
    let Block::Paragraph(before_paragraph) = &mut before_paragraph else {
        unreachable!();
    };
    before_paragraph.style.line_spacing = Some(LineSpacing::Exact(12.0));
    let mut first_section: FlowPage =
        match make_flow_page(vec![Block::Paragraph(before_paragraph.clone())]) {
            Page::Flow(page) => page,
            _ => unreachable!(),
        };
    first_section.size = PageSize {
        width: 300.0,
        height: 300.0,
    };
    first_section.margins = Margins {
        top: 20.0,
        bottom: 20.0,
        left: 20.0,
        right: 20.0,
    };

    let mut after_paragraph: Block = make_paragraph("after");
    let Block::Paragraph(after_paragraph) = &mut after_paragraph else {
        unreachable!();
    };
    after_paragraph.style.line_spacing = Some(LineSpacing::Exact(12.0));
    let mut continuous_section: FlowPage =
        match make_flow_page(vec![Block::Paragraph(after_paragraph.clone())]) {
            Page::Flow(page) => page,
            _ => unreachable!(),
        };
    continuous_section.size = first_section.size;
    continuous_section.margins = first_section.margins;

    let document: Document = make_doc(vec![
        Page::Flow(first_section),
        Page::FlowContinuous(continuous_section),
    ]);
    let output: TypstOutput = generate_typst(&document).expect("Typst should generate");
    let placed = crate::render::pdf::compiled_text_runs(&output.source, 0)
        .unwrap_or_else(|error| panic!("compile failed: {error}\n{}", output.source));
    let baseline = |needle: &str| -> f64 {
        placed
            .iter()
            .find(|run| run.text == needle)
            .unwrap_or_else(|| panic!("missing {needle:?} in {placed:?}"))
            .baseline_pt
    };
    let before_baseline: f64 = baseline("before");
    let after_baseline: f64 = baseline("after");
    assert!(
        after_baseline - before_baseline <= 14.0,
        "continuous section start inserted {}pt before the next paragraph; {placed:?}\n{}",
        after_baseline - before_baseline,
        output.source
    );
}

/// A continuous break leaves the next section on the same page, so it is no
/// page top: Word keeps the first paragraph's stated `w:before` there. Its
/// export of docxide-pdf's `cont-first-first-fits` advances 24pt before plus
/// a 16pt exact line, where the gap used to be dropped (issue #2161).
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn continuous_section_start_keeps_a_stated_space_before() {
    let advance = |space_before: Option<f64>| -> f64 {
        let exact_line = |text: &str, space_before: Option<f64>| -> Block {
            let mut block: Block = make_paragraph(text);
            let Block::Paragraph(paragraph) = &mut block else {
                unreachable!();
            };
            paragraph.style.line_spacing = Some(LineSpacing::Exact(16.0));
            paragraph.style.space_before = space_before;
            block
        };
        let section = |content: Vec<Block>| -> FlowPage {
            let Page::Flow(mut page) = make_flow_page(content) else {
                unreachable!();
            };
            page.size = PageSize {
                width: 300.0,
                height: 300.0,
            };
            page.margins = Margins {
                top: 20.0,
                bottom: 20.0,
                left: 20.0,
                right: 20.0,
            };
            page
        };
        let document: Document = make_doc(vec![
            Page::Flow(section(vec![exact_line("before", None)])),
            Page::FlowContinuous(section(vec![exact_line("after", space_before)])),
        ]);
        let output: TypstOutput = generate_typst(&document).expect("Typst should generate");
        let placed = crate::render::pdf::compiled_text_runs(&output.source, 0)
            .unwrap_or_else(|error| panic!("compile failed: {error}\n{}", output.source));
        let baseline = |needle: &str| -> f64 {
            placed
                .iter()
                .find(|run| run.text == needle)
                .unwrap_or_else(|| panic!("missing {needle:?} in {placed:?}"))
                .baseline_pt
        };
        baseline("after") - baseline("before")
    };

    let unspaced: f64 = advance(None);
    for space_before in [24.0, 12.0] {
        let spaced: f64 = advance(Some(space_before));
        assert!(
            (spaced - unspaced - space_before).abs() < 0.01,
            "a {space_before}pt w:before at a continuous section start must move the \
             paragraph down {space_before}pt, moved {}pt",
            spaced - unspaced
        );
    }
}

/// A continuous section's first paragraph that no longer fits on the page
/// opens the next one with its stated `w:before` still above it. Word's
/// export of docxide-pdf's `cont-first-text-overflow` sets that page's
/// "Continued text" its 24pt before below the first baseline, where Typst
/// drops a block's gap at a page top (issue #2255). Sixteen exact 16pt lines
/// leave 4pt of the 260pt text column, so every variant opens page two.
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn continuous_section_start_keeps_its_space_before_at_the_next_page_top() {
    let opening_baseline = |space_before: Option<f64>, indent_left: Option<f64>| -> f64 {
        let exact_line = |text: &str| -> Paragraph {
            let Block::Paragraph(mut paragraph) = make_paragraph(text) else {
                unreachable!();
            };
            // A declared face gives the line the same metrics on hosts without
            // Word's fonts.
            paragraph.runs[0].style.font_family = Some("Times New Roman".to_string());
            paragraph.runs[0].style.font_size = Some(14.0);
            paragraph.style.line_spacing = Some(LineSpacing::Exact(16.0));
            paragraph.style.space_after = Some(0.0);
            paragraph
        };
        let section = |content: Vec<Block>| -> FlowPage {
            let Page::Flow(mut page) = make_flow_page(content) else {
                unreachable!();
            };
            page.size = PageSize {
                width: 300.0,
                height: 300.0,
            };
            page.margins = Margins {
                top: 20.0,
                bottom: 20.0,
                left: 20.0,
                right: 20.0,
            };
            page
        };
        let fillers: Vec<Block> = (1..=16)
            .map(|line| Block::Paragraph(exact_line(&format!("Line {line}"))))
            .collect();
        let mut opening: Paragraph = exact_line("Continued");
        opening.style.space_before = space_before;
        opening.style.indent_left = indent_left;
        let document: Document = make_doc(vec![
            Page::Flow(section(fillers)),
            Page::FlowContinuous(section(vec![Block::Paragraph(opening)])),
        ]);
        let output: TypstOutput = generate_typst(&document).expect("Typst should generate");
        let placed = crate::render::pdf::compiled_text_runs(&output.source, 1)
            .unwrap_or_else(|error| panic!("compile failed: {error}\n{}", output.source));
        placed
            .iter()
            .find(|run| run.text == "Continued")
            .unwrap_or_else(|| panic!("page two should open with the section: {placed:?}"))
            .baseline_pt
    };

    for indent_left in [None, Some(18.0)] {
        let unspaced: f64 = opening_baseline(None, indent_left);
        for space_before in [24.0, 12.0] {
            let spaced: f64 = opening_baseline(Some(space_before), indent_left);
            assert!(
                (spaced - unspaced - space_before).abs() < 0.01,
                "a {space_before}pt w:before (indent {indent_left:?}) must stay above the \
                 section's first line at the next page top, moved it {}pt",
                spaced - unspaced
            );
        }
    }
}

#[cfg(not(target_arch = "wasm32"))]
#[test]
fn continuous_section_columns_start_without_typst_block_spacing() {
    let mut before: Paragraph = match make_paragraph("before") {
        Block::Paragraph(paragraph) => paragraph,
        _ => unreachable!(),
    };
    before.style.line_spacing = Some(LineSpacing::Exact(12.0));
    let mut first_section: FlowPage = match make_flow_page(vec![Block::Paragraph(before)]) {
        Page::Flow(page) => page,
        _ => unreachable!(),
    };
    first_section.size = PageSize {
        width: 300.0,
        height: 300.0,
    };
    first_section.margins = Margins {
        top: 20.0,
        bottom: 20.0,
        left: 20.0,
        right: 20.0,
    };

    let mut middle: Paragraph = match make_paragraph("middle") {
        Block::Paragraph(paragraph) => paragraph,
        _ => unreachable!(),
    };
    middle.style.line_spacing = Some(LineSpacing::Exact(12.0));
    let mut column_section: FlowPage =
        match make_flow_page(vec![Block::Paragraph(middle), Block::PageBreak]) {
            Page::Flow(page) => page,
            _ => unreachable!(),
        };
    column_section.size = first_section.size;
    column_section.margins = first_section.margins;
    column_section.columns = Some(ColumnLayout {
        num_columns: 2,
        spacing: 20.0,
        column_widths: None,
        column_gaps: None,
        has_separator: false,
    });

    let document: Document = make_doc(vec![
        Page::Flow(first_section),
        Page::FlowContinuous(column_section),
    ]);
    let output: TypstOutput = generate_typst(&document).expect("Typst should generate");
    let placed = crate::render::pdf::compiled_text_runs(&output.source, 0)
        .unwrap_or_else(|error| panic!("compile failed: {error}\n{}", output.source));
    let baseline = |needle: &str| -> f64 {
        placed
            .iter()
            .find(|run| run.text == needle)
            .unwrap_or_else(|| panic!("missing {needle:?} in {placed:?}"))
            .baseline_pt
    };
    let before_baseline: f64 = baseline("before");
    let middle_baseline: f64 = baseline("middle");
    assert!(
        middle_baseline - before_baseline <= 14.0,
        "continuous column section start inserted {}pt before its first paragraph; {placed:?}\n{}",
        middle_baseline - before_baseline,
        output.source
    );
}

#[cfg(not(target_arch = "wasm32"))]
#[test]
fn continuous_section_balancing_keeps_paragraphs_in_one_column() {
    let mut before: Paragraph = match make_paragraph("before") {
        Block::Paragraph(paragraph) => paragraph,
        _ => unreachable!(),
    };
    before.style.line_spacing = Some(LineSpacing::Exact(12.0));
    let mut first_section: FlowPage = match make_flow_page(vec![Block::Paragraph(before)]) {
        Page::Flow(page) => page,
        _ => unreachable!(),
    };
    first_section.size = PageSize {
        width: 300.0,
        height: 600.0,
    };
    first_section.margins = Margins {
        top: 20.0,
        bottom: 20.0,
        left: 20.0,
        right: 20.0,
    };

    let mut long_paragraph: Paragraph = match make_paragraph(
        "FIRSTSTART one two three four five six seven eight nine ten eleven twelve thirteen fourteen fifteen sixteen seventeen eighteen nineteen twenty twenty-one twenty-two twenty-three twenty-four twenty-five twenty-six twenty-seven twenty-eight twenty-nine thirty thirty-one thirty-two thirty-three thirty-four thirty-five thirty-six thirty-seven thirty-eight thirty-nine forty forty-one forty-two forty-three forty-four forty-five forty-six forty-seven forty-eight forty-nine fifty FIRSTEND",
    ) {
        Block::Paragraph(paragraph) => paragraph,
        _ => unreachable!(),
    };
    long_paragraph.style.line_spacing = Some(LineSpacing::Exact(12.0));
    let mut short_paragraph: Paragraph = match make_paragraph("SECONDEND") {
        Block::Paragraph(paragraph) => paragraph,
        _ => unreachable!(),
    };
    short_paragraph.style.line_spacing = Some(LineSpacing::Exact(12.0));
    let mut column_section: FlowPage = match make_flow_page(vec![
        Block::Paragraph(long_paragraph),
        Block::Paragraph(short_paragraph),
    ]) {
        Page::Flow(page) => page,
        _ => unreachable!(),
    };
    column_section.size = first_section.size;
    column_section.margins = first_section.margins;
    column_section.columns = Some(ColumnLayout {
        num_columns: 2,
        spacing: 20.0,
        column_widths: None,
        column_gaps: None,
        has_separator: false,
    });

    let mut final_section: FlowPage = match make_flow_page(vec![make_paragraph("after")]) {
        Page::Flow(page) => page,
        _ => unreachable!(),
    };
    final_section.size = first_section.size;
    final_section.margins = first_section.margins;

    let document: Document = make_doc(vec![
        Page::Flow(first_section),
        Page::FlowContinuous(column_section),
        Page::FlowContinuous(final_section),
    ]);
    let output: TypstOutput = generate_typst(&document).expect("Typst should generate");
    let placed = crate::render::pdf::compiled_text_runs(&output.source, 0)
        .unwrap_or_else(|error| panic!("compile failed: {error}\n{}", output.source));
    let x = |needle: &str| -> f64 {
        placed
            .iter()
            .find(|run| run.text.contains(needle))
            .unwrap_or_else(|| panic!("missing {needle:?} in {placed:?}\n{}", output.source))
            .left_pt
    };
    assert_eq!(
        x("FIRSTSTART"),
        x("FIRSTEND"),
        "one paragraph must remain in a single column; {placed:?}\n{}",
        output.source
    );
    assert!(
        x("SECONDEND") > x("FIRSTEND"),
        "the following paragraph should start in the next column; {placed:?}\n{}",
        output.source
    );
}

#[cfg(not(target_arch = "wasm32"))]
#[test]
fn continuous_section_uses_its_horizontal_margins_on_the_current_page() {
    let mut before: FlowPage = match make_flow_page(vec![make_paragraph("before")]) {
        Page::Flow(page) => page,
        _ => unreachable!(),
    };
    before.size = PageSize {
        width: 300.0,
        height: 600.0,
    };
    before.margins = Margins {
        top: 20.0,
        bottom: 20.0,
        left: 30.0,
        right: 30.0,
    };

    let mut first_column: Paragraph = match make_paragraph(
        "CONTINUOUSSTART one two three four five six seven eight nine ten eleven twelve thirteen fourteen fifteen sixteen seventeen eighteen nineteen twenty twenty-one twenty-two twenty-three twenty-four twenty-five twenty-six twenty-seven twenty-eight twenty-nine thirty thirty-one thirty-two thirty-three thirty-four thirty-five thirty-six thirty-seven thirty-eight thirty-nine forty forty-one forty-two forty-three forty-four forty-five forty-six forty-seven forty-eight forty-nine fifty CONTINUOUSEND",
    ) {
        Block::Paragraph(paragraph) => paragraph,
        _ => unreachable!(),
    };
    first_column.style.line_spacing = Some(LineSpacing::Exact(12.0));
    let mut second_column: Paragraph = match make_paragraph("RIGHTCOLUMNMARK") {
        Block::Paragraph(paragraph) => paragraph,
        _ => unreachable!(),
    };
    second_column.style.line_spacing = Some(LineSpacing::Exact(12.0));

    let mut continuous: FlowPage = match make_flow_page(vec![
        Block::Paragraph(first_column),
        Block::Paragraph(second_column),
    ]) {
        Page::Flow(page) => page,
        _ => unreachable!(),
    };
    continuous.size = before.size;
    continuous.margins = Margins {
        top: 20.0,
        bottom: 20.0,
        left: 20.0,
        right: 20.0,
    };
    continuous.columns = Some(ColumnLayout {
        num_columns: 2,
        spacing: 20.0,
        column_widths: None,
        column_gaps: None,
        has_separator: false,
    });

    let mut final_section: FlowPage = match make_flow_page(vec![make_paragraph("after")]) {
        Page::Flow(page) => page,
        _ => unreachable!(),
    };
    final_section.size = before.size;
    final_section.margins = continuous.margins;

    let document: Document = make_doc(vec![
        Page::Flow(before),
        Page::FlowContinuous(continuous),
        Page::FlowContinuous(final_section),
    ]);
    let output: TypstOutput = generate_typst(&document).expect("Typst should generate");
    let placed = crate::render::pdf::compiled_text_runs(&output.source, 0)
        .unwrap_or_else(|error| panic!("compile failed: {error}\n{}", output.source));
    let left_x: f64 = placed
        .iter()
        .find(|run| run.text.contains("CONTINUOUSSTART"))
        .expect("continuous section's first column text should render")
        .left_pt;
    let right_x: f64 = placed
        .iter()
        .find(|run| run.text.contains("RIGHTCOLUMNMARK"))
        .expect("continuous section's second column text should render")
        .left_pt;

    assert_eq!(
        left_x, 20.0,
        "the continuous section must begin at its own left margin; {placed:?}\n{}",
        output.source
    );
    assert_eq!(
        right_x, 160.0,
        "the second column should use the new content width"
    );
}

#[cfg(not(target_arch = "wasm32"))]
#[test]
fn continuous_section_paginates_after_a_one_twip_margin_change() {
    use crate::parser::{Parser, docx::DocxParser};
    use crate::render::pdf::{compile_page_count_with_fonts, compiled_text_runs};

    let bytes =
        include_bytes!("../../../../tests/fixtures/docx/issue-3183-continuous-section.docx");
    let (document, _) = DocxParser.parse(bytes, &ConvertOptions::default()).unwrap();
    let output = generate_typst(&document).unwrap();
    let pages = compile_page_count_with_fonts(&output.source, &output.images, &[], &[]).unwrap();
    assert_eq!(pages, 2);

    // The heading and fifteen numbered lines fill two eight-line pages.
    // Extracting the PDF text alone would also find overprinted labels.
    let mut labels = Vec::new();
    for index in 0..2 {
        let runs = compiled_text_runs(&output.source, index).unwrap();
        let mut baselines = Vec::new();
        for run in &runs {
            if let Some(number) = run
                .text
                .split_whitespace()
                .next()
                .and_then(|s| s.parse::<u8>().ok())
            {
                labels.push(number);
                baselines.push(run.baseline_pt);
            } else if run.text.starts_with("Market") {
                baselines.push(run.baseline_pt);
            }
        }
        assert_eq!(baselines.len(), 8, "page {}, {baselines:?}", index + 1);
        assert!(baselines[0] >= 18.0 && baselines[7] <= 172.0 - 18.0);
        for pair in baselines.windows(2) {
            assert!((pair[1] - pair[0] - 16.0).abs() < 0.01, "{baselines:?}");
        }
    }
    assert_eq!(labels, (1..=15).collect::<Vec<_>>());
}

#[cfg(not(target_arch = "wasm32"))]
#[test]
fn wider_continuous_section_keeps_the_inventory_on_the_open_sheet() {
    use crate::parser::{Parser, docx::DocxParser};
    use crate::render::pdf::compiled_text_runs;

    let bytes =
        include_bytes!("../../../../tests/fixtures/docx/issue-3226-continuous-sheet-width.docx");
    let (document, _) = DocxParser.parse(bytes, &ConvertOptions::default()).unwrap();
    let output = generate_typst(&document).unwrap();
    let runs = compiled_text_runs(&output.source, 0).unwrap();
    let label = runs.iter().find(|run| run.text.contains("pears")).unwrap();
    // The PDF can contain the text operator even when all its ink is off-page.
    assert!(
        (label.ink_end_pt - (432.0 - 24.0)).abs() < 0.01,
        "{label:?}"
    );
}

#[cfg(not(target_arch = "wasm32"))]
#[test]
fn wider_continuous_section_uses_its_full_width_only_after_a_page_break() {
    use crate::render::pdf::compiled_text_runs;

    let Page::Flow(mut first) = make_flow_page(vec![make_paragraph("Inventory")]) else {
        unreachable!()
    };
    first.size.width = 318.0;
    first.margins.left = 30.0;
    first.margins.right = 30.0;
    let mut section = first.clone();
    section.size.width = 462.0;
    section.margins.left = 20.0;
    section.margins.right = 35.0;
    let right = |text| {
        let Block::Paragraph(mut p) = make_paragraph(text) else {
            unreachable!()
        };
        p.style.alignment = Some(Alignment::Right);
        Block::Paragraph(p)
    };
    section.content = vec![right("Pears"), Block::PageBreak, right("Apples")];
    for columns in [1, 2] {
        section.columns = (columns == 2).then_some(ColumnLayout {
            num_columns: 2,
            spacing: 16.0,
            column_widths: None,
            column_gaps: None,
            has_separator: false,
        });
        let doc = make_doc(vec![
            Page::Flow(first.clone()),
            Page::FlowContinuous(section.clone()),
        ]);
        let output = generate_typst(&doc).unwrap();
        for (index, name, width) in [(0, "Pears", 318.0), (1, "Apples", 462.0)] {
            let runs = compiled_text_runs(&output.source, index).unwrap();
            let label = runs.iter().find(|run| run.text == name).unwrap();
            let expected = if columns == 1 {
                width - 35.0
            } else {
                20.0 + (width - 20.0 - 35.0 - 16.0) / 2.0
            };
            assert!((label.ink_end_pt - expected).abs() < 0.01, "{label:?}");
        }
    }
}

#[cfg(not(target_arch = "wasm32"))]
#[test]
fn continuous_section_keeps_both_edges_on_automatic_page_breaks() {
    use crate::render::pdf::{compile_page_count_with_fonts, compiled_text_runs};

    let Page::Flow(mut first) = make_flow_page(vec![make_paragraph("Inventory")]) else {
        unreachable!()
    };
    first.size = PageSize {
        width: 300.0,
        height: 180.0,
    };
    first.margins = Margins {
        top: 20.0,
        bottom: 20.0,
        left: 30.0,
        right: 30.0,
    };
    for (width, left, right) in [
        (300.0, 15.0, 20.0),
        (300.0, 48.0, 42.0),
        (280.0, 45.0, 15.0),
    ] {
        let mut section = first.clone();
        section.size.width = width;
        section.margins.left = left;
        section.margins.right = right;
        section.content = (0..26)
            .map(|i| {
                let Block::Paragraph(mut p) =
                    make_paragraph(if i % 2 == 0 { "Item" } else { "Price" })
                else {
                    unreachable!()
                };
                p.style.line_spacing = Some(LineSpacing::Exact(16.0));
                p.style.alignment = Some(if i % 2 == 0 {
                    Alignment::Left
                } else {
                    Alignment::Right
                });
                Block::Paragraph(p)
            })
            .collect();
        let doc = make_doc(vec![
            Page::Flow(first.clone()),
            Page::FlowContinuous(section),
        ]);
        let output = generate_typst(&doc).unwrap();
        let pages =
            compile_page_count_with_fonts(&output.source, &output.images, &[], &[]).unwrap();
        assert!(pages >= 3, "expected automatic breaks, got {pages} pages");
        let mut lines = 0;
        for index in 0..pages {
            let runs = compiled_text_runs(&output.source, index as usize).unwrap();
            let previous = lines;
            for run in runs.iter().filter(|run| run.text != "Inventory") {
                assert!((20.0..=160.0).contains(&run.baseline_pt), "{run:?}");
                if lines % 2 == 0 {
                    assert_eq!(run.text, "Item");
                    assert!((run.left_pt - left).abs() < 0.01, "{run:?}");
                } else {
                    assert_eq!(run.text, "Price");
                    assert!((run.ink_end_pt - (width - right)).abs() < 0.01, "{run:?}");
                }
                lines += 1;
            }
            assert!(
                lines > previous,
                "section must use available space on page {}",
                index + 1
            );
        }
        assert_eq!(lines, 26);
    }
}

#[cfg(not(target_arch = "wasm32"))]
#[test]
fn continuous_section_updates_margins_after_an_explicit_page_break() {
    let mut first_section: FlowPage = match make_flow_page(vec![make_paragraph("before")]) {
        Page::Flow(page) => page,
        _ => unreachable!(),
    };
    first_section.size = PageSize {
        width: 300.0,
        height: 400.0,
    };
    first_section.margins = Margins {
        top: 20.0,
        bottom: 20.0,
        left: 30.0,
        right: 30.0,
    };

    let mut continuous_section: FlowPage = match make_flow_page(vec![
        make_paragraph("same-page"),
        Block::PageBreak,
        make_paragraph("new-page-margin"),
    ]) {
        Page::Flow(page) => page,
        _ => unreachable!(),
    };
    continuous_section.size = first_section.size;
    continuous_section.margins = Margins {
        top: 20.0,
        bottom: 20.0,
        left: 20.0,
        right: 20.0,
    };

    let document: Document = make_doc(vec![
        Page::Flow(first_section),
        Page::FlowContinuous(continuous_section),
    ]);
    let output: TypstOutput = generate_typst(&document).expect("Typst should generate");
    let page_count: u32 =
        crate::render::pdf::compile_page_count_with_fonts(&output.source, &output.images, &[], &[])
            .expect("Typst should compile");
    let next_page_runs = crate::render::pdf::compiled_text_runs(&output.source, 1)
        .unwrap_or_else(|error| panic!("second page should compile: {error}\n{}", output.source));
    let next_page_x: f64 = next_page_runs
        .iter()
        .find(|run| run.text.contains("new-page-margin"))
        .expect("the continuous section should continue after the page break")
        .left_pt;

    assert_eq!(
        page_count, 2,
        "the section break itself must not add a page"
    );
    assert_eq!(
        next_page_x, 20.0,
        "the section's page setup must apply after its explicit page break"
    );
}

#[test]
fn test_generate_run_small_caps() {
    let doc = make_doc(vec![make_flow_page(vec![Block::Paragraph(Paragraph {
        style: ParagraphStyle::default(),
        runs: vec![Run {
            text: "Hello".to_string(),
            style: TextStyle {
                small_caps: Some(true),
                ..TextStyle::default()
            },
            href: None,
            footnote: None,
            inline_box: None,
        }],
    })])]);
    let result = generate_typst(&doc).unwrap().source;
    assert!(
        result.contains("#[H]#text(size: 0.8181818181818182em)[#upper[ello]]"),
        "Small caps should be capitals in two sizes. Got: {result}"
    );
}

#[test]
fn test_generate_run_all_caps() {
    let doc = make_doc(vec![make_flow_page(vec![Block::Paragraph(Paragraph {
        style: ParagraphStyle::default(),
        runs: vec![Run {
            text: "Hello World".to_string(),
            style: TextStyle {
                all_caps: Some(true),
                ..TextStyle::default()
            },
            href: None,
            footnote: None,
            inline_box: None,
        }],
    })])]);
    let result = generate_typst(&doc).unwrap().source;
    assert!(
        result.contains("HELLO WORLD"),
        "All caps should uppercase the text. Got: {result}"
    );
}

#[test]
fn test_generate_run_superscript_with_bold() {
    let doc = make_doc(vec![make_flow_page(vec![Block::Paragraph(Paragraph {
        style: ParagraphStyle::default(),
        runs: vec![Run {
            text: "n".to_string(),
            style: TextStyle {
                vertical_align: Some(VerticalTextAlign::Superscript),
                bold: Some(true),
                ..TextStyle::default()
            },
            href: None,
            footnote: None,
            inline_box: None,
        }],
    })])]);
    let result = generate_typst(&doc).unwrap().source;
    assert!(
        result.contains("#super(") && result.contains("weight: \"bold\""),
        "Superscript with bold should combine both. Got: {result}"
    );
}

#[test]
fn test_generate_run_highlight_yellow() {
    let doc = make_doc(vec![make_flow_page(vec![Block::Paragraph(Paragraph {
        style: ParagraphStyle::default(),
        runs: vec![Run {
            text: "Important".to_string(),
            style: TextStyle {
                highlight: Some(Color::new(255, 255, 0)),
                ..TextStyle::default()
            },
            href: None,
            footnote: None,
            inline_box: None,
        }],
    })])]);
    let result = generate_typst(&doc).unwrap().source;
    assert!(
        result.contains("#highlight(fill: rgb(255, 255, 0))[Important]"),
        "Highlight should use #highlight(fill: ...). Got: {result}"
    );
}

/// A run whose fill declares an opacity reaches the page with its alpha
/// channel, so it composites against the backdrop instead of printing as solid
/// ink (issue #1121).
#[test]
fn test_generate_run_fill_alpha() {
    let source = generated_source_for_run_style(TextStyle {
        color: Some(Color::new(0, 0, 0)),
        color_alpha: Some(0.5),
        ..TextStyle::default()
    });
    assert!(
        source.contains("fill: rgb(0, 0, 0, 128)"),
        "A half-opacity run should emit a 4-argument rgb. Got: {source}"
    );
}

/// Triangulation for [`test_generate_run_fill_alpha`]: a different opacity on a
/// different colour scales the alpha channel with it.
#[test]
fn test_generate_run_fill_alpha_quarter() {
    let source = generated_source_for_run_style(TextStyle {
        color: Some(Color::new(255, 0, 0)),
        color_alpha: Some(0.25),
        ..TextStyle::default()
    });
    assert!(
        source.contains("fill: rgb(255, 0, 0, 64)"),
        "A quarter-opacity run should emit a 4-argument rgb. Got: {source}"
    );
}

/// A run that states no opacity keeps the 3-argument form, so no existing
/// output gains a redundant alpha channel.
#[test]
fn test_generate_run_without_fill_alpha_stays_opaque() {
    let source = generated_source_for_run_style(TextStyle {
        color: Some(Color::new(0, 0, 0)),
        color_alpha: None,
        ..TextStyle::default()
    });
    assert!(
        source.contains("fill: rgb(0, 0, 0)"),
        "An opaque run should emit a 3-argument rgb. Got: {source}"
    );
}

/// The Typst source for a one-run paragraph carrying `style`.
fn generated_source_for_run_style(style: TextStyle) -> String {
    let doc = make_doc(vec![make_flow_page(vec![Block::Paragraph(Paragraph {
        style: ParagraphStyle::default(),
        runs: vec![Run {
            text: "Sensitivity: Internal".to_string(),
            style,
            href: None,
            footnote: None,
            inline_box: None,
        }],
    })])]);
    generate_typst(&doc).unwrap().source
}

#[test]
fn test_table_cell_vertical_align_center() {
    let table = Table {
        rows: vec![TableRow {
            cant_split: false,
            minimum_height: None,
            cells: vec![TableCell {
                content: vec![Block::Paragraph(Paragraph {
                    style: ParagraphStyle::default(),
                    runs: vec![Run {
                        text: "Centered".to_string(),
                        style: TextStyle::default(),
                        href: None,
                        footnote: None,
                        inline_box: None,
                    }],
                })],
                vertical_align: Some(CellVerticalAlign::Center),
                ..TableCell::default()
            }],
            height: None,
        }],
        column_widths: vec![100.0],
        ..Table::default()
    };
    let doc = make_doc(vec![make_flow_page(vec![Block::Table(table)])]);
    let result = generate_typst(&doc).unwrap().source;
    assert!(
        result.contains("align: horizon"),
        "Center vertical alignment should emit 'align: horizon'. Got: {result}"
    );
}

#[test]
fn test_generate_run_highlight_with_bold() {
    let doc = make_doc(vec![make_flow_page(vec![Block::Paragraph(Paragraph {
        style: ParagraphStyle::default(),
        runs: vec![Run {
            text: "Bold Highlight".to_string(),
            style: TextStyle {
                highlight: Some(Color::new(0, 255, 0)),
                bold: Some(true),
                ..TextStyle::default()
            },
            href: None,
            footnote: None,
            inline_box: None,
        }],
    })])]);
    let result = generate_typst(&doc).unwrap().source;
    assert!(
        result.contains("#highlight(fill: rgb(0, 255, 0))["),
        "Should have highlight wrapper. Got: {result}"
    );
    assert!(
        result.contains("weight: \"bold\""),
        "Should have bold text. Got: {result}"
    );
}

#[test]
fn test_table_cell_vertical_align_bottom() {
    let table = Table {
        rows: vec![TableRow {
            cant_split: false,
            minimum_height: None,
            cells: vec![TableCell {
                content: vec![Block::Paragraph(Paragraph {
                    style: ParagraphStyle::default(),
                    runs: vec![Run {
                        text: "Bottom".to_string(),
                        style: TextStyle::default(),
                        href: None,
                        footnote: None,
                        inline_box: None,
                    }],
                })],
                vertical_align: Some(CellVerticalAlign::Bottom),
                ..TableCell::default()
            }],
            height: None,
        }],
        column_widths: vec![100.0],
        ..Table::default()
    };
    let doc = make_doc(vec![make_flow_page(vec![Block::Table(table)])]);
    let result = generate_typst(&doc).unwrap().source;
    assert!(
        result.contains("align: bottom"),
        "Bottom vertical alignment should emit 'align: bottom'. Got: {result}"
    );
}

// ── generate_blocks helper tests ─────────────────────────────────────

#[test]
fn test_generate_blocks_empty_slice_produces_no_output() {
    let blocks: Vec<Block> = vec![];
    let mut out = String::new();
    let mut ctx = GenCtx::new();
    generate_blocks(&mut out, &blocks, &mut ctx).unwrap();
    assert!(
        out.is_empty(),
        "Empty block slice should produce no output. Got: {out:?}"
    );
}

#[test]
fn test_generate_blocks_single_block_no_leading_newline() {
    let blocks: Vec<Block> = vec![make_paragraph("Hello")];
    let mut out = String::new();
    let mut ctx = GenCtx::new();
    generate_blocks(&mut out, &blocks, &mut ctx).unwrap();
    assert!(
        !out.starts_with('\n'),
        "Single block should not start with newline. Got: {out:?}"
    );
    assert!(
        out.contains("Hello"),
        "Output should contain block text. Got: {out:?}"
    );
}

#[test]
fn test_generate_blocks_multiple_blocks_separated_by_newline() {
    let blocks: Vec<Block> = vec![make_paragraph("First"), make_paragraph("Second")];
    let mut out = String::new();
    let mut ctx = GenCtx::new();
    generate_blocks(&mut out, &blocks, &mut ctx).unwrap();
    // The output should contain both paragraphs separated by a newline
    let first_pos: usize = out.find("First").expect("Should contain 'First'");
    let second_pos: usize = out.find("Second").expect("Should contain 'Second'");
    assert!(
        first_pos < second_pos,
        "First should appear before Second. Got: {out:?}"
    );
    // There should be a newline between the two blocks
    let between: &str = &out[first_pos..second_pos];
    assert!(
        between.contains('\n'),
        "Blocks should be separated by newline. Got between: {between:?}"
    );
}

#[test]
fn test_generate_blocks_three_blocks_have_two_separators() {
    let blocks: Vec<Block> = vec![
        make_paragraph("A"),
        make_paragraph("B"),
        make_paragraph("C"),
    ];
    let mut out = String::new();
    let mut ctx = GenCtx::new();
    generate_blocks(&mut out, &blocks, &mut ctx).unwrap();
    assert!(out.contains("A"), "Should contain A. Got: {out:?}");
    assert!(out.contains("B"), "Should contain B. Got: {out:?}");
    assert!(out.contains("C"), "Should contain C. Got: {out:?}");
    // Verify ordering
    let pos_a: usize = out.find("A").expect("A");
    let pos_b: usize = out.find("B").expect("B");
    let pos_c: usize = out.find("C").expect("C");
    assert!(pos_a < pos_b && pos_b < pos_c, "Order should be A < B < C");
}

// ── Font weight inference with fallback tests ────────────────────────

#[test]
fn test_inferred_weight_not_emitted_when_font_unavailable() {
    use crate::render::font_context::FontSearchContext;
    // When "Pretendard ExtraBold" is not available (no font context has it),
    // `weight: "extrabold"` should NOT appear — it blocks fallback fonts.
    let context = FontSearchContext::for_test(Vec::new(), &["Arial"], &[], &[]);
    let doc = make_doc(vec![make_flow_page(vec![Block::Paragraph(Paragraph {
        style: ParagraphStyle::default(),
        runs: vec![Run {
            text: "Title".to_string(),
            style: TextStyle {
                font_family: Some("Pretendard ExtraBold".to_string()),
                ..TextStyle::default()
            },
            href: None,
            footnote: None,
            inline_box: None,
        }],
    })])]);
    let result = generate_typst_with_options_and_font_context(
        &doc,
        &ConvertOptions::default(),
        Some(&context),
    )
    .unwrap()
    .source;
    assert!(
        !result.contains("weight: \"extrabold\""),
        "Should NOT emit extrabold weight when font is unavailable. Got: {result}"
    );
}

#[test]
fn test_inferred_weight_emitted_when_font_available_via_alias() {
    use crate::render::font_context::FontSearchContext;
    // When "Pretendard" family is available, "Pretendard ExtraBold" should
    // emit weight: "extrabold" so Typst picks the correct variant.
    let context = FontSearchContext::for_test(Vec::new(), &["Pretendard"], &[], &[]);
    let doc = make_doc(vec![make_flow_page(vec![Block::Paragraph(Paragraph {
        style: ParagraphStyle::default(),
        runs: vec![Run {
            text: "Title".to_string(),
            style: TextStyle {
                font_family: Some("Pretendard ExtraBold".to_string()),
                ..TextStyle::default()
            },
            href: None,
            footnote: None,
            inline_box: None,
        }],
    })])]);
    let result = generate_typst_with_options_and_font_context(
        &doc,
        &ConvertOptions::default(),
        Some(&context),
    )
    .unwrap()
    .source;
    assert!(
        result.contains("weight: \"extrabold\""),
        "Should emit extrabold weight when font is available. Got: {result}"
    );
}

#[test]
fn test_explicit_bold_still_emitted_when_font_unavailable() {
    use crate::render::font_context::FontSearchContext;
    // Explicit bold from PPTX attributes should still be emitted even when
    // the font is unavailable — bold (weight 700) exists in most fonts.
    let context = FontSearchContext::for_test(Vec::new(), &["Arial"], &[], &[]);
    let doc = make_doc(vec![make_flow_page(vec![Block::Paragraph(Paragraph {
        style: ParagraphStyle::default(),
        runs: vec![Run {
            text: "Bold text".to_string(),
            style: TextStyle {
                font_family: Some("Pretendard ExtraBold".to_string()),
                bold: Some(true),
                ..TextStyle::default()
            },
            href: None,
            footnote: None,
            inline_box: None,
        }],
    })])]);
    let result = generate_typst_with_options_and_font_context(
        &doc,
        &ConvertOptions::default(),
        Some(&context),
    )
    .unwrap()
    .source;
    assert!(
        result.contains("weight: \"bold\""),
        "Explicit bold should still be emitted. Got: {result}"
    );
    assert!(
        !result.contains("weight: \"extrabold\""),
        "Should use bold, not extrabold (from unavailable font name). Got: {result}"
    );
}

// ── Continuous shadow blur (issues #390, #662, #784, #1309) ──────────
//
// PowerPoint renders `blurRad` as a Gaussian alpha ramp centred on the
// shadow silhouette with a std-dev of blurRad/3 (probe-fitted from native
// exports at blur 1-18.9pt, issue #784). The generated SVG follows that
// continuous filter to 2.6 sigma, where the two-sided tail is about 0.9%.

fn shadow_with(blur_radius: f64, opacity: f64) -> Shadow {
    Shadow {
        blur_radius,
        distance: 3.0,
        direction: 90.0,
        color: Color { r: 0, g: 0, b: 0 },
        opacity,
    }
}

#[test]
fn test_zero_blur_shadow_keeps_its_declared_alpha_byte() {
    assert_eq!(shadow_alpha(&shadow_with(0.0, 0.4)), 102);
}

#[test]
fn test_blur_sigma_is_a_third_of_the_declared_radius() {
    // Native PowerPoint rasterises an `outerShdw` as a Gaussian whose
    // std-dev is blurRad/3: one-factor probe exports of customGeo.pptx at
    // blurRad 1/3.15/6.3/12.6/18.9pt fit sigma/blurRad = 0.331-0.345 on
    // every silhouette edge of the flattened shadow bitmap (issue #784).
    // The 0.3 this replaced sat below that band at every radius, which cut
    // both the ramp's reach and its density about 10% short.
    for blur_radius in [40000.0 / 12700.0, 160000.0 / 12700.0] {
        let sigma = shadow_blur_sigma(&shadow_with(blur_radius, 0.38));
        let ratio = sigma / blur_radius;
        assert!(
            (0.32..=0.35).contains(&ratio),
            "sigma/blurRad {ratio} at blur {blur_radius}pt must sit inside \
             the probe-fitted band"
        );
    }
}

#[test]
fn test_blur_asset_reaches_the_declared_gaussian_extent() {
    let sigma = shadow_blur_sigma(&shadow_with(24.0, 0.6));
    let reach = SHADOW_BLUR_EXTENT_SIGMA * sigma;
    assert!(
        (reach - 20.8).abs() < 1e-9,
        "24pt blur should follow its 8pt sigma to 20.8pt, got {reach}"
    );
}

/// Word's East Asian line height follows the face a line is set in, not the
/// script of its characters.
///
/// `03_meeting_minutes_ko` has three Heading2 paragraphs sharing identical
/// `w:pPr` and `w:rPr` — Malgun Gothic in every `w:rFonts` slot — differing
/// only in whether their text is Hangul or Latin. Word gives them the same
/// height (gap from the preceding baseline 29.76 against 29.52); gating the
/// East Asian line box on the text left the Latin-only heading 2.37pt short
/// and dragged the table under it 5.47pt up (issue #643).
#[test]
fn a_latin_line_set_in_a_cjk_face_keeps_the_east_asian_line_box() {
    if crate::render::pdf::font_line_metrics_em("Malgun Gothic").is_none() {
        return; // no Korean face available (e.g. a runner with no CJK fonts)
    }
    let line_box = |text: &str, family: &str| {
        let doc = make_doc(vec![make_flow_page(vec![Block::Paragraph(Paragraph {
            style: ParagraphStyle::default(),
            runs: vec![Run {
                text: text.to_string(),
                style: TextStyle {
                    font_family: Some(family.to_string()),
                    east_asian_font_family: Some(family.to_string()),
                    font_size: Some(11.5),
                    ..TextStyle::default()
                },
                href: None,
                footnote: None,
                inline_box: None,
            }],
        })])]);
        emitted_line_box_em(&generate_typst(&doc).unwrap().source)
    };

    let korean = line_box("결정 사항", "Malgun Gothic").expect("a Korean line has a line box");
    let latin =
        line_box("Action Items", "Malgun Gothic").expect("a Latin line in a CJK face has one too");
    assert_eq!(
        korean, latin,
        "two lines set in the same face at the same size must share a line box"
    );

    // The face still decides: Word does not give an Arial paragraph the East
    // Asian line even inside a Korean document, and snapping those inflated
    // every Western document by 30-50% (issue #354).
    assert_ne!(
        line_box("Action Items", "Arial"),
        Some(latin),
        "an Arial line must not take the CJK face's line box"
    );
}
