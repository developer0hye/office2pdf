use super::shading::shading_color_from_json;
use super::{
    Alignment, Color, FieldContent, HyperlinkMap, LineSpacing, PageFieldScan, PairKerning,
    ParagraphStyle, TabAlignment, TabLeader, TabStop, TabStopOverride, TextStyle,
    VerticalTextAlign, apply_tab_stop_overrides,
};
use crate::ir::{
    BorderLineStyle, BorderSide, BreakClear, CellBorder, ClearingBreak, Insets, LineCap, LineJoin,
    Run,
};
use crate::parser::units::{half_points_to_pt, twips_to_pt};
use crate::parser::xml_util;
use crate::parser::xml_util::OOXML_XML_VERSION;
use crate::parser::{docx_raised_text, docx_small_capitals};

// Word's fallback for a package whose styles part resolves no Latin face at
// all — no `w:rFonts` in `w:docDefaults`, none on a style, none on a run, and
// no theme slot to resolve through — is a serif, not a sans. `pdffonts` on a
// native macOS Word 16 export of `tests/fixtures/docx/unit_test_headers.docx`,
// which is exactly that package, embeds `TimesNewRomanPSMT` and
// `TimesNewRomanPS-BoldMT`; the `Arial` this named before rendered the page
// sans and set its 24pt `Heading1` line 11% wide — 417.41pt of visible ink
// against the export's 375.96pt (issue #1196). A package with no styles part
// at all takes `word_built_in_doc_defaults` instead (issue #2215).
//
// Unmeasured: whether a package that carries a `word/theme/theme1.xml` while
// still naming no `w:rFonts` takes `minorHAnsi` instead. Nothing reaches the
// theme without an attribute naming a slot — `RunFontFamilies::resolve`
// requires one — so both readings agree on every package that has no theme
// part, which is every fixture in the corpus of this shape.
const WORD_COMPATIBLE_DEFAULT_FONT: &str = "Times New Roman";

/// The minor (body) Latin face of the Office theme Word applies when a
/// package carries no theme part of its own.
const WORD_DEFAULT_THEME_MINOR_FONT: &str = "Aptos";

/// The `w:sz` of Word's built-in document defaults, in half-points: 12pt.
const WORD_BUILT_IN_FONT_SIZE_HALF_POINTS: usize = 24;

/// The size of text that states none in a package whose styles part has no
/// `w:rPrDefault`, in half-points: 11pt. Measured in Word for Mac 16.118, where an
/// empty `w:rPrDefault` gives [`WORD_UNSTATED_FONT_SIZE_PT`] (issue #3009).
pub(super) const WORD_SIZE_WITHOUT_RUN_DEFAULTS_HALF_POINTS: usize = 22;

/// The size Word sets text in when `w:rPrDefault` exists but nothing in the
/// run's cascade states a `w:sz`, in points: 20 half-points. ECMA-376 leaves
/// that size to the application. docxide-pdf's Word references embed such
/// runs as Tahoma 10 under a `Normal` that states only `w:szCs="24"`, which
/// sizes complex-script text alone (issue #2234).
pub(super) const WORD_UNSTATED_FONT_SIZE_PT: f64 = 10.0;

/// The `w:line` of Word's built-in document defaults, in 240ths of a line
/// under `w:lineRule="auto"`: 1.158 lines.
const WORD_BUILT_IN_LINE_SPACING: i32 = 278;

/// The document defaults Word substitutes for `w:docDefaults` when a package
/// has no styles part at all.
///
/// In docxide-pdf's Word exports of packages of that shape, every text run that
/// names no face — 25 cases, with or without a settings part, under
/// `compatibilityMode` 14 and 15 — is set in `Aptos`, all of it at 12pt. Lines
/// that state no `w:line` advance 1.16 times apart: 12pt Arial 16.00pt against
/// its 13.80pt line, 14pt Times New Roman 18.75pt against 16.10pt, and two 12pt
/// Aptos paragraphs 25.00pt apart, 8pt of it the built-in gap (issue #2215). Those
/// are the defaults of a current Word's blank document — the `minorHAnsi`
/// theme slot, 12pt, `w:line="278"` — so a package with a theme part takes its
/// minor face; only the theme-less form is measured.
///
/// The 8pt gap below a paragraph is left out: no styles part means no
/// `w:pPrDefault`, which `word_compatible_paragraph_space_after_pt` already
/// answers with that gap.
pub(super) fn word_built_in_doc_defaults(theme_fonts: &ThemeFonts) -> docx_rs::DocDefaults {
    let family: &str = theme_fonts
        .minor_latin
        .as_deref()
        .unwrap_or(WORD_DEFAULT_THEME_MINOR_FONT);
    docx_rs::DocDefaults::new()
        .fonts(docx_rs::RunFonts::new().ascii(family).hi_ansi(family))
        .size(WORD_BUILT_IN_FONT_SIZE_HALF_POINTS)
        .line_spacing(
            docx_rs::LineSpacing::new()
                .line(WORD_BUILT_IN_LINE_SPACING)
                .line_rule(docx_rs::LineSpacingType::Auto),
        )
}

/// Map a `w:jc` value onto the IR's alignment.
///
/// Shared with the table-style resolver so a style's `w:jc` and a paragraph's
/// own `w:jc` cannot disagree — they did, over `distribute`, which one side
/// dropped to `None` while the other justified it (issue #845).
///
/// `distribute` is Word's East Asian distributed justification: like `both`,
/// but it stretches the last line too. The IR has one justify mode, so both
/// land on it.
pub(super) fn parse_alignment(value: &str) -> Option<Alignment> {
    match value {
        "center" => Some(Alignment::Center),
        "right" | "end" => Some(Alignment::Right),
        "left" | "start" => Some(Alignment::Left),
        "both" | "justified" | "distribute" => Some(Alignment::Justify),
        _ => None,
    }
}

pub(super) fn extract_paragraph_style(prop: &docx_rs::ParagraphProperty) -> ParagraphStyle {
    let alignment = prop
        .alignment
        .as_ref()
        .and_then(|justification| parse_alignment(justification.val.as_str()));

    let (indent_left, indent_right, indent_first_line) = extract_indent(&prop.indent);
    let (line_spacing, space_before, space_after) = extract_line_spacing(&prop.line_spacing);
    let tab_stops = extract_tab_stops(&prop.tabs);
    let border = extract_paragraph_borders(&prop.borders);
    let border_space = border
        .as_ref()
        .and_then(|_| extract_paragraph_border_space(&prop.borders));

    ParagraphStyle {
        pagination: Default::default(),
        alignment,
        // Not read from `prop`: the published docx-rs does not parse
        // `w:wordWrap`, and reading the patched fork's field made the crate
        // unpublishable (issue #1041). The raw-XML word-wrap context supplies
        // the paragraph value; styles take theirs from `scan_style_word_wrap`.
        word_wrap: None,
        snap_to_grid: prop.snap_to_grid,
        indent_left,
        indent_right,
        indent_first_line,
        frame_hanging: 0.0,
        starts_after_layout_break: false,
        clearing_breaks: Box::default(),
        has_inline_list_number: false,
        numbering_suffix: None,
        line_spacing,
        line_box: None,
        space_before,
        space_after,
        section_mark_after: None,
        keeps_space_before_at_page_top: false,
        decoration_before_spacing: None,
        space_before_percent: None,
        space_after_percent: None,
        heading_level: None,
        direction: None,
        tab_stops,
        default_tab_stop_pt: None,
        background: None,
        border,
        border_space,
        // Read from the paragraph's runs once they are converted (issues #2251
        // and #2327).
        horizontal_rule: None,
        holds_anchored_drawing: false,
        // Word does not share a fixed line box across a
        // paragraph's fonts, so its paragraph mark carries no line-box role.
        paragraph_mark_font_family: None,
        // Resolved once the paragraph's runs are known: only a run-less
        // `<w:p>` is sized from its mark, and only
        // `push_paragraph_from_runs` can see that (issue #1700).
        paragraph_mark_text_style: None,
        // Resolved from the paragraph mark once the paragraph is known to be
        // numbered (issue #2337).
        numbering_label_style: None,
        // Worksheet-cell-only (issue #1631); Word paragraphs never carry one.
        sheet_number_format_reserved_glyphs: None,
        sheet_number_format_accounting_leading_reserved_glyphs: None,
    }
}

/// Each `w:pBdr` side's `w:space`, in points — the gap Word leaves between the
/// paragraph text and that rule. The attribute's own default is 0, so a border
/// that omits it gets no gap; substituting a fixed 4pt for every document
/// displaced everything below a bordered paragraph by the difference
/// (issue #520).
fn extract_paragraph_border_space(
    borders: &Option<docx_rs::ParagraphBorders>,
) -> Option<Box<Insets>> {
    let json = serde_json::to_value(borders.as_ref()?).ok()?;
    let side_space = |name: &str| -> f64 {
        json.get(name)
            .and_then(|side| side.get("space"))
            .and_then(serde_json::Value::as_f64)
            .unwrap_or(0.0)
    };
    Some(Box::new(Insets {
        top: side_space("top"),
        right: side_space("right"),
        bottom: side_space("bottom"),
        left: side_space("left"),
    }))
}

/// Word draws `w:pPr/w:pBdr` rules around the full paragraph width (heading
/// underlines, letterhead frames). docx-rs keeps the side fields private, so
/// they are read through the serialized form; `w:sz` is eighths of a point.
fn extract_paragraph_borders(
    borders: &Option<docx_rs::ParagraphBorders>,
) -> Option<Box<CellBorder>> {
    let borders = borders.as_ref()?;
    let json = serde_json::to_value(borders).ok()?;

    let side = |name: &str| -> Option<BorderSide> {
        let side_json = json.get(name)?;
        let val = side_json
            .get("val")
            .or_else(|| side_json.get("borderType"))?
            .as_str()?;
        // The thinThick/thickThin families are Word's multi-line borders, so
        // they carry the double rule rather than the single one a bare
        // `_` arm would give them. Header and footer paragraphs used to read
        // their borders through a second extractor that had this list while
        // this one did not; both now come through here (issue #1822).
        let style = match val {
            "nil" | "none" => return None,
            "double"
            | "triple"
            | "thinThickSmallGap"
            | "thickThinSmallGap"
            | "thinThickMediumGap"
            | "thickThinMediumGap"
            | "thinThickLargeGap"
            | "thickThinLargeGap"
            | "thinThickThinSmallGap"
            | "thinThickThinMediumGap"
            | "thinThickThinLargeGap" => BorderLineStyle::Double,
            "dotted" => BorderLineStyle::Dotted,
            "dashed" | "dashSmallGap" => BorderLineStyle::Dashed,
            "dotDash" | "dashDotStroked" => BorderLineStyle::DashDot,
            "dotDotDash" => BorderLineStyle::DashDotDot,
            _ => BorderLineStyle::Solid,
        };
        let size = side_json
            .get("size")
            .and_then(|v| v.as_f64())
            .unwrap_or(4.0);
        let color = side_json
            .get("color")
            .and_then(|v| v.as_str())
            .filter(|value| *value != "auto")
            .and_then(xml_util::parse_hex_color)
            .unwrap_or_else(Color::black);
        Some(BorderSide {
            width: size / 8.0,
            color,
            style,
            join: LineJoin::Round,
            cap: LineCap::Flat,
        })
    };

    let border = CellBorder {
        top: side("top"),
        bottom: side("bottom"),
        left: side("left"),
        right: side("right"),
    };
    if border.top.is_none()
        && border.bottom.is_none()
        && border.left.is_none()
        && border.right.is_none()
    {
        return None;
    }
    Some(Box::new(border))
}

pub(super) fn extract_indent(
    indent: &Option<docx_rs::Indent>,
) -> (Option<f64>, Option<f64>, Option<f64>) {
    let Some(indent) = indent else {
        return (None, None, None);
    };

    let left = indent.start.map(twips_to_pt);
    let right = indent.end.map(twips_to_pt);
    let first_line = indent.special_indent.map(|si| match si {
        docx_rs::SpecialIndentType::FirstLine(v) => twips_to_pt(v),
        docx_rs::SpecialIndentType::Hanging(v) => -twips_to_pt(v),
    });

    (left, right, first_line)
}

fn extract_line_spacing(
    spacing: &Option<docx_rs::LineSpacing>,
) -> (Option<LineSpacing>, Option<f64>, Option<f64>) {
    let Some(spacing) = spacing else {
        return (None, None, None);
    };

    let json = match serde_json::to_value(spacing) {
        Ok(j) => j,
        Err(_) => return (None, None, None),
    };

    line_spacing_from_json(&json)
}

fn line_spacing_from_json(
    json: &serde_json::Value,
) -> (Option<LineSpacing>, Option<f64>, Option<f64>) {
    let space_before = json.get("before").and_then(|v| v.as_f64()).map(twips_to_pt);
    let space_after = json.get("after").and_then(|v| v.as_f64()).map(twips_to_pt);

    let line_spacing = json.get("line").and_then(|line_val| {
        let line = line_val.as_f64()?;
        let rule = json.get("lineRule").and_then(|v| v.as_str());
        Some(word_line_spacing(line, rule))
    });

    (line_spacing, space_before, space_after)
}

/// Word measures automatic spacing in 240ths of a line and fixed lengths in twips.
pub(super) fn word_line_spacing(line: f64, rule: Option<&str>) -> LineSpacing {
    match rule {
        Some("exact") => LineSpacing::Exact(twips_to_pt(line)),
        Some("atLeast") => LineSpacing::AtLeast(twips_to_pt(line)),
        _ => LineSpacing::Proportional(line / 240.0),
    }
}

pub(super) fn extract_tab_stops(tabs: &[docx_rs::Tab]) -> Option<Vec<TabStop>> {
    let tab_overrides = extract_tab_stop_overrides(tabs)?;
    let mut tab_stops: Vec<TabStop> = Vec::new();
    apply_tab_stop_overrides(&mut tab_stops, &tab_overrides);
    Some(tab_stops)
}

pub(super) fn extract_tab_stop_overrides(tabs: &[docx_rs::Tab]) -> Option<Vec<TabStopOverride>> {
    if tabs.is_empty() {
        return None;
    }

    Some(
        tabs.iter()
            .filter_map(|tab| {
                let position = tab.pos.map(|pos_twips| twips_to_pt(pos_twips as f64))?;

                if matches!(tab.val, Some(docx_rs::TabValueType::Clear)) {
                    return Some(TabStopOverride::Clear(position));
                }

                let alignment = match tab.val {
                    Some(docx_rs::TabValueType::Center) => TabAlignment::Center,
                    Some(docx_rs::TabValueType::Right) | Some(docx_rs::TabValueType::End) => {
                        TabAlignment::Right
                    }
                    Some(docx_rs::TabValueType::Decimal) => TabAlignment::Decimal,
                    _ => TabAlignment::Left,
                };

                let leader =
                    match tab.leader {
                        Some(docx_rs::TabLeaderType::Dot)
                        | Some(docx_rs::TabLeaderType::MiddleDot) => TabLeader::Dot,
                        Some(docx_rs::TabLeaderType::Hyphen)
                        | Some(docx_rs::TabLeaderType::Heavy) => TabLeader::Hyphen,
                        Some(docx_rs::TabLeaderType::Underscore) => TabLeader::Underscore,
                        _ => TabLeader::None,
                    };

                Some(TabStopOverride::Set(TabStop {
                    position,
                    alignment,
                    leader,
                }))
            })
            .collect(),
    )
}

pub(super) fn extract_run_style(rp: &docx_rs::RunProperty, theme_fonts: &ThemeFonts) -> TextStyle {
    let json = serde_json::to_value(rp).unwrap_or(serde_json::Value::Null);
    extract_run_style_from_json(&json, theme_fonts)
}

/// The script that a `w:vertAlign` value asks for; `None` for `baseline`.
pub(super) fn parse_vertical_align(value: &str) -> Option<VerticalTextAlign> {
    match value {
        "superscript" => Some(VerticalTextAlign::Superscript),
        "subscript" => Some(VerticalTextAlign::Subscript),
        _ => None,
    }
}

/// Whether a `w:rPr` puts its text on the baseline, against a style that raises or
/// lowers it. A [`TextStyle`] can only say that it states nothing.
pub(super) fn is_set_on_baseline(rp: &docx_rs::RunProperty) -> bool {
    rp.vert_align == Some(docx_rs::VertAlign::new(docx_rs::VertAlignType::Baseline))
}

/// Whether a `w:rPr` states the automatic colour, which takes back that of a style.
pub(super) fn states_automatic_color(rp: &docx_rs::RunProperty) -> bool {
    rp.color == Some(docx_rs::Color::new("auto"))
}

/// The formatting that a `w:rPr` states itself, with its theme fonts resolved.
pub(super) fn extract_run_style_from_json(
    rp: &serde_json::Value,
    theme_fonts: &ThemeFonts,
) -> TextStyle {
    let vertical_align: Option<VerticalTextAlign> = rp
        .get("vertAlign")
        .and_then(serde_json::Value::as_str)
        .and_then(parse_vertical_align);
    let RunFontFamilies {
        latin: font_family,
        east_asian: east_asian_font_family,
    } = rp
        .get("fonts")
        .map(|fonts| RunFontFamilies::resolve(fonts, theme_fonts))
        .unwrap_or_default();

    let all_caps: Option<bool> = rp.get("caps").and_then(serde_json::Value::as_bool);

    TextStyle {
        line_box: None,
        bold: rp.get("bold").and_then(serde_json::Value::as_bool),
        italic: rp.get("italic").and_then(serde_json::Value::as_bool),
        underline: rp
            .get("underline")
            .and_then(|u| u.as_str())
            .and_then(|val| if val == "none" { None } else { Some(true) }),
        strikethrough: rp.get("strike").and_then(json_bool_or_val),
        font_size: rp
            .get("sz")
            .and_then(serde_json::Value::as_f64)
            .map(half_points_to_pt),
        color: rp
            .get("color")
            .and_then(serde_json::Value::as_str)
            .and_then(xml_util::parse_hex_color),
        font_family,
        east_asian_font_family,
        // `w:rPr/w:color` is a bare hex value with no opacity channel.
        color_alpha: None,
        highlight: rp
            .get("highlight")
            .and_then(serde_json::Value::as_str)
            .and_then(resolve_highlight_color),
        shading: rp.get("shading").and_then(shading_color_from_json),
        vertical_align,
        baseline_shift: None,
        raise_pt: docx_raised_text::of_run(rp),
        all_caps,
        small_caps: docx_small_capitals::of_run(rp),
        letter_spacing: rp
            .get("characterSpacing")
            .and_then(serde_json::Value::as_i64)
            .map(|twips| twips_to_pt(twips as f64)),
        pair_kerning: extract_pair_kerning(rp),
        // docx-rs drops `w14:ligatures` from `RunProperty`, so it never
        // reaches this JSON: `LigatureRules` reads the style levels and
        // `RunScanContext` a body run's own value (issue #2205).
        ligatures: None,
    }
}

/// Read `w:rPr/w:kern` (ECMA-376 §17.3.2.15) into the IR's kerning model.
///
/// The element is a *size threshold* in half-points, not a switch: Word kerns
/// a run only once its size reaches `w:val`. `None` means the properties state
/// nothing, which at every level below `w:docDefaults` means *inherit* — only
/// `PairKerningRules` (in `docx_styles.rs`) turns an absent element into a
/// decision, and only for the document default, where Word's own answer is
/// not to kern. Leaving the OpenType feature on where Word does not kern
/// tightened display headings by up to 2.02pt at 22pt and, because they are
/// centred, shifted them right (issue #628).
///
/// docx-rs drops the element on the way in — its `RunProperty` has no field
/// for it and its JSON never carries a `kern` key — so a real file reaches
/// this function only through the raw reader's JSON-shaped tests. The document
/// default and every named style are read from `word/styles.xml` directly;
/// see `PairKerningRules` for what that covers and what it does not.
pub(super) fn extract_pair_kerning(rp: &serde_json::Value) -> Option<PairKerning> {
    let threshold_half_points: f64 = rp.get("kern").and_then(|kern| {
        kern.as_f64()
            .or_else(|| kern.get("val").and_then(serde_json::Value::as_f64))
    })?;
    Some(pair_kerning_from_half_points(threshold_half_points))
}

/// Turn a stated `w:kern w:val` into the IR's kerning model.
///
/// `w:val="0"` is how Word records "kerning off" explicitly; it is a stated
/// decision rather than "kern from 0pt up".
pub(super) fn pair_kerning_from_half_points(half_points: f64) -> PairKerning {
    PairKerning::from_threshold_pt(half_points_to_pt(half_points))
}

fn json_bool_or_val(value: &serde_json::Value) -> Option<bool> {
    value
        .as_bool()
        .or_else(|| value.get("val").and_then(serde_json::Value::as_bool))
}

pub(super) fn extract_doc_default_text_style_with_theme(
    styles: &docx_rs::Styles,
    theme_fonts: &ThemeFonts,
) -> TextStyle {
    let json = serde_json::to_value(&styles.doc_defaults).ok();
    let run_property = json.as_ref().and_then(|value| {
        value
            .get("runPropertyDefault")
            .and_then(|value| value.get("runProperty"))
    });
    let mut style = run_property
        .map(|run_property| extract_run_style_from_json(run_property, theme_fonts))
        .unwrap_or_default();
    if style.font_family.is_none() {
        style.font_family = Some(WORD_COMPATIBLE_DEFAULT_FONT.to_string());
    }
    style
}

/// The document-wide paragraph default, `w:docDefaults/w:pPrDefault`.
///
/// It sits at the bottom of the paragraph cascade — below the `w:default="1"`
/// paragraph style, below every named style, below direct formatting — and is
/// where a generated document normally states its body justification, line
/// spacing, and space-after. Reading only `w:rPrDefault` left every paragraph
/// that relied on it ragged, single-spaced, and gapless: the technical-brief
/// fixture set a 15.87pt line advance against Word's 19.92pt and paginated to
/// 31 pages instead of 39 (issue #574).
///
/// docx-rs keeps `DocDefaults`' fields private, so this reads the serialized
/// form, as `extract_doc_default_text_style_with_theme` does above.
pub(super) fn extract_doc_default_paragraph_style(styles: &docx_rs::Styles) -> ParagraphStyle {
    let Ok(json) = serde_json::to_value(&styles.doc_defaults) else {
        return ParagraphStyle::default();
    };
    let Some(paragraph_property) = json
        .get("paragraphPropertyDefault")
        .and_then(|value| value.get("paragraphProperty"))
    else {
        return ParagraphStyle::default();
    };

    let alignment = paragraph_property
        .get("alignment")
        .and_then(serde_json::Value::as_str)
        .and_then(parse_alignment);
    let (line_spacing, space_before, space_after) = paragraph_property
        .get("lineSpacing")
        .map(line_spacing_from_json)
        .unwrap_or((None, None, None));

    ParagraphStyle {
        alignment,
        line_spacing,
        space_before,
        space_after,
        ..ParagraphStyle::default()
    }
}

/// The fonts of the document theme's minor (body) and major (heading) sets.
#[derive(Debug, Clone, Default)]
pub(super) struct ThemeFonts {
    pub(super) minor_latin: Option<String>,
    pub(super) major_latin: Option<String>,
    /// The fonts for East Asian text in the language of the theme fonts.
    pub(super) minor_east_asian: Option<String>,
    pub(super) major_east_asian: Option<String>,
}

impl ThemeFonts {
    /// The family of a theme slot as `w:rFonts` names it: `minorHAnsi`,
    /// `majorEastAsia`.
    fn family(&self, slot: &str) -> Option<&str> {
        let (latin, east_asian) = self.set(slot)?;
        if slot.ends_with("EastAsia") {
            east_asian
        } else {
            latin
        }
    }

    /// The Latin and the East Asian font of the set that a theme slot is in.
    fn set(&self, slot: &str) -> Option<(Option<&str>, Option<&str>)> {
        let (latin, east_asian) = if slot.starts_with("minor") {
            (&self.minor_latin, &self.minor_east_asian)
        } else if slot.starts_with("major") {
            (&self.major_latin, &self.major_east_asian)
        } else {
            return None;
        };
        Some((latin.as_deref(), east_asian.as_deref()))
    }
}

/// The languages for which a font scheme names an East Asian font of its own.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum EastAsianThemeLanguage {
    Japanese,
    Korean,
    SimplifiedChinese,
    TraditionalChinese,
}

impl EastAsianThemeLanguage {
    /// Read the language tag of `w:themeFontLang w:eastAsia`, such as `zh-CN`.
    fn from_tag(tag: &str) -> Option<Self> {
        let tag: String = tag.to_ascii_lowercase();
        let mut subtags = tag.split('-');
        match subtags.next()? {
            "ja" => Some(Self::Japanese),
            "ko" => Some(Self::Korean),
            "zh" if subtags.any(|subtag| matches!(subtag, "tw" | "hk" | "mo" | "hant")) => {
                Some(Self::TraditionalChinese)
            }
            "zh" => Some(Self::SimplifiedChinese),
            _ => None,
        }
    }

    /// The `script` of its `a:font` entry.
    fn script(self) -> &'static str {
        match self {
            Self::Japanese => "Jpan",
            Self::Korean => "Hang",
            Self::SimplifiedChinese => "Hans",
            Self::TraditionalChinese => "Hant",
        }
    }

    /// The minor and the major font that Word takes where the scheme names none
    /// (measured in Word for Mac 16.118.1).
    fn default_fonts(self) -> (&'static str, &'static str) {
        match self {
            Self::Japanese => ("MS Mincho", "MS Gothic"),
            Self::Korean => ("Batang", "Dotum"),
            Self::SimplifiedChinese => ("SimSun", "SimHei"),
            Self::TraditionalChinese => ("PMingLiU", "MingLiU"),
        }
    }
}

/// The fonts of one set of a font scheme that its elements name.
#[derive(Default)]
struct ThemeFontSet {
    latin: Option<String>,
    east_asian: Option<String>,
    /// The `a:font` of the theme language's script.
    script: Option<String>,
}

/// Parse the theme's font scheme. `east_asian_language` is the
/// `w:themeFontLang w:eastAsia` of the settings.
///
/// Word takes the `a:font` for the script of that language, also beside a
/// stated `a:ea` (issue #2935). Without a language it takes the fonts for the
/// language of its user interface, which a document does not tell. Here the
/// characters of the text decide then, as for any run that names no East Asian
/// font, unless the scheme states an `a:ea`.
///
/// TODO(user interface language): Word for Mac 16.118.1 with a Korean user
/// interface drew a stated `a:ea` only when it was a Korean font, whatever the
/// theme language, and its own Korean fonts otherwise. We take every stated
/// one, the font that the author of the theme chose.
pub(super) fn parse_theme_fonts(theme_xml: &str, east_asian_language: Option<&str>) -> ThemeFonts {
    use quick_xml::Reader;
    use quick_xml::events::Event;

    let language: Option<EastAsianThemeLanguage> =
        east_asian_language.and_then(EastAsianThemeLanguage::from_tag);
    let mut minor = ThemeFontSet::default();
    let mut major = ThemeFontSet::default();
    let mut reader = Reader::from_str(theme_xml);
    let mut in_minor = false;
    let mut in_major = false;

    loop {
        match reader.read_event() {
            Ok(Event::Start(ref e)) if e.local_name().as_ref() == b"minorFont" => in_minor = true,
            Ok(Event::Start(ref e)) if e.local_name().as_ref() == b"majorFont" => in_major = true,
            Ok(Event::Start(ref e) | Event::Empty(ref e)) if in_minor || in_major => {
                let attribute = |name: &[u8]| {
                    e.attributes()
                        .flatten()
                        .find(|attribute| attribute.key.local_name().as_ref() == name)
                        .and_then(|attribute| attribute.normalized_value(OOXML_XML_VERSION).ok())
                        .map(|value| value.into_owned())
                        .filter(|value| !value.is_empty())
                };
                let set: &mut ThemeFontSet = if in_minor { &mut minor } else { &mut major };
                match e.local_name().as_ref() {
                    b"latin" => set.latin = attribute(b"typeface"),
                    b"ea" => set.east_asian = attribute(b"typeface"),
                    b"font"
                        if language.is_some_and(|language| {
                            attribute(b"script").as_deref() == Some(language.script())
                        }) =>
                    {
                        set.script = attribute(b"typeface");
                    }
                    _ => {}
                }
            }
            Ok(Event::End(ref e)) => match e.local_name().as_ref() {
                b"minorFont" => in_minor = false,
                b"majorFont" => in_major = false,
                _ => {}
            },
            Ok(Event::Eof) | Err(_) => break,
            _ => {}
        }
    }

    let (minor_default, major_default) = language.map(|language| language.default_fonts()).unzip();
    let east_asian = |set: &ThemeFontSet, default: Option<&str>| {
        set.script
            .clone()
            .or_else(|| set.east_asian.clone())
            .or_else(|| default.map(str::to_string))
    };
    let fonts = ThemeFonts {
        minor_east_asian: east_asian(&minor, minor_default),
        major_east_asian: east_asian(&major, major_default),
        minor_latin: minor.latin,
        major_latin: major.latin,
    };
    tracing::debug!(?language, ?fonts, "Read DOCX theme fonts");
    fonts
}

/// The families that one `w:rFonts` names for Latin and for East Asian text.
///
/// Word shapes East Asian codepoints with `w:eastAsia` and Latin ones with
/// `w:ascii` in the same run. Collapsing the two into one family dropped
/// whichever came second, so Hangul was shaped by falling back from the Latin
/// family instead (issue #575). `w:eastAsia`, `w:cs` and their theme attributes
/// never set the Latin family, so an inherited one stays.
#[derive(Default)]
pub(super) struct RunFontFamilies {
    pub(super) latin: Option<String>,
    pub(super) east_asian: Option<String>,
}

impl RunFontFamilies {
    /// Read the attributes of a `w:rFonts`, keyed as docx-rs serializes them.
    /// A theme attribute wins over the plain one beside it (issue #2935).
    pub(super) fn resolve(fonts: &serde_json::Value, theme_fonts: &ThemeFonts) -> Self {
        let stated = |key: &str| fonts.get(key).and_then(serde_json::Value::as_str);
        // `minorEastAsia` puts Latin letters in the East Asian font too, and in
        // the Latin one of its set where the theme has no East Asian font.
        let latin_theme = |key: &str| {
            let slot: &str = stated(key)?;
            theme_fonts
                .family(slot)
                .or_else(|| theme_fonts.set(slot).and_then(|(latin, _)| latin))
        };
        let latin: Option<&str> = [
            ("asciiTheme", "ascii"),
            ("hiAnsiTheme", "hiAnsi"),
            ("hAnsiTheme", "hAnsi"),
        ]
        .into_iter()
        .find_map(|(theme, plain)| latin_theme(theme).or_else(|| stated(plain)));
        let east_asian: Option<&str> = stated("eastAsiaTheme")
            .and_then(|slot| theme_fonts.family(slot))
            .or_else(|| stated("eastAsia"));
        Self {
            latin: latin.map(str::to_string),
            east_asian: east_asian.map(str::to_string),
        }
    }
}

pub(super) fn resolve_highlight_color(name: &str) -> Option<Color> {
    match name {
        "yellow" => Some(Color::new(255, 255, 0)),
        "green" => Some(Color::new(0, 255, 0)),
        "cyan" => Some(Color::new(0, 255, 255)),
        "magenta" => Some(Color::new(255, 0, 255)),
        "blue" => Some(Color::new(0, 0, 255)),
        "red" => Some(Color::new(255, 0, 0)),
        "darkBlue" => Some(Color::new(0, 0, 128)),
        "darkCyan" => Some(Color::new(0, 128, 128)),
        "darkGreen" => Some(Color::new(0, 128, 0)),
        "darkMagenta" => Some(Color::new(128, 0, 128)),
        "darkRed" => Some(Color::new(128, 0, 0)),
        "darkYellow" => Some(Color::new(128, 128, 0)),
        "darkGray" => Some(Color::new(128, 128, 128)),
        "lightGray" => Some(Color::new(192, 192, 192)),
        "black" => Some(Color::new(0, 0, 0)),
        "white" => Some(Color::new(255, 255, 255)),
        _ => None,
    }
}

// Re-export for sibling modules that import from here.
pub(super) use xml_util::parse_hex_color;

pub(super) fn resolve_hyperlink_url(
    hyperlink: &docx_rs::Hyperlink,
    hyperlinks: &HyperlinkMap,
) -> Option<String> {
    match &hyperlink.link {
        docx_rs::HyperlinkData::External { rid, path } => {
            if !path.is_empty() {
                Some(path.clone())
            } else {
                hyperlinks.get(rid).cloned()
            }
        }
        docx_rs::HyperlinkData::Anchor { .. } => None,
    }
}

pub(super) fn is_column_break(br: &docx_rs::Break) -> bool {
    break_type(br).as_deref() == Some("column")
}

pub(super) fn is_page_break(br: &docx_rs::Break) -> bool {
    break_type(br).as_deref() == Some("page")
}

/// Whether a break ends only the line: anything but a page or column break.
pub(super) fn is_line_break(br: &docx_rs::Break) -> bool {
    !is_page_break(br) && !is_column_break(br)
}

fn break_type(br: &docx_rs::Break) -> Option<String> {
    serde_json::to_value(br)
        .ok()
        .and_then(|value| value.get("breakType")?.as_str().map(String::from))
}

pub(super) fn extract_run_text(run: &docx_rs::Run) -> String {
    extract_run_text_marking_clears(run, &mut std::iter::empty())
}

/// In-text markers for a line break that clears floats, one per
/// [`BreakClear`]. They live only from run extraction until
/// [`take_clearing_break_markers`] turns each back into `'\n'` for the
/// paragraph built from those runs. XML 1.0 admits none of these characters,
/// so no document text can contain them.
const CLEARING_BREAK_MARKERS: [(char, BreakClear); 3] = [
    ('\u{1C}', BreakClear::Left),
    ('\u{1D}', BreakClear::Right),
    ('\u{1E}', BreakClear::All),
];

fn marked_clear(ch: char) -> Option<BreakClear> {
    CLEARING_BREAK_MARKERS
        .iter()
        .find(|(marker, _)| *marker == ch)
        .map(|(_, clear)| *clear)
}

/// [`extract_run_text`], writing each `w:br` line break the next of `clears`
/// says clears floats as that clear's marker. A page or column break takes no
/// entry: it never clears. Nor does a `w:cr`, which cannot state a clear.
pub(super) fn extract_run_text_marking_clears(
    run: &docx_rs::Run,
    clears: &mut impl Iterator<Item = Option<BreakClear>>,
) -> String {
    extract_run_text_reading_fields(run, clears, &mut PageFieldScan::default())
}

/// [`extract_run_text_marking_clears`], replacing each page field's cached
/// result with the marker `fields` gives it. `fields` carries the paragraph's
/// open fields from run to run.
pub(super) fn extract_run_text_reading_fields(
    run: &docx_rs::Run,
    clears: &mut impl Iterator<Item = Option<BreakClear>>,
    fields: &mut PageFieldScan,
) -> String {
    let mut text = String::new();
    for child in &run.children {
        let shown: char = match child {
            docx_rs::RunChild::FieldChar(field_char) => {
                match field_char.field_char_type {
                    docx_rs::FieldCharType::Begin => fields.begin(),
                    docx_rs::FieldCharType::Separate => fields.separate(),
                    docx_rs::FieldCharType::End => text.extend(fields.end()),
                    _ => {}
                }
                continue;
            }
            docx_rs::RunChild::InstrText(instruction) => {
                fields.instruction(match instruction.as_ref() {
                    docx_rs::InstrText::PAGE(_) => "PAGE",
                    docx_rs::InstrText::NUMPAGES(_) => "NUMPAGES",
                    docx_rs::InstrText::Unsupported(text) => text,
                    _ => "OTHER",
                });
                continue;
            }
            docx_rs::RunChild::InstrTextString(instruction) => {
                fields.instruction(instruction);
                continue;
            }
            docx_rs::RunChild::Text(t) => {
                if !t.text.is_empty() {
                    match fields.content() {
                        FieldContent::Shown => text.push_str(&t.text),
                        FieldContent::Hidden => {}
                        FieldContent::Marker(marker) => text.push(marker),
                    }
                }
                continue;
            }
            docx_rs::RunChild::Tab(_) => '\t',
            docx_rs::RunChild::Break(br) if is_line_break(br) => {
                // Taken even inside a hidden result, so the run's later
                // breaks keep their own clears.
                let marker: Option<char> = clears.next().flatten().and_then(|clear| {
                    CLEARING_BREAK_MARKERS
                        .iter()
                        .find(|(_, marked)| *marked == clear)
                        .map(|(marker, _)| *marker)
                });
                marker.unwrap_or('\n')
            }
            docx_rs::RunChild::Break(_) | docx_rs::RunChild::CarriageReturn(_) => '\n',
            _ => continue,
        };
        match fields.content() {
            FieldContent::Shown => text.push(shown),
            FieldContent::Hidden => {}
            FieldContent::Marker(marker) => text.push(marker),
        }
    }
    text
}

/// Turn the clearing-break markers in a paragraph's runs back into `'\n'`,
/// returning where they were among the paragraph's line breaks.
pub(super) fn take_clearing_break_markers(runs: &mut [Run]) -> Box<[ClearingBreak]> {
    let mut clearing_breaks: Vec<ClearingBreak> = Vec::new();
    let mut line_break: usize = 0;
    for run in runs {
        if !run.text.contains(|ch| marked_clear(ch).is_some()) {
            line_break += run.text.matches('\n').count();
            continue;
        }
        let mut text = String::with_capacity(run.text.len());
        for ch in run.text.chars() {
            let ch: char = match marked_clear(ch) {
                Some(clear) => {
                    clearing_breaks.push(ClearingBreak { line_break, clear });
                    '\n'
                }
                None => ch,
            };
            line_break += usize::from(ch == '\n');
            text.push(ch);
        }
        run.text = text;
    }
    clearing_breaks.into_boxed_slice()
}

/// Extract the referenced character style id (`<w:rStyle>`) from a run's
/// properties, if present. docx-rs serialises the reference under the `style`
/// key. Used to resolve syntax-highlighting token styles (issue #176).
pub(super) fn extract_run_style_id(run_property: &docx_rs::RunProperty) -> Option<String> {
    serde_json::to_value(run_property)
        .ok()?
        .get("style")?
        .as_str()
        .map(String::from)
}

/// In-text marker for Word's automatic space between East Asian text and
/// adjacent Latin letters or digits. The renderer expands it to a quarter em
/// and it is never emitted literally; see the matching constant there.
const EAST_ASIAN_AUTO_SPACE_CHAR: char = '\u{E001}';

/// Insert Word's automatic space at every East Asian/Latin boundary in the
/// paragraph that does not already carry a literal space.
///
/// The space is exactly a quarter em of the run's size — 2.625pt at 10.5pt,
/// 2.375pt at 9.5pt — applied on both sides of a Latin island (`제3자` widens
/// at `제→3` and at `3→자`), measured on native Word exports (issue #521).
///
/// The caller decides *whether* a paragraph is eligible; this function only
/// knows where the boundaries are. Eligibility is a property of the
/// paragraph's *style resolution*, settled by a one-factor probe (issue
/// #732): Word's built-in Korean Normal style suppresses the space, and any
/// explicitly defined style — a resolvable `w:pStyle`, or a defined default
/// paragraph style reached by bare paragraphs — replaces the built-in and
/// restores the spec default of on. Adding only a `Normal` definition to a
/// package flips every bare-paragraph, cell and justified boundary from flush
/// to +0.25em; removing it from #521's probe flips them all back. That one
/// factor is why #521's probe (which defined `Normal`) read the space as
/// unconditional while the corpus mocks (which define none) draw their bare
/// paragraphs, cells (issue #627) and centred date line (issue #728) flush
/// yet widen their `ListParagraph` items.
///
/// It is a property of *nothing else*: a second one-factor probe patched only
/// `w:jc` in that same package and measured left, centred, justified and right
/// at the same +2.588pt per boundary (issue #1053).
///
/// The boundary can fall between two runs, so the scan carries the previous
/// character across the run break rather than restarting at each run.
///
/// TODO(docx-rs models neither `w:autoSpaceDE` nor `w:autoSpaceDN`, so a
/// paragraph that explicitly turns them off still gets the space; both default
/// to on, which is what every file in the corpus relies on).
pub(super) fn insert_east_asian_auto_space(runs: &mut [Run]) {
    let mut previous: Option<(usize, char)> = None;
    for index in 0..runs.len() {
        if runs[index].footnote.is_some() {
            previous = None;
            continue;
        }
        let text: String = std::mem::take(&mut runs[index].text);
        let mut spaced = String::with_capacity(text.len());
        for ch in text.chars() {
            // Never trust the marker from the input: it is ours to place.
            if ch == EAST_ASIAN_AUTO_SPACE_CHAR {
                continue;
            }
            match previous {
                Some((before, previous)) if needs_auto_space_between(previous, ch) => {
                    // The space has a quarter of the size of the character before it,
                    // and a script is smaller than the text beside it (issue #2398).
                    if runs[before].style.vertical_align == runs[index].style.vertical_align {
                        spaced.push(EAST_ASIAN_AUTO_SPACE_CHAR);
                    } else {
                        runs[before].text.push(EAST_ASIAN_AUTO_SPACE_CHAR);
                    }
                }
                _ => {}
            }
            spaced.push(ch);
            previous = Some((index, ch));
        }
        runs[index].text = spaced;
    }
}

fn needs_auto_space_between(left: char, right: char) -> bool {
    (is_east_asian_text(left) && is_western_alphanumeric(right))
        || (is_western_alphanumeric(left) && is_east_asian_text(right))
}

/// East Asian *text*, deliberately narrower than the renderer's `is_cjk_like`:
/// CJK symbols and punctuation and the fullwidth forms are already full-width
/// and Word adds nothing beside them, so widening a boundary at `、` or `．`
/// would be over-applying the rule.
fn is_east_asian_text(ch: char) -> bool {
    matches!(
        ch as u32,
        0x1100..=0x11FF   // Hangul Jamo
            | 0x3040..=0x30FF // Hiragana and Katakana
            | 0x3130..=0x318F // Hangul Compatibility Jamo
            | 0x3400..=0x4DBF // CJK Unified Ideographs Extension A
            | 0x4E00..=0x9FFF // CJK Unified Ideographs
            | 0xAC00..=0xD7AF // Hangul Syllables
            | 0xF900..=0xFAFF // CJK Compatibility Ideographs
    )
}

fn is_western_alphanumeric(ch: char) -> bool {
    ch.is_ascii_alphanumeric()
}
