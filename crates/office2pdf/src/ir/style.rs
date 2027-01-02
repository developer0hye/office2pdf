/// The family class a font declares about itself, independent of its name.
///
/// PresentationML states this on the very element that names the face, and a DOCX
/// in its font table (`word/fontTable.xml`). It outranks any guess drawn from the
/// name: `Posterama` and `Avenir Next LT Pro` carry no `sans` token yet both
/// declare themselves sans-serif (issue #891).
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum DeclaredFontClass {
    Serif,
    SansSerif,
    Monospace,
}

/// Which layout engine Word lays a package out with, from the
/// `compatibilityMode` compatibility setting in `word/settings.xml`.
///
/// Word 2013 replaced the layout engine, and justification is one of the parts
/// that changed. Measured against native Word for Mac on the same Korean
/// paragraph at eleven measures (issue #1130): declaring mode 15 makes Word
/// pull one more eojeol onto a justified line and compress its word spaces to
/// fit, up to at least 3.5pt of overrun, while declaring an earlier mode — or
/// none, which is how Word treats a pre-2013 document — makes every justified
/// line take only what fits at natural width and stretch the remainder
/// (issue #2063).
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum WordCompatibilityMode {
    /// `compatibilityMode` 15 or higher.
    Word2013OrLater,
    /// An earlier declared mode, or no `compatibilityMode` at all.
    Legacy,
}

/// Collection of named styles in the document.
#[derive(Debug, Clone, Default)]
pub struct StyleSheet {
    pub styles: Vec<NamedStyle>,
    /// The family classes the source declares, keyed by lowercased family
    /// name. A face that states its class outranks any guess drawn from its
    /// name when a substitute has to be chosen (issue #891).
    pub declared_font_classes: std::collections::HashMap<String, DeclaredFontClass>,
    /// Other names the source gives for its fonts, keyed by lowercased family name:
    /// `w:altName` in a DOCX, and in a PPTX or XLSX the face that Office takes for
    /// the character set of the font. A host without the font takes this one if it
    /// has it, except where the renderer knows a closer substitute.
    pub alternate_font_names: std::collections::HashMap<String, String>,
    /// Document default tab stop interval in points (`w:defaultTabStop`
    /// from `word/settings.xml`). `None` when the document does not
    /// declare one.
    pub default_tab_stop_pt: Option<f64>,
    /// Enabled first page number of the first printed sheet. All worksheet
    /// headers and footers in the export share it. `None` starts at one.
    pub sheet_first_page_number: Option<i32>,
    /// `w:docDefaults/w:rPrDefault` resolved to a run style — the family and
    /// size body text takes when it states none of its own. A computed
    /// contents entry is laid out in this rather than in the heading's own
    /// formatting (issue #610).
    pub default_text: Option<TextStyle>,
    /// The layout engine Word would use, from `word/settings.xml`. `None` for
    /// a format that has no such setting — a presentation or a workbook —
    /// which leaves their justified lines to Typst's optimized breaker.
    pub word_compatibility_mode: Option<WordCompatibilityMode>,
    /// How to lay out ordinary spaces after the last word of a line.
    /// `Some` for a Word document. Other formats keep their own spacing.
    pub word_trailing_spaces: Option<WordTrailingSpaces>,
    /// The language body text is written in, from the source's own defaults.
    /// `None` when the source states none — always for a workbook, which has
    /// no document language.
    pub default_language: Option<DocumentLanguage>,
    /// Whether conversion enables automatic hyphenation, read from DOCX
    /// `w:autoHyphenation`. PPTX and XLSX leave this disabled.
    pub hyphenates_automatically: bool,
}

/// Compatibility options for trailing spaces in a Word document.
/// Typst may still discard a single literal space at the end of a line.
#[derive(Debug, Clone, Copy, Default, PartialEq, Eq)]
pub struct WordTrailingSpaces {
    /// Skip DOCX trimming for all trailing spaces (`w:wrapTrailSpaces`).
    pub wrap: bool,
    /// Skip DOCX trimming for underlined spaces (`w:ulTrailSpace`).
    pub underline: bool,
}

/// A document language in the form Typst's `text(lang:, region:)` takes:
/// an ISO 639 language code and an optional ISO 3166-1 alpha-2 region.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct DocumentLanguage {
    /// Lowercase ISO 639 code, e.g. `da`.
    pub language: String,
    /// Uppercase ISO 3166-1 alpha-2 code, e.g. `DK`.
    pub region: Option<String>,
}

impl DocumentLanguage {
    /// Read the BCP 47 tag Office writes (`w:lang/@w:val`, `a:rPr/@lang`),
    /// such as `da-DK`.
    ///
    /// Returns `None` for a tag Typst would reject as a language: Word's
    /// `x-none` ("no proofing language") and anything whose primary subtag is
    /// not two or three letters. A script subtag (`sr-Latn-RS`) is skipped, and
    /// a region Typst cannot take — a numeric UN M.49 area such as `es-419` —
    /// is dropped while the language is kept.
    pub fn from_office_tag(tag: &str) -> Option<Self> {
        let mut subtags = tag.split(['-', '_']);
        let primary: &str = subtags.next()?;
        let is_language_code: bool =
            (2..=3).contains(&primary.len()) && primary.chars().all(|ch| ch.is_ascii_alphabetic());
        if !is_language_code {
            return None;
        }
        let region: Option<String> = subtags
            .find(|subtag| subtag.len() != 4)
            .filter(|subtag| subtag.len() == 2 && subtag.chars().all(|ch| ch.is_ascii_alphabetic()))
            .map(str::to_ascii_uppercase);
        Some(Self {
            language: primary.to_ascii_lowercase(),
            region,
        })
    }
}

/// A named style that can be referenced by paragraphs/runs.
#[derive(Debug, Clone)]
pub struct NamedStyle {
    pub id: String,
    pub name: String,
    pub paragraph: Option<ParagraphStyle>,
    pub text: Option<TextStyle>,
}

/// Resolved page-break constraints for a paragraph in the body flow.
#[derive(Debug, Clone, Copy, Default, PartialEq, Eq)]
pub struct ParagraphPagination {
    /// Keep the end of this paragraph with the following content.
    pub keep_next: bool,
    /// Move to a fresh page before splitting the paragraph.
    pub keep_lines: bool,
    /// Allow one line on either side of a break (Word's widow control is off).
    pub allow_single_lines: bool,
}

/// Paragraph-level formatting.
#[derive(Debug, Clone, Default)]
pub struct ParagraphStyle {
    pub pagination: ParagraphPagination,
    pub alignment: Option<Alignment>,
    /// Word's `w:wordWrap`: whether a Hangul line breaks between eojeol
    /// (`Some(true)`) or at any syllable (`Some(false)`). `None` leaves the
    /// choice to the renderer's default, which is word-level for a
    /// non-justified paragraph. The property overrides the style chain, so it
    /// cannot be inferred from `pStyle` (issue #730).
    pub word_wrap: Option<bool>,
    /// Word's `w:snapToGrid`: whether the lines follow the section's document
    /// grid. `None` means they do.
    pub snap_to_grid: Option<bool>,
    pub indent_left: Option<f64>,
    pub indent_right: Option<f64>,
    pub indent_first_line: Option<f64>,
    /// How far, in points, the shading and the borders of a paragraph fragment start left of
    /// its lines, because the first line that hangs out there is in an earlier fragment.
    pub frame_hanging: f64,
    /// This paragraph fragment follows a hard break in its source paragraph.
    /// Typst uses the marker for continuation-specific layout behavior.
    pub starts_after_layout_break: bool,
    /// The line breaks in the runs' text that resume the next line below
    /// the floating objects beside it (`w:br w:clear`), in text order.
    pub clearing_breaks: Box<[ClearingBreak]>,
    /// Leading runs carry a list label, number or bullet, and its separator inside the
    /// paragraph frame.
    pub has_inline_list_number: bool,
    /// Resolved numbering suffix; absent for generic list paragraphs.
    pub numbering_suffix: Option<ListMarkerSuffix>,
    pub line_spacing: Option<LineSpacing>,
    /// Font-relative top and bottom edges used to size each text line.
    ///
    /// This is distinct from line spacing: it describes the line's intrinsic
    /// ascent/descent, while `line_spacing` controls the distance between
    /// consecutive lines.
    pub line_box: Option<LineBox>,
    pub space_before: Option<f64>,
    pub space_after: Option<f64>,
    /// The `w:after` of an empty section mark that ends the previous section
    /// without a line of its own, on the first paragraph of the continuous
    /// section after it. Word adds only the part of `space_before` beyond it
    /// to the previous paragraph's whole after-gap (issue #2232).
    pub section_mark_after: Option<f64>,
    /// The paragraph opens a continuous section, and keeps its `space_before`
    /// at the top of the next page when it does not fit on the current one,
    /// as Word's export of docxide-pdf's `cont-first-text-overflow` shows
    /// (issue #2255). The renderer sets it.
    pub keeps_space_before_at_page_top: bool,
    /// Decoration-only portion of before-spacing suppressed at a later page top.
    pub decoration_before_spacing: Option<f64>,
    /// DrawingML paragraph spacing stated as a fraction of the paragraph's
    /// plain 1.2em line advance. PPTX parsing resolves this transient value to
    /// `space_before` after run sizes and saved autofit scaling are known.
    pub space_before_percent: Option<f64>,
    /// DrawingML counterpart of `space_before_percent` for the gap following
    /// the paragraph. It is likewise resolved to points before rendering.
    pub space_after_percent: Option<f64>,
    /// Heading level (1 = H1, 2 = H2, ..., 6 = H6). When set, the paragraph
    /// is emitted as a Typst `#heading` element for proper PDF structure tagging.
    pub heading_level: Option<u8>,
    /// Text direction for bidirectional rendering (RTL for Arabic/Hebrew).
    pub direction: Option<TextDirection>,
    /// Custom tab stop positions for this paragraph.
    pub tab_stops: Option<Vec<TabStop>>,
    /// Paragraph-specific default tab interval in points. DrawingML paragraph
    /// and inherited list-level `@defTabSz` values override the renderer fallback.
    pub default_tab_stop_pt: Option<f64>,
    /// Paragraph-wide shading fill (`w:pPr/w:shd`), painted behind the full
    /// paragraph width like Word's code-block backgrounds.
    pub background: Option<Color>,
    /// Paragraph borders (`w:pPr/w:pBdr`), drawn around the full paragraph
    /// width like Word's heading rules and letterhead frames. Boxed to keep
    /// paragraph-carrying enum variants compact.
    pub border: Option<Box<super::elements::CellBorder>>,
    /// Each border side's `w:space`, in points: the gap Word leaves between
    /// the paragraph text and that rule. `None` when the paragraph has no
    /// border at all; a present border with no `w:space` yields zeros, which
    /// is the attribute's own default (issue #520). Boxed for the same reason
    /// `border` is — four more `f64` inline push the paragraph-carrying enum
    /// variants past clippy's size threshold.
    pub border_space: Option<Box<super::elements::Insets>>,
    /// A VML horizontal rule that is the paragraph's only content, drawn at the
    /// bottom of its line outside table cells (issue #2251). Boxed for the
    /// same reason `border` is.
    pub horizontal_rule: Option<Box<HorizontalRule>>,
    /// A header or footer paragraph whose only content was drawings Word
    /// places against the page or its margins, which the story draws at
    /// their anchors: the paragraph is still a line of its mark (issue #2327).
    pub holds_anchored_drawing: bool,
    /// The font family of the paragraph mark — the empty run PowerPoint keeps
    /// after the last character, written as `<a:endParaRPr>`.
    ///
    /// It carries no glyph, but its font shares the final physical line's
    /// 1.2em box. For an unwrapped paragraph this is its only line; earlier
    /// wrapped lines use their text fonts alone (#1177).
    ///
    /// Which face that is turns on whether the element is written at all. A
    /// mark that is **present** but names no typeface inherits the run
    /// properties the paragraph resolved, ending at the theme's minor Latin
    /// font, and changes that final line's proportions (#1176). An **absent**
    /// mark uses a face from the runs if there are any (#1645). A paragraph
    /// with no runs keeps the inherited or theme face for its blank line.
    /// See `pptx_paragraph_mark_font_family` for the native probes that
    /// separate the two. `None` for a format whose line box does not work that
    /// way, or a paragraph whose mark resolves to no family at all.
    pub paragraph_mark_font_family: Option<Box<str>>,
    /// Resolved formatting of a paragraph mark that needs a line of its own.
    ///
    /// Word sizes an empty paragraph and a last line that holds only tabs from
    /// the mark; PowerPoint uses it to size an empty paragraph and the final
    /// empty line after a hard break. In all of them no run gives a codegen the
    /// height of that line, so the resolved formatting has to travel from the
    /// parser (issues #1700, #1917).
    ///
    /// Boxed for the same reason `border` is: `TextStyle` inline would push
    /// the paragraph-carrying enum variants past clippy's size threshold.
    /// `None` when visible runs size the paragraph or the format does not use
    /// its mark to size a blank line.
    pub paragraph_mark_text_style: Option<Box<TextStyle>>,
    /// Formatting a numbered paragraph's list label takes before its level's
    /// own run properties.
    ///
    /// Word formats the label with the paragraph mark's run properties,
    /// resolved over the paragraph style and document defaults, whatever the
    /// item's runs state (issue #2337). A label drawn in the line, as in a
    /// table cell or a text box, takes it, number or bullet. In a list the
    /// renderer formats numbers with it; bullets keep the formatting their
    /// runs share until a native probe settles which mark properties Word
    /// gives them. Boxed as
    /// `paragraph_mark_text_style` is. `None` for a paragraph without Word
    /// numbering, and for a format whose labels take the item's run
    /// formatting.
    pub numbering_label_style: Option<Box<TextStyle>>,
    /// The glyphs a worksheet cell's selected number-format section reserves
    /// space for without painting them — e.g. the `)` a `_)`-padded positive
    /// section holds room for beside a parenthesised negative section.
    ///
    /// Right alignment must seat the visible text left of this reserve's own
    /// rounded advance, the same way it already seats a right-aligned line
    /// left of its final glyph's rounding noise (issue #1631). `None` for a
    /// cell whose selected section reserves nothing, a non-worksheet
    /// paragraph, or a cell already replaced with overflow hashes.
    pub sheet_number_format_reserved_glyphs: Option<Box<str>>,
    /// A left-aligned accounting-format prefix whose numeric value remains
    /// right-aligned across the cell (issue #1969). The string contains the
    /// glyphs whose hidden advance precedes that prefix; `Some("")` still
    /// selects the split layout when no leading glyph is reserved.
    pub sheet_number_format_accounting_leading_reserved_glyphs: Option<Box<str>>,
}

/// Word's *Insert > Horizontal Line*: a VML `v:rect` with `o:hr="t"`.
#[derive(Debug, Clone, Copy, PartialEq)]
pub struct HorizontalRule {
    pub width: HorizontalRuleWidth,
    /// The rule's height in points, from its `style`.
    pub height: f64,
    /// Where a rule narrower than its paragraph sits (`o:hralign`).
    pub alignment: Alignment,
    pub paint: HorizontalRulePaint,
}

/// How wide a horizontal rule is.
#[derive(Debug, Clone, Copy, PartialEq)]
pub enum HorizontalRuleWidth {
    /// A fraction of the paragraph's width between its indents: `o:hrpct` in
    /// tenths of a percent, or the whole width when the attribute is absent
    /// and the `style` width is Word's unitless `0`.
    Fraction(f64),
    /// The `style` width in points, which Word uses only with `o:hrpct="0"`.
    Points(f64),
}

/// How a horizontal rule is painted.
#[derive(Debug, Clone, Copy, PartialEq)]
pub enum HorizontalRulePaint {
    /// Word's default shaded rule, which ignores `fillcolor`.
    Shaded,
    /// `o:hrnoshade="t"`: a solid bar in the rule's `fillcolor`.
    Solid(Color),
}

/// A custom tab stop definition.
#[derive(Debug, Clone, Copy, PartialEq)]
pub struct TabStop {
    /// Position in points from the paragraph's rendered text origin. Parsers
    /// normalize format-specific coordinate origins before storing the stop.
    pub position: f64,
    /// Alignment of text at this tab stop.
    pub alignment: TabAlignment,
    /// Leader character filling the space before this tab stop.
    pub leader: TabLeader,
}

/// Tab stop alignment type.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
pub enum TabAlignment {
    #[default]
    Left,
    Center,
    Right,
    Decimal,
}

/// Leader character for a tab stop.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
pub enum TabLeader {
    #[default]
    None,
    Dot,
    Hyphen,
    Underscore,
}

/// A line break that resumes the next line past the floating objects beside
/// it, as a `w:br` with `w:clear` does.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct ClearingBreak {
    /// Which `'\n'` of the paragraph's run text this is, counting from zero
    /// across all its runs.
    pub line_break: usize,
    pub clear: BreakClear,
}

/// Which side of the line a clearing break needs free of floating objects
/// (ECMA-376 `ST_BrClear`; `none` is a plain line break).
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum BreakClear {
    Left,
    Right,
    All,
}

/// Text direction for bidirectional (BiDi) rendering.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum TextDirection {
    /// Left-to-right (default for Latin, CJK scripts).
    Ltr,
    /// Right-to-left (Arabic, Hebrew scripts).
    Rtl,
}

/// Text alignment.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum Alignment {
    Left,
    Center,
    Right,
    Justify,
}

/// Line spacing specification.
#[derive(Debug, Clone, Copy)]
pub enum LineSpacing {
    /// Multiplier (e.g. 1.0 = single, 1.5, 2.0 = double).
    Proportional(f64),
    /// Exact spacing in points.
    Exact(f64),
    /// A minimum line height in points (`w:lineRule="atLeast"`): a face whose
    /// natural line is taller keeps it, and a lower line gets the difference
    /// above its baseline.
    AtLeast(f64),
}

/// Font-relative line box metrics.
#[derive(Debug, Clone, Copy, PartialEq)]
pub struct LineBox {
    /// Distance above the baseline, in em units.
    pub ascent_em: f64,
    /// Distance below the baseline, in em units.
    pub descent_em: f64,
}

/// A run's vertical displacement as a fraction of its own font size.
/// Positive values raise the run; negative values lower it.
#[derive(Debug, Clone, Copy, PartialEq)]
pub struct BaselineShiftEm(pub f64);

/// Vertical alignment for superscript/subscript text.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum VerticalTextAlign {
    Superscript,
    Subscript,
}

/// Whether the source format asks for OpenType pair kerning, and from which
/// size up.
///
/// This is not a boolean in either Office format. Word's `w:kern`
/// (ECMA-376 §17.3.2.15) and PowerPoint's `a:rPr/@kern` both carry a *size
/// threshold*: pair kerning is applied only to text at or above that point
/// size. Word states it in half-points, PowerPoint in hundredths of a point;
/// both are normalised to points here so the IR carries one unit.
#[derive(Debug, Clone, Copy, PartialEq)]
pub enum PairKerning {
    /// The application never kerns this run — its threshold is zero, which
    /// Word writes as `w:kern w:val="0"`, or the document states no threshold
    /// at all, which is Word's own default. Absence resolves to this only at
    /// the `w:docDefaults` level; below it, absence is inheritance and leaves
    /// the whole decision `None`.
    Never,
    /// The application kerns this run only when its size reaches this many
    /// points.
    AtOrAbovePt(f64),
}

/// The size a run is laid out at when it states none of its own. Word's
/// `w:docDefaults` ships 10pt, and a threshold comparison needs *some* size to
/// answer; a run whose size is unknown is body text, which sits below every
/// threshold a document realistically states.
const UNSTATED_FONT_SIZE_PT: f64 = 10.0;

impl PairKerning {
    /// The model for a threshold the source states in points.
    ///
    /// A stated zero is the format's way of writing "never kern this" — Word
    /// spells it `w:kern w:val="0"`, DrawingML `kern="0"` — and is a decision,
    /// not a threshold every size clears.
    pub fn from_threshold_pt(threshold_pt: f64) -> Self {
        if threshold_pt > 0.0 {
            PairKerning::AtOrAbovePt(threshold_pt)
        } else {
            PairKerning::Never
        }
    }

    /// Whether kerning applies to a run set at `font_size_pt`.
    ///
    /// The comparison is inclusive: Word kerns text *at* the threshold, so a
    /// 14pt run under `w:kern w:val="28"` (= 14pt) is kerned.
    pub fn applies_at(self, font_size_pt: Option<f64>) -> bool {
        match self {
            PairKerning::Never => false,
            PairKerning::AtOrAbovePt(threshold_pt) => {
                font_size_pt.unwrap_or(UNSTATED_FONT_SIZE_PT) >= threshold_pt
            }
        }
    }
}

/// The OpenType ligature classes a run is shaped with.
///
/// Word states them per run in `w14:ligatures`, a Word 2010 extension whose
/// `ST_Ligatures` values name any combination of standard (`liga`),
/// contextual (`clig`), historical (`hlig`) and discretional (`dlig`)
/// ligatures, or `none`. A document that states nothing gets none at all,
/// which is not the shaping engine's own default of standard and contextual
/// ligatures on (issue #2205).
#[derive(Debug, Clone, Copy, Default, PartialEq, Eq)]
pub struct Ligatures {
    /// `liga`: the `fi`, `fl` and `ffi` forms a face substitutes by default.
    pub standard: bool,
    /// `clig`: ligatures a face substitutes only in context.
    pub contextual: bool,
    /// `hlig`: archaic forms such as a long-s ligature.
    pub historical: bool,
    /// `dlig`: decorative forms such as `ct` and `st`.
    pub discretional: bool,
}

impl Ligatures {
    /// No ligature of any class, which is what Word draws for a document that
    /// states none.
    pub const NONE: Ligatures = Ligatures {
        standard: false,
        contextual: false,
        historical: false,
        discretional: false,
    };
}

/// Character-level formatting.
#[derive(Debug, Clone, Default, PartialEq)]
pub struct TextStyle {
    pub font_family: Option<String>,
    /// The family Word shapes East Asian codepoints with, which is a different
    /// face from the one it shapes Latin with in the same run. It is the theme
    /// font of `w:rFonts w:eastAsiaTheme`, or the font of `w:eastAsia` where
    /// that names none (issue #2935). Kept beside `font_family` rather than
    /// folded into it, because a run states both and needs both (issue #575).
    pub east_asian_font_family: Option<String>,
    pub font_size: Option<f64>,
    /// Baseline-relative line edges for this run, independently of paragraph leading.
    /// With both edges zero the run takes no room in the height of its line.
    pub line_box: Option<LineBox>,
    pub bold: Option<bool>,
    pub italic: Option<bool>,
    pub underline: Option<bool>,
    pub strikethrough: Option<bool>,
    pub color: Option<Color>,
    /// Opacity `color` is composited at, 0.0 (invisible) to 1.0 (opaque).
    ///
    /// DrawingML states it as `<a:alpha>` inside the run's `a:solidFill`
    /// colour, and PowerPoint composites the ink at exactly that fraction: the
    /// sensitivity footer a slide master stamps at `val="50000"` prints as a
    /// half-tone of whatever sits behind it, not as solid ink (issue #1121).
    /// `None` means the run states no alpha, which is fully opaque. Kept beside
    /// `color` rather than folded into it, because the composite depends on the
    /// backdrop, which the parser cannot see.
    pub color_alpha: Option<f64>,
    /// Text highlight background color.
    pub highlight: Option<Color>,
    /// The fill behind the text of a DOCX run (`w:rPr/w:shd`), which a `highlight` covers.
    /// The two are apart because only a shading counts for the automatic text color.
    pub shading: Option<Color>,
    /// Superscript or subscript vertical alignment.
    pub vertical_align: Option<VerticalTextAlign>,
    /// Font-relative baseline displacement without automatic glyph scaling.
    pub baseline_shift: Option<BaselineShiftEm>,
    /// How far above its line Word prints the run, in points, below zero for a lowered one
    /// (`w:position`). Unlike a `baseline_shift` it makes the line higher, and it adds to a
    /// `vertical_align`.
    pub raise_pt: Option<f64>,
    /// All caps: render text in uppercase.
    pub all_caps: Option<bool>,
    /// Small caps: render lowercase letters as smaller uppercase.
    pub small_caps: Option<bool>,
    /// Character spacing (letter spacing / tracking) in points.
    ///
    /// A non-zero value always switches ligatures off — a ligature swallows
    /// the inter-glyph spacing this field states (issue #684). It switches
    /// pair kerning off too, but only where `pair_kerning` leaves the question
    /// open or the run's declared face is unavailable, because a substituted
    /// face's pairs are not the ones the document was set in (issue #864). A
    /// run that states its own threshold and reaches its real face keeps that
    /// answer: PowerPoint tracks and kerns the same title (issue #1073).
    pub letter_spacing: Option<f64>,
    /// Whether the source application kerns this run, and from which size up.
    ///
    /// `None` means the format states nothing about kerning, so this field
    /// alone leaves the renderer's own default standing; XLSX never states it,
    /// and DOCX (issue #628) and PPTX (issue #1073) both do. It is not the
    /// only input to the decision: where it is `None`, or where the run's
    /// declared face is unavailable and so a substitute is carrying the text,
    /// a non-zero `letter_spacing` switches kerning off regardless — except
    /// under the RTL shaping exemption (issue #864).
    pub pair_kerning: Option<PairKerning>,
    /// The ligature classes the source application draws in this run.
    ///
    /// `None` means the format states nothing, so the renderer's default
    /// stands: XLSX never states it, and a PowerPoint slide switches standard
    /// ligatures off for the whole document instead (issue #1058). DOCX always
    /// resolves it, because Word's unstated answer is `Ligatures::NONE`
    /// (issue #2205). A non-zero `letter_spacing` still switches every class
    /// off (issue #684).
    pub ligatures: Option<Ligatures>,
}

impl TextStyle {
    /// The color of the box behind the text.
    pub(crate) fn text_background(&self) -> Option<Color> {
        self.highlight.or(self.shading)
    }

    /// Merge fields from `other` into `self`. For each field, if `other` has
    /// `Some(value)`, it overwrites `self`'s value. Fields that are `None` in
    /// `other` are left unchanged.
    pub fn merge_from(&mut self, other: &TextStyle) {
        if other.font_family.is_some() {
            self.font_family = other.font_family.clone();
        }
        if other.east_asian_font_family.is_some() {
            self.east_asian_font_family = other.east_asian_font_family.clone();
        }
        if other.font_size.is_some() {
            self.font_size = other.font_size;
        }
        if other.line_box.is_some() {
            self.line_box = other.line_box;
        }
        if other.bold.is_some() {
            self.bold = other.bold;
        }
        if other.italic.is_some() {
            self.italic = other.italic;
        }
        if other.underline.is_some() {
            self.underline = other.underline;
        }
        if other.strikethrough.is_some() {
            self.strikethrough = other.strikethrough;
        }
        // The alpha travels with the colour it applies to: a run that states
        // its own opaque fill must not keep the half-opacity of the level it
        // inherits from (issue #1121).
        if other.color.is_some() {
            self.color = other.color;
            self.color_alpha = other.color_alpha;
        }
        if other.highlight.is_some() {
            self.highlight = other.highlight;
        }
        if other.shading.is_some() {
            self.shading = other.shading;
        }
        if other.vertical_align.is_some() {
            self.vertical_align = other.vertical_align;
        }
        if other.baseline_shift.is_some() {
            self.baseline_shift = other.baseline_shift;
        }
        if other.raise_pt.is_some() {
            self.raise_pt = other.raise_pt;
        }
        if other.all_caps.is_some() {
            self.all_caps = other.all_caps;
        }
        if other.small_caps.is_some() {
            self.small_caps = other.small_caps;
        }
        if other.letter_spacing.is_some() {
            self.letter_spacing = other.letter_spacing;
        }
        if other.pair_kerning.is_some() {
            self.pair_kerning = other.pair_kerning;
        }
        if other.ligatures.is_some() {
            self.ligatures = other.ligatures;
        }
    }
}

impl ParagraphStyle {
    /// Merge inheritable paragraph formatting fields from `other` into `self`.
    /// For each field, `Some(value)` overwrites `self`; `None` leaves it
    /// unchanged. Worksheet-only number-format annotations are not inherited.
    pub fn merge_from(&mut self, other: &ParagraphStyle) {
        if other.alignment.is_some() {
            self.alignment = other.alignment;
        }
        if other.word_wrap.is_some() {
            self.word_wrap = other.word_wrap;
        }
        if other.snap_to_grid.is_some() {
            self.snap_to_grid = other.snap_to_grid;
        }
        if other.indent_left.is_some() {
            self.indent_left = other.indent_left;
        }
        if other.indent_right.is_some() {
            self.indent_right = other.indent_right;
        }
        if other.indent_first_line.is_some() {
            self.indent_first_line = other.indent_first_line;
        }
        if other.line_spacing.is_some() {
            self.line_spacing = other.line_spacing;
        }
        if other.line_box.is_some() {
            self.line_box = other.line_box;
        }
        if other.space_before.is_some() {
            self.space_before = other.space_before;
            self.space_before_percent = None;
        } else if other.space_before_percent.is_some() {
            self.space_before = None;
            self.space_before_percent = other.space_before_percent;
        }
        if other.space_after.is_some() {
            self.space_after = other.space_after;
            self.space_after_percent = None;
        } else if other.space_after_percent.is_some() {
            self.space_after = None;
            self.space_after_percent = other.space_after_percent;
        }
        if other.heading_level.is_some() {
            self.heading_level = other.heading_level;
        }
        if other.direction.is_some() {
            self.direction = other.direction;
        }
        if other.tab_stops.is_some() {
            self.tab_stops = other.tab_stops.clone();
        }
        if other.default_tab_stop_pt.is_some() {
            self.default_tab_stop_pt = other.default_tab_stop_pt;
        }
        if other.background.is_some() {
            self.background = other.background;
        }
        if other.border.is_some() {
            self.border = other.border.clone();
        }
    }
}

/// RGB color.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct Color {
    pub r: u8,
    pub g: u8,
    pub b: u8,
}

impl Color {
    /// Create a color from RGB components.
    pub fn new(r: u8, g: u8, b: u8) -> Self {
        Self { r, g, b }
    }

    /// Black (`#000000`).
    pub fn black() -> Self {
        Self { r: 0, g: 0, b: 0 }
    }

    /// White (`#FFFFFF`).
    pub fn white() -> Self {
        Self {
            r: 255,
            g: 255,
            b: 255,
        }
    }
}

#[cfg(test)]
#[path = "style_tests.rs"]
mod tests;

/// Separator after a source list marker.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum ListMarkerSuffix {
    Tab,
    Space,
    Nothing,
}
