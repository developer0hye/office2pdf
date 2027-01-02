use std::collections::BTreeMap;

use super::style::{Alignment, Color, ParagraphStyle, TabLeader, TextStyle};

/// Header or footer content for flow pages and worksheets.
#[derive(Debug, Clone, Default)]
pub struct HeaderFooter {
    pub paragraphs: Vec<HeaderFooterParagraph>,
    /// Distance in points from the page edge, when the source states one.
    pub distance_from_edge: Option<f64>,
    /// Whether the body keeps its margin on this story's side of the page even
    /// where the story reaches past it, so that the two may overlap. A flow page's
    /// margin otherwise grows to hold the story (issue #2871).
    pub body_keeps_margin: bool,
    /// Print scale of a worksheet header/footer's horizontal coordinate box,
    /// from an explicit percentage or page fitting. `None` for flow-page
    /// stories and sheets whose story is not scaled.
    pub sheet_print_scale: Option<f64>,
    /// Drawing shapes, tables and anchored pictures placed in the page
    /// overlay. Shapes may be relative to the page, its margins or a
    /// header/footer paragraph; a decorative header banner carries no text (issue #961). A table with
    /// a [`HeaderFooterShape::story_position`] is drawn there too, but between
    /// the story's paragraphs.
    pub shapes: Vec<HeaderFooterShape>,
}

/// An element a header or footer story draws in the page overlay: a drawing,
/// a picture or a table, which may still sit in the story's flow
/// ([`Self::story_position`]).
#[derive(Debug, Clone)]
pub struct HeaderFooterShape {
    pub content: HeaderFooterShapeContent,
    pub frame: HeaderFooterFrame,
    /// On-page size in points. Drawings use `wp:extent` with supported
    /// relative text box dimensions resolved for this section. Pictures use the
    /// image size and tables use converted column widths and row heights.
    pub width: f64,
    pub height: f64,
    /// Drawing-shape and picture z-order from `<wp:anchor behindDoc="1">`,
    /// among the header/footer elements themselves. Word paints all of them
    /// behind the main story, whatever this says (issue #2691).
    pub behind_text: bool,
    /// How many of [`HeaderFooter::paragraphs`] stand above this table in the
    /// story's text flow: a top-level `w:tbl` that no `w:tblpPr` positions,
    /// whose rows Word stacks with the story's paragraphs (issue #2411).
    /// `None` for drawings and positioned tables.
    pub story_position: Option<usize>,
}

/// Content drawn in a header/footer's page overlay.
#[derive(Debug, Clone)]
pub enum HeaderFooterShapeContent {
    Shape(Shape),
    /// A floating `w:tbl` from a header/footer part.
    Table(Table),
    /// A `wp:anchor` picture positioned against the page or its margins,
    /// which Word draws there rather than in the story's flow (issue #2327).
    Picture(HeaderFooterPicture),
    /// An anchored drawing group's children, or the contents of a text box
    /// that holds a table. A text box of paragraphs alone gives each one a
    /// [`HeaderFooterParagraph::frame`]. The box's own fill and outline are
    /// a separate [`Self::Shape`].
    TextBox(HeaderFooterTextBox),
}

/// A header or footer frame laid out with the body block renderer.
#[derive(Debug, Clone)]
pub struct HeaderFooterTextBox {
    pub content: Vec<Block>,
    /// `wps:bodyPr` insets in points, zero for a drawing group.
    pub padding: Insets,
    pub vertical_align: TextBoxVerticalAlign,
}

/// A header or footer picture drawn at its anchor, and how the story's text
/// makes room for it.
#[derive(Debug, Clone)]
pub struct HeaderFooterPicture {
    pub image: ImageData,
    /// The anchor's `wp:wrap*` element; [`WrapMode::Behind`] for
    /// `behindDoc="1"`.
    pub wrap_mode: WrapMode,
    /// `wp:anchor/@distT`, `@distR`, `@distB` and `@distL` in points: the
    /// space text keeps from the picture.
    pub wrap_distance: Insets,
}

/// A paragraph within a header or footer.
#[derive(Debug, Clone)]
pub struct HeaderFooterParagraph {
    pub style: ParagraphStyle,
    pub elements: Vec<HFInline>,
    pub border: Option<CellBorder>,
    /// `w:pBdr` per-side `w:space` offsets in points, which set the gap Word
    /// leaves between the paragraph text and each rule.
    pub border_space: Option<Insets>,
    pub frame: Option<HeaderFooterFrame>,
    /// Whether Excel draws this worksheet header/footer section through its
    /// rich-text path, which seats the text one point lower — and a left
    /// section one point further left — than a section drawn as one uniform
    /// run (issues #1552, #1728).
    ///
    /// Set for a section that changes face, size or colour partway through
    /// its text, or that breaks a line; shared by every paragraph (line) of
    /// that section. Always `false` for a flow-page story.
    pub sheet_section_is_rich: bool,
}

/// Where a header/footer paragraph frame or overlay element is positioned,
/// relative to the page, its margins or a story paragraph.
#[derive(Debug, Clone, PartialEq)]
pub struct HeaderFooterFrame {
    pub x: Option<f64>,
    pub y: Option<f64>,
    pub width: Option<f64>,
    pub height: Option<f64>,
    pub horizontal_anchor: FrameAnchor,
    pub vertical_anchor: FrameAnchor,
    /// `<wp:align>` in place of an offset, resolved against the anchor's
    /// reference frame at render time because the parser does not know the
    /// page size. `None` means the offset above states the position
    /// (issue #847).
    pub horizontal_align: Option<FrameAlign>,
    pub vertical_align: Option<FrameAlign>,
    /// The text box's own left/right/top padding in points, applied *after* the
    /// alignment above resolves — the alignment pins the box, the padding sits
    /// inside it. Zero for a `w:framePr` frame, which has no padding of its
    /// own (issue #847).
    pub inset_left: f64,
    pub inset_right: f64,
    pub inset_top: f64,
    /// Paragraph frames use the height in points left after vertical insets.
    /// For `HeaderFooterShapeContent::TextBox`, `Some` enables clipping
    /// and the shape supplies its own height and padding.
    pub text_clip_height: Option<f64>,
    /// Gap from the reference bottom for a bottom-aligned paragraph frame
    /// (issue #847). An unclipped frame grows upward from that gap. A fixed
    /// frame aligns fitting text to the bottom of its text area and starts
    /// overflowing text at the top (issue #2964).
    pub bottom_offset: Option<f64>,
    /// Whether the box's paragraph wraps inside it. `<a:bodyPr wrap="none">`
    /// says it does not: the line stays whole and hangs out of the text column,
    /// which the same element's `horzOverflow="overflow"` then permits
    /// (issue #967). True for everything else, including a `w:framePr` frame.
    pub wraps_text: bool,
    /// The story paragraph whose run holds the drawing this frame places,
    /// which a [`FrameAnchor::Text`] position is measured from. Word lays such
    /// a drawing out beside the story, so its text never takes one of the
    /// story's lines (issue #2852). `None` for a `w:framePr` frame, which is a
    /// story paragraph itself, and for a table or a picture.
    pub anchor_paragraph_index: Option<usize>,
}

/// Which edge of the reference frame a `<wp:align>` pins a shape to.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum FrameAlign {
    Start,
    Center,
    End,
    /// The edge at the binding: `Start` on a page with an odd number, `End` on one with an
    /// even number.
    Inside,
    /// The edge away from the binding.
    Outside,
}

impl FrameAlign {
    /// The edge this names on a page with an odd or an even number.
    pub(crate) fn on_page(self, is_odd: bool) -> Self {
        match self {
            Self::Inside if is_odd => Self::Start,
            Self::Inside => Self::End,
            Self::Outside if is_odd => Self::End,
            Self::Outside => Self::Start,
            edge => edge,
        }
    }
}

#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
pub enum FrameAnchor {
    Page,
    /// The area between the page's margins.
    Margin,
    /// The page margin before that area: `leftMargin` or `topMargin`.
    LeadingMargin,
    /// The page margin after it: `rightMargin` or `bottomMargin`.
    TrailingMargin,
    /// The page margin at the binding: the leading one on a page with an odd number, the
    /// trailing one on a page with an even number.
    InsideMargin,
    /// The page margin away from the binding.
    OutsideMargin,
    #[default]
    Text,
}

impl FrameAnchor {
    /// The reference this names on a page with an odd or an even number.
    pub(crate) fn on_page(self, is_odd: bool) -> Self {
        match self {
            Self::InsideMargin if is_odd => Self::LeadingMargin,
            Self::InsideMargin => Self::TrailingMargin,
            Self::OutsideMargin if is_odd => Self::TrailingMargin,
            Self::OutsideMargin => Self::LeadingMargin,
            reference => reference,
        }
    }

    /// Where on the page this reference starts along one axis and how long it
    /// is, in points. [`Self::Text`] takes the area between the margins; a
    /// caller that knows its column or paragraph measures from that instead.
    /// The page has an odd number unless [`Self::on_page`] settled it before.
    pub(crate) fn page_span(
        self,
        page_extent: f64,
        leading_margin: f64,
        trailing_margin: f64,
    ) -> (f64, f64) {
        match self {
            Self::Page => (0.0, page_extent),
            Self::Margin | Self::Text => (
                leading_margin,
                (page_extent - leading_margin - trailing_margin).max(0.0),
            ),
            Self::LeadingMargin | Self::InsideMargin => (0.0, leading_margin),
            Self::TrailingMargin | Self::OutsideMargin => {
                (page_extent - trailing_margin, trailing_margin)
            }
        }
    }
}

/// A position-relative tab (`w:ptab`) inside header/footer content.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct PositionedTab {
    pub alignment: PositionedTabAlignment,
    pub relative_to: PositionedTabRelativeTo,
    pub leader: TabLeader,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
pub enum PositionedTabAlignment {
    Center,
    #[default]
    Left,
    Right,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
pub enum PositionedTabRelativeTo {
    Indent,
    #[default]
    Margin,
}

/// An inline element within a header or footer paragraph.
#[derive(Debug, Clone)]
pub enum HFInline {
    /// A styled run, including a picture or drawing group in [`Run::inline_box`].
    Run(Run),
    /// A picture without a box on its line: one whose anchor could not be placed, or one
    /// without a stated size. Any other inline picture is a [`HFInline::Run`] with a
    /// [`Run::inline_box`].
    Image(ImageData),
    /// Current page number field, carrying the run properties of the `w:r`
    /// that holds it so the number matches the surrounding literals.
    PageNumber(TextStyle),
    /// Total page count. Like [`Self::PageNumber`], the field carries its text style.
    TotalPages(TextStyle),
    /// Alignment tab positioned relative to the paragraph indent or page margin.
    PositionedTab(PositionedTab),
}

impl HFInline {
    /// Whether Word counts the element in the height of a line that holds text
    /// ([`Run::counts_in_line_height`]).
    pub(crate) fn counts_in_line_height(&self) -> bool {
        match self {
            Self::Run(run) => run.counts_in_line_height(),
            Self::PositionedTab(_) => false,
            Self::Image(_) | Self::PageNumber(_) | Self::TotalPages(_) => true,
        }
    }
}

/// Block-level content elements.
#[derive(Debug, Clone)]
pub enum Block {
    Paragraph(Paragraph),
    Table(Table),
    /// A Word table positioned by `w:tblpPr`, outside the document's text flow.
    FloatingTable(Box<FloatingTable>),
    /// Body paragraphs Word lifts out of the text flow into a `w:framePr`
    /// frame.
    TextFrame(Box<TextFrame>),
    Image(ImageData),
    /// Consecutive inline images from one flow paragraph.
    InlineImages(Vec<ImageData>),
    FloatingImage(FloatingImage),
    FloatingTextBox(FloatingTextBox),
    FloatingShape(FloatingShape),
    /// Cached DrawingML artwork that occupies one document-flow frame.
    DrawingGroup(Box<DrawingGroup>),
    List(List),
    MathEquation(MathEquation),
    /// Boxed for the same reason [`super::document::FixedElementKind::Chart`]
    /// is: `Chart` is much the largest variant, and carrying it inline made
    /// every `Block` of every flow page pay for it (clippy's
    /// `large_enum_variant`).
    Chart(Box<Chart>),
    /// A `TOC` field's result, computed at render time from the document's own
    /// headings or captions.
    TableOfContents(TableOfContents),
    /// A paragraph numbered by a `SEQ` field — a figure or table caption.
    ///
    /// It renders exactly like the paragraph it wraps; the wrapper exists so a
    /// `TOC \a` list can collect it (issue #576).
    Caption(Caption),
    PageBreak,
    ColumnBreak,
}

/// What a `TOC` field collects.
///
/// Word stores the entries it last computed inside the field. A generated
/// document leaves the field dirty and empty for Word to fill on open, so the
/// entries have to be computed rather than read (issue #576).
#[derive(Debug, Clone, PartialEq, Eq)]
pub enum TableOfContents {
    /// `TOC \o "1-3"`: paragraphs whose style carries `w:outlineLvl`, to this
    /// depth.
    Headings { depth: u8 },
    /// `TOC \a "Figure"`: the captions counted by that `SEQ` identifier.
    Captions { identifier: String },
}

/// A caption paragraph and the `SEQ` identifier numbering it.
#[derive(Debug, Clone)]
pub struct Caption {
    /// The `SEQ` identifier — `Figure`, `Table` — whose list collects this.
    pub identifier: String,
    /// The text a `TOC \a` list shows: the caption without the label and the
    /// field's number, which Word leaves out of the list.
    pub entry_text: String,
    pub paragraph: Paragraph,
}

/// What `c:chartSpace/c:spPr/a:ln` asks for around the whole chart area.
///
/// The three cases are visually opposite and the corpus holds all of them, so
/// one unconditional default would put a border on charts that ask for none and
/// the wrong border on charts that ask for their own (#637):
///
/// - `xlsx/poi/WithChart.xlsx` declares no `a:ln` at all — [`Self::Default`].
/// - `xlsx/poi/123233_charts.xlsx` and `pptx/oxp_CU018-Chart-Cached-Data-41.pptx`
///   declare `<a:ln><a:noFill/></a:ln>` — [`Self::Suppressed`].
/// - `xlsx/office2pdf_repository_workbook.xlsx` declares a 9360 EMU `#d9d9d9`
///   line and `pptx/chart-picture-bg.pptx` a 28575 EMU accent one —
///   [`Self::Explicit`].
#[derive(Debug, Clone, PartialEq, Default)]
pub enum ChartAreaOutline {
    /// No `a:ln` at all, so the automatic outline applies — and what that is
    /// depends on [`Chart::host`]: Excel and Word draw a thin one, PowerPoint
    /// draws none (issue #823).
    #[default]
    Default,
    /// `<a:ln><a:noFill/></a:ln>` — the file asks for no outline.
    Suppressed,
    /// An explicit line. Either component falls back to the default when the
    /// file leaves it out, or names a colour this parser cannot resolve.
    Explicit {
        /// `a:ln/@w` converted from EMU.
        width_pt: Option<f64>,
        /// The line's `a:solidFill/a:srgbClr`.
        color: Option<Color>,
    },
}

/// What `c:chartSpace/c:spPr` asks Office to paint behind the whole chart.
///
/// The declaration belongs to the chart space, outside `c:chart`, so it covers
/// the title as well as the plot. Absence and `<a:noFill/>` stay distinct even
/// though both currently render transparently: absence leaves the host's
/// automatic behavior available, while `noFill` explicitly disables it
/// (issue #1217).
#[derive(Debug, Clone, Copy, PartialEq, Default)]
pub enum ChartAreaFill {
    /// No top-level fill declaration in the chart area's `c:spPr`.
    #[default]
    Unspecified,
    /// A top-level `<a:noFill/>` explicitly makes the chart area transparent.
    Transparent,
    /// A top-level `<a:solidFill>` with a literal or theme-resolved colour.
    Solid(Color),
}

/// The Office application and surface a chart came from.
///
/// Excel and PowerPoint disagree about what "the automatic chart-area outline"
/// is: Excel draws one and PowerPoint draws none, so the same
/// [`ChartAreaOutline::Default`] has to resolve differently depending on where
/// the chart part was found (issue #823). Excel also gives an anchored
/// worksheet chart and a chartsheet different legend geometry even though
/// both chart parts live in the same package (issue #1315). The chart part
/// itself says nothing about either distinction; only the loader knows.
#[derive(Debug, Clone, Copy, Default, PartialEq, Eq)]
pub enum ChartHost {
    /// A chart hosted by an Excel worksheet, whether drawing-anchored or an
    /// orphaned chart part with no drawing placement.
    Spreadsheet,
    /// A chart occupying an Excel chartsheet.
    ///
    /// Excel gives chartsheet chrome a separate layout regime from an
    /// anchored worksheet chart even though both live in a workbook.
    SpreadsheetChartsheet,
    /// A chart on a slide.
    Presentation,
    /// A chart in a document. Its automatic outline is unmeasured, so it keeps
    /// the spreadsheet's, which is what every chart took before #823.
    #[default]
    WordProcessing,
}

/// The label the parser gives a `<c:radarChart>`.
///
/// The radar family has no `ChartType` variant of its own, so the parser and
/// the renderer agree through this one string rather than repeating the
/// literal (issue #679).
pub const RADAR_CHART_LABEL: &str = "Radar Chart";

/// A chart extracted from an embedded chart object.
#[derive(Debug, Clone)]
pub struct Chart {
    /// The type of chart (bar, line, pie, etc.).
    pub chart_type: ChartType,
    /// `<c:holeSize val>` for a doughnut, as a percentage of the outer radius.
    /// `None` for every other type (issue #679).
    pub hole_size_percent: Option<u32>,
    /// `<c:firstSliceAng val>` for a pie or doughnut: how far clockwise of
    /// twelve o'clock the first wedge begins, in degrees.
    ///
    /// `None` where the element is absent or the family never declares it.
    /// `ST_FirstSliceAng` defaults to 0, which is the twelve o'clock start
    /// every pie drew before, so nothing is substituted for the absence
    /// (issue #1429).
    pub first_slice_angle_deg: Option<u32>,
    /// Optional chart title.
    pub title: Option<String>,
    /// Category labels (x-axis or pie slice names).
    pub categories: Vec<String>,
    /// Data series.
    pub series: Vec<ChartSeries>,
    /// How a category's series share one bar.
    pub grouping: ChartGrouping,
    /// Where the legend sits, from `<c:legendPos>`.
    pub legend_position: LegendPosition,
    /// Whether the chart declares a `<c:legend>` at all, and did not switch it
    /// off with `<c:delete val="1"/>`.
    ///
    /// Separate from `legend_position`, which falls back to a default for
    /// every chart and so cannot distinguish "no legend" from "legend on the
    /// right" (issue #762).
    pub has_legend: bool,
    /// Title of the category axis, from `<c:catAx><c:title>`.
    pub category_axis_title: Option<String>,
    /// Title of the value axis, from `<c:valAx><c:title>`. Office writes it
    /// rotated a quarter turn anticlockwise along the axis.
    pub value_axis_title: Option<String>,
    /// Where the category axis puts its major tick marks, from
    /// `<c:catAx><c:majorTickMark>`.
    pub category_axis_major_tick_mark: AxisTickMark,
    /// Where the value axis puts its major tick marks, from
    /// `<c:valAx><c:majorTickMark>`.
    pub value_axis_major_tick_mark: AxisTickMark,
    /// What `<c:catAx><c:spPr>` says about the category axis' line.
    pub category_axis_line: ChartLine,
    /// What `<c:valAx><c:spPr>` says about the value axis' line.
    pub value_axis_line: ChartLine,
    /// `<c:valAx><c:majorUnit>` — the tick interval the part states.
    /// `None` leaves the interval to the automatic scale (issue #882).
    pub value_axis_major_unit: Option<f64>,
    /// `<c:valAx><c:scaling><c:min>` — the value the axis starts at.
    ///
    /// `None` leaves that end to the automatic scale, which starts at zero
    /// unless the data reaches below it. A stated minimum is what puts zero
    /// inside the plot rather than on its edge, and the category axis is drawn
    /// on the value-zero line wherever that lands (issue #1184).
    pub value_axis_min: Option<f64>,
    /// `<c:valAx><c:scaling><c:max>` — the value the axis ends at. `None`
    /// leaves that end to the automatic scale (issue #1184).
    pub value_axis_max: Option<f64>,
    /// Resolved major-gridline stroke. An absent `<c:majorGridlines>` is
    /// suppressed; a present element without a stroke is automatic.
    pub major_gridline_line: ChartLine,
    /// Whether `<c:catAx><c:delete>` switched the category axis off.
    pub category_axis_deleted: bool,
    /// Whether `<c:valAx><c:delete>` switched the value axis off.
    ///
    /// Office keeps the rest of a switched-off axis' settings — a hidden axis
    /// usually still carries `<c:majorTickMark val="out"/>` — so the flag is
    /// what decides whether the axis is drawn, not the settings beside it.
    pub value_axis_deleted: bool,
    /// How the bars of one category share the band it gets, from
    /// `<c:barChart>`. Charts outside the bar family carry the defaults.
    pub bar_band_layout: BarBandLayout,
    /// `accent1`..`accent6` of the theme the chart's package declares, in that
    /// order, for series that state no fill of their own.
    ///
    /// Empty when the package has no theme, or names fewer than six accents,
    /// in which case the renderer keeps its built-in palette. That palette is
    /// the Office 2013+ one, so a file built on any other theme was recoloured
    /// by it (issue #670).
    pub theme_accent_colors: Vec<Color>,
    /// What the chart area's own outline should be, from
    /// `c:chartSpace/c:spPr/a:ln` (#637).
    pub chart_area_outline: ChartAreaOutline,
    /// What the chart area's own background should be, from the top-level fill
    /// inside `c:chartSpace/c:spPr` (#1217).
    pub chart_area_fill: ChartAreaFill,
    /// The default face for chart text, unless an axis overrides it, from
    /// `c:chartSpace/c:txPr/a:p/a:pPr/a:defRPr/a:latin@typeface`.
    ///
    /// `None` when the chart names none, which is the common case: the face
    /// then comes from the package theme's minor font, since chart text is
    /// body text. The parser leaves a `+mn-lt`/`+mj-lt` token unresolved
    /// because the chart part names no theme of its own — the loader that knew
    /// which package this came from substitutes the face, exactly as it does
    /// for [`Chart::theme_accent_colors`] (issue #668).
    pub text_font_family: Option<String>,
    /// Which Office application and surface this chart came from, used for
    /// host-specific chart chrome (issues #823 and #1315).
    pub host: ChartHost,
    /// Run properties `c:chartSpace/c:txPr` declares, which govern every string
    /// the chart draws unless a more specific `c:txPr` overrides them.
    pub text_style: ChartTextStyle,
    /// What `c:title` declares for the chart-area title alone: its
    /// `c:tx/c:rich` run and paragraph properties merged over its own
    /// `c:txPr`, the rich text winning where both speak (issue #1424).
    ///
    /// Office writes the title's size, weight and colour here rather than on
    /// the chart space, so a title reading its size off `text_style` gets the
    /// wrong one — `tests/fixtures/xlsx/any_sheets.xlsx` states a bare
    /// `<a:defRPr/>` for the chart space and `sz="1400" b="0"` over a #595959
    /// fill for the title (issue #1215).
    pub title_text_style: ChartTextStyle,
    /// What `c:legend/c:txPr` declares for every legend entry.
    ///
    /// The same fixture gives its legend a 9pt regular #595959 run while its
    /// chart space states none of those properties, so the legend cannot be
    /// represented by [`Chart::text_style`] alone (issue #1236).
    pub legend_text_style: ChartTextStyle,
    /// The category axis typeface from `c:catAx/c:txPr`; `None` inherits
    /// [`Chart::text_font_family`]. The package loader resolves theme tokens.
    pub category_axis_text_font_family: Option<String>,
    /// The value axis typeface from `c:valAx/c:txPr`, with the same inheritance.
    pub value_axis_text_font_family: Option<String>,
    /// What `c:catAx/c:txPr` declares for the category labels alone.
    pub category_axis_text_style: ChartTextStyle,
    /// What `c:valAx/c:txPr` declares for the value tick labels alone.
    pub value_axis_text_style: ChartTextStyle,
    /// `<c:catAx><c:numFmt formatCode>` formats numeric category labels.
    /// Empty formatted labels retain their category slot and axis band.
    pub category_axis_number_format: Option<String>,
    /// `<c:valAx><c:numFmt formatCode>` — how the value axis prints its tick
    /// labels. Outranks a series' cache format for the axis (issue #865).
    pub value_axis_number_format: Option<String>,
    /// The second value axis of a combo plot area, when a chart family plots
    /// against it (issue #1374). See [`ChartSecondaryValueAxis`].
    ///
    /// `None` for every single-axis chart, and for a plot area whose second
    /// `<c:valAx>` no family references: an axis nothing is read against is
    /// not drawn.
    pub secondary_value_axis: Option<ChartSecondaryValueAxis>,
    /// `<c:autoTitleDeleted val="1"/>` — the chart declines the automatic
    /// title Office would otherwise supply: its single series' name, or the
    /// placeholder printed when nothing names one (issues #883 and #1146).
    pub auto_title_deleted: bool,
    /// Whether `<c:title>` is present but names no text of its own — it
    /// carries no `<c:tx>`.
    ///
    /// The application then supplies the string: a lone named series lends its
    /// name, and any other chart gets the placeholder Office writes into a new
    /// chart. A part carrying no `<c:title>` at all, or one whose title names
    /// its own text, leaves this false (issue #1146).
    pub has_automatic_title: bool,
    /// Where `c:title/c:layout/c:manualLayout` anchors the title box inside
    /// the full chart area. The Presentation renderer consumes this; other
    /// hosts currently keep their automatic centred title band. `None` keeps
    /// that automatic placement everywhere (issue #1423). See
    /// [`ChartTitleLayout`].
    pub title_layout: Option<ChartTitleLayout>,
    /// Where `c:plotArea/c:layout/c:manualLayout` puts the inner plot
    /// rectangle inside the chart area. `None` for the automatic layout, which
    /// is every chart that states nothing and every layout this does not model
    /// (issue #1182). See [`ChartPlotAreaLayout`].
    pub plot_area_layout: Option<ChartPlotAreaLayout>,
    /// The shapes the drawing part behind `<c:userShapes>` lays over the
    /// chart, in the order that part states them (issue #1186).
    ///
    /// Empty for a chart naming no such part — which the chart XML alone
    /// cannot settle, since the relationship it names is resolved by whichever
    /// package holds it, exactly as [`Chart::theme_accent_colors`] is.
    pub user_shapes: Vec<ChartUserShape>,
    /// From the frame that holds the chart, so the loader that knows the package sets it.
    pub description: DrawingDescription,
}

/// The top-left title-box anchor stated by
/// `c:title/c:layout/c:manualLayout`, as fractions of the full chart area's
/// width and height.
///
/// PowerPoint writes `xMode="edge"` and `yMode="edge"` for an explicitly
/// positioned title. The Presentation renderer supports this edge-mode pair;
/// Spreadsheet renderers currently preserve their automatic title placement.
/// In native exports of the page-8 and page-11 charts from `GENERAL
/// SERVICES.pptx`, `chart_left + x * chart_width` and
/// `chart_top + y * chart_height` are the title box edges; the glyphs begin at
/// the box's standard text inset (issue #1423). Factor-mode values remain
/// automatic because they are offsets from the application's computed layout,
/// not chart-relative edges.
#[derive(Debug, Clone, Copy, PartialEq)]
pub struct ChartTitleLayout {
    /// `c:x` — title-box left edge as a fraction of chart-area width.
    pub x: f64,
    /// `c:y` — title-box top edge as a fraction of chart-area height.
    pub y: f64,
}

/// The inner plot rectangle `c:plotArea/c:layout/c:manualLayout` states, as
/// fractions of the chart area's own width and height.
///
/// Measured against native Excel for Mac 16 exports of
/// `tests/fixtures/xlsx/issue_1181_fit_to_height.xlsx`, whose four charts each
/// carry one of these. Rewriting a single value of the `january income:` bar
/// chart's layout and re-exporting moves the plot exactly as this reads it:
/// `c:x` 0.30222 -> 0.1 slid the bars 48.58pt left across a 240.23pt printed
/// chart area (0.20222 x 240.23 = 48.58), and `c:w` 0.64139 -> 0.4 scaled every
/// bar by 0.6236, which is 0.4/0.64139 and not the 0.288 a right-edge reading
/// of `c:w` predicts. `c:y` and `c:h` behave the same way down the frame.
///
/// So `x`/`y` are the plot's top-left corner and `w`/`h` are its size, both as
/// fractions of the chart area — not offsets from the automatic layout, which
/// is what the `factor` modes mean and what the parser declines to read.
#[derive(Debug, Clone, Copy, PartialEq)]
pub struct ChartPlotAreaLayout {
    /// `c:x` — left edge, as a fraction of the chart area's width.
    pub x: f64,
    /// `c:y` — top edge, as a fraction of the chart area's height.
    pub y: f64,
    /// `c:w` — width, as a fraction of the chart area's width.
    pub width: f64,
    /// `c:h` — height, as a fraction of the chart area's height.
    pub height: f64,
}

/// A shape the drawing part behind `<c:userShapes>` places over a chart.
///
/// Charts carry their own drawing layer: `c:chartSpace/c:userShapes` names a
/// part full of `cdr:` anchors, each holding an ordinary DrawingML shape, and
/// Office draws them over the finished chart. The `CASH FLOW` caption printed
/// left of the cash-flow plot in `tests/fixtures/xlsx/issue_1181_fit_to_height.xlsx`
/// is one (issue #1186).
///
/// Both anchor kinds put the shape's corner at a fraction of the chart area,
/// and differ only in how they state its size — see [`ChartUserShapeExtent`].
/// The `<a:xfrm>` Office caches beside the anchor is not read: it records the
/// resolved rectangle from whenever the shape was last edited, and that
/// workbook's cache is 5.00pt wider than its anchor states — 96.93pt against
/// the 91.93pt of `0.11685 x 786.7`.
#[derive(Debug, Clone)]
pub struct ChartUserShape {
    /// `cdr:from` — the shape's top-left corner, as `(x, y)` fractions of the
    /// chart area's width and height.
    pub from: (f64, f64),
    /// How far the shape reaches from that corner.
    pub extent: ChartUserShapeExtent,
    /// The shape's text body, one entry per `<a:p>`.
    pub paragraphs: Vec<Paragraph>,
    /// `<a:bodyPr>`'s text insets in points, defaulting to the DrawingML pair
    /// (0.1in left and right, 0.05in top and bottom).
    pub text_insets: Insets,
    /// `<a:solidFill>` on the shape itself, if it states one.
    pub fill: Option<Color>,
    /// `<a:ln>` on the shape itself, if it states one.
    pub border: Option<BorderSide>,
    /// `<a:bodyPr wrap="none"/>` — the text runs on past the shape's own
    /// width instead of wrapping inside it, which is how Excel draws the
    /// reported caption.
    pub no_wrap: bool,
}

/// How a chart drawing's anchor states the size of the shape it holds.
#[derive(Debug, Clone, Copy, PartialEq)]
pub enum ChartUserShapeExtent {
    /// `<cdr:relSizeAnchor>` states the opposite corner, as fractions of the
    /// chart area, so the shape scales with the chart.
    Corner { x: f64, y: f64 },
    /// `<cdr:absSizeAnchor>` states a size in EMU, held here in points, which
    /// stays put however the chart is resized.
    Size { width: f64, height: f64 },
}

/// Run properties a `c:txPr` declares for the strings it governs.
///
/// Every field is `Option` because "said nothing" and "said this" have to stay
/// distinguishable: a `c:catAx/c:txPr` that sets only `b` must still take its
/// size and character spacing from `c:chartSpace/c:txPr`, and an element that
/// declares no `c:txPr` at all must fall through to the renderer's default
/// (issues #669 and #1011).
#[derive(Debug, Clone, Copy, Default, PartialEq)]
pub struct ChartTextStyle {
    /// `a:defRPr@sz`, in points — the attribute is in hundredths.
    pub size_pt: Option<f64>,
    /// `a:defRPr@b`.
    pub bold: Option<bool>,
    /// `a:defRPr@spc`, in hundredths of a point.
    ///
    /// Keeping DrawingML's integer unit avoids inflating every `Chart` by
    /// three nullable `f64` values; conversion belongs at the rendering edge.
    pub letter_spacing_hundredths: Option<i32>,
    /// `a:defRPr/a:solidFill` — the colour the runs are set in (issue #916).
    pub color: Option<Color>,
    /// Opacity from the `<a:alpha>` inside that colour: 0.0 is transparent and
    /// 1.0 is opaque. `None` paints [`Self::color`] opaque.
    ///
    /// DrawingML writes it as a child of the colour element, so it travels
    /// with [`Self::color`] through inheritance instead of resolving on its
    /// own (issue #1677).
    pub alpha: Option<f64>,
    /// `a:bodyPr@vertOverflow="ellipsis"`. This body property is kept beside
    /// the run properties because every chart text scope already owns one
    /// `ChartTextStyle` (issue #1012).
    pub ellipsis_overflow: bool,
}

impl ChartTextStyle {
    /// This style's size where `override_style` states none.
    ///
    /// Office resolves a chart string against the most specific `c:txPr` that
    /// mentions the attribute, so an axis setting only `b` keeps the chart
    /// space's size rather than dropping to a default.
    pub fn resolved_size_pt(self, override_style: Self) -> Option<f64> {
        override_style.size_pt.or(self.size_pt)
    }

    /// This style's weight where `override_style` states none.
    pub fn resolved_bold(self, override_style: Self) -> Option<bool> {
        override_style.bold.or(self.bold)
    }

    /// This style's character spacing where `override_style` states none.
    pub fn resolved_letter_spacing(self, override_style: Self) -> Option<f64> {
        override_style
            .letter_spacing_hundredths
            .or(self.letter_spacing_hundredths)
            .map(|hundredths| hundredths as f64 / 100.0)
    }

    /// This style's colour where `override_style` states none.
    ///
    /// Half of [`Self::resolved_fill`], and not the value to paint with: a
    /// caller that drops the opacity beside it prints a translucent chart
    /// string fully opaque (issue #1677).
    pub fn resolved_color(self, override_style: Self) -> Option<Color> {
        self.resolved_fill(override_style).0
    }

    /// The colour and opacity that win, resolved as one unit.
    ///
    /// `<a:alpha>` is a child of the colour element rather than a sibling
    /// property, so the two cannot be inherited independently: an axis that
    /// restates an opaque colour over a translucent chart-space default must
    /// print opaque rather than keep the default's opacity (issue #1677).
    pub fn resolved_fill(self, override_style: Self) -> (Option<Color>, Option<f64>) {
        if override_style.color.is_some() {
            (override_style.color, override_style.alpha)
        } else {
            (self.color, self.alpha)
        }
    }

    /// This style with every property `override_style` states replacing it.
    ///
    /// The chart title's formatting arrives on two elements at once — the
    /// `<c:tx><c:rich>` runs that carry the string and the `<c:txPr>` that
    /// carries the defaults for the empty run after it — and the model holds
    /// one style per scope, so the more specific element is merged in as it is
    /// read rather than at the rendering edge (issue #1424).
    pub fn overridden_by(self, override_style: Self) -> Self {
        let (color, alpha) = self.resolved_fill(override_style);
        Self {
            size_pt: self.resolved_size_pt(override_style),
            bold: self.resolved_bold(override_style),
            letter_spacing_hundredths: override_style
                .letter_spacing_hundredths
                .or(self.letter_spacing_hundredths),
            color,
            alpha,
            ellipsis_overflow: self.ellipsis_overflow || override_style.ellipsis_overflow,
        }
    }
}

impl Chart {
    /// The category axis face, falling back to the chart's default face.
    pub fn category_axis_font_family(&self) -> Option<&str> {
        self.category_axis_text_font_family
            .as_deref()
            .or(self.text_font_family.as_deref())
    }

    /// The value axis face, falling back to the chart's default face.
    pub fn value_axis_font_family(&self) -> Option<&str> {
        self.value_axis_text_font_family
            .as_deref()
            .or(self.text_font_family.as_deref())
    }

    /// Every string the chart draws, concatenated.
    ///
    /// The default and axis-specific fallback chains must cover each script
    /// that appears anywhere in the chart — a Korean category label needs
    /// the East Asian chain that a Latin
    /// family alone would not reach. Both the renderer, which emits the chain,
    /// and the font-context gate, which decides whether the search paths are
    /// scanned at all, have to sample the same strings (issue #668).
    pub fn text_sample(&self) -> String {
        self.title
            .iter()
            .chain(self.category_axis_title.iter())
            .chain(self.value_axis_title.iter())
            .chain(self.categories.iter())
            .chain(self.series.iter().filter_map(|series| series.name.as_ref()))
            .fold(String::new(), |mut sample, text| {
                sample.push_str(text);
                sample
            })
    }

    /// The family that plots `series` — the one it names, else the chart's own.
    ///
    /// Only a combo plot area names a family per series; see
    /// [`ChartSeries::plot_type`] (issue #1067).
    pub fn plot_type_of<'a>(&'a self, series: &'a ChartSeries) -> &'a ChartType {
        series.plot_type.as_ref().unwrap_or(&self.chart_type)
    }
}

/// How a bar chart's bars divide the band one category gets, from
/// `<c:barChart><c:gapWidth>` and `<c:barChart><c:overlap>`.
///
/// Both are measured in units of ONE bar's thickness rather than of the band,
/// so the two together decide how thick a bar is: a band holds the cluster its
/// series form plus a `gap_width_percent` gutter beside it.
#[derive(Debug, Clone, Copy, PartialEq)]
pub struct BarBandLayout {
    /// `<c:gapWidth>` (`ST_GapAmount`, 0..=500) — the gutter between
    /// neighbouring category bands, as a percentage of one bar's thickness.
    /// 100 makes the gutter exactly as wide as a bar.
    pub gap_width_percent: f64,
    /// `<c:overlap>` (`ST_Overlap`, -100..=100) — how far each clustered
    /// series' bar slides over its predecessor, as a percentage of one bar's
    /// thickness. Negative values push them apart instead.
    pub overlap_percent: f64,
}

impl Default for BarBandLayout {
    /// The values Office draws when a chart declares neither element, which are
    /// also ECMA-376's attribute defaults.
    ///
    /// Measured, not recalled: `tests/fixtures/xlsx/chart_sheet.xlsx` omits both
    /// elements, and Excel 16.0 exports its two clustered series as touching
    /// 42.3pt bars on a 148.1pt band — 148.1/42.3 is 2 series + 150%, and
    /// touching bars are an overlap of 0.
    fn default() -> Self {
        Self {
            gap_width_percent: 150.0,
            overlap_percent: 0.0,
        }
    }
}

/// Which of a plot area's value axes a series is read against (issue #1374).
#[derive(Debug, Clone, Copy, Default, PartialEq, Eq)]
pub enum ChartValueAxisRole {
    /// The axis the first chart family of the plot area references, or the
    /// only one — every series of a single-axis chart.
    #[default]
    Primary,
    /// The other value axis, which the family that declared this series
    /// references through its own `<c:axId>` pair.
    Secondary,
}

/// Which edge of the plot a value axis is drawn along, from `<c:axPos>`.
#[derive(Debug, Clone, Copy, Default, PartialEq, Eq)]
pub enum ValueAxisSide {
    /// `l` — down the plot's left edge, where Office puts a primary axis.
    Left,
    /// `r` — down the plot's right edge, where Office puts a secondary axis.
    /// The default because a secondary axis that names no side sits there.
    #[default]
    Right,
}

/// The second value axis a combo plot area declares, from the `<c:valAx>` a
/// chart family other than the first references by `<c:axId>` (issue #1374).
///
/// It carries the same scale, format and furniture settings the primary axis
/// keeps on [`Chart`] itself; a series reads against it when its
/// [`ChartSeries::value_axis`] is [`ChartValueAxisRole::Secondary`].
///
/// TODO(secondary axis title and gridlines): `<c:title>` and
/// `<c:majorGridlines>` on the secondary axis are read past; the plot's
/// gridlines remain the primary axis' own.
#[derive(Debug, Clone, PartialEq)]
pub struct ChartSecondaryValueAxis {
    /// Which plot edge the axis runs along.
    pub side: ValueAxisSide,
    /// Whether `<c:delete>` switched the axis off. Its series still read
    /// against its scale; only the axis' own furniture goes.
    pub deleted: bool,
    /// `<c:numFmt formatCode>`, when it states one that is not `General`.
    pub number_format: Option<String>,
    /// `<c:majorUnit>` — the tick interval the part states.
    pub major_unit: Option<f64>,
    /// `<c:scaling><c:min>` — the value the axis starts at.
    pub min: Option<f64>,
    /// `<c:scaling><c:max>` — the value the axis ends at.
    pub max: Option<f64>,
    /// Where the axis puts its major tick marks, from `<c:majorTickMark>`.
    pub major_tick_mark: AxisTickMark,
    /// What `<c:spPr>` says about the axis' own line.
    pub line: ChartLine,
    /// The typeface `<c:txPr>` names; `None` inherits the chart's default.
    pub text_font_family: Option<String>,
    /// What `<c:txPr>` declares for the tick labels alone.
    pub text_style: ChartTextStyle,
}

/// Which side of an axis line its major tick marks project from, from
/// `<c:majorTickMark>` (`ST_TickMark`).
#[derive(Debug, Clone, Copy, Default, PartialEq, Eq)]
pub enum AxisTickMark {
    /// `none` — the axis carries no major tick marks.
    None,
    /// `in` — the ticks reach into the plot area.
    Inside,
    /// `out` — the ticks reach away from the plot area.
    ///
    /// The default is what Office renders for an axis that never mentions tick
    /// marks, not the `cross` ECMA-376 gives the attribute: Excel 16.0 exports
    /// `tests/fixtures/xlsx/WithChart.xlsx` — written by Apache POI without a
    /// single `<c:majorTickMark>` — with outward ticks on both axes.
    #[default]
    Outside,
    /// `cross` — the ticks straddle the axis line, reaching both ways.
    Cross,
}

/// Where a data label sits relative to the point it belongs to, from
/// `<c:dLblPos>` (ECMA-376 §21.2.2.49).
///
/// The element is optional and its default depends on the plot: a `clustered`
/// bar puts labels just beyond the bar's end, a stacked one centres them on
/// the segment, since an outside label would land on the segment above.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
pub enum DataLabelPosition {
    /// `ctr` — centred on the point.
    #[default]
    Center,
    /// `outEnd` — just beyond the end of the bar or segment.
    OutsideEnd,
    /// `inEnd` — inside it, against the end.
    InsideEnd,
    /// `inBase` — inside it, against the baseline.
    InsideBase,
}

/// What a chart's data labels print, from `<c:dLbls>`.
///
/// Office joins the enabled parts with `<c:separator>`, defaulting to `"; "`.
///
/// Not `Eq`: [`Self::text_style`] carries a size in points.
#[derive(Debug, Clone, PartialEq)]
pub struct DataLabels {
    /// `<c:showVal>` — the point's own value.
    pub show_value: bool,
    /// `<c:showCatName>` — the category it sits over.
    pub show_category: bool,
    /// `<c:showSerName>` — the series it belongs to.
    pub show_series: bool,
    /// `<c:showPercent>` — its share of the category total.
    pub show_percent: bool,
    /// `<c:separator>` between the enabled parts.
    pub separator: String,
    /// `<c:dLbls><c:numFmt formatCode>` — how the label prints its value.
    /// Outranks the series' cache format, which is the source cell's own
    /// (issue #865).
    pub number_format: Option<String>,
    /// `<c:dLbls><c:txPr>` — the run properties the labels are set in. Its
    /// size outranks the chart space's, and where it states none the chart
    /// space's stands (issue #970).
    pub text_style: ChartTextStyle,
    /// `<c:dLblPos>`, or the default the plot's grouping implies when the
    /// part states none (issue #901).
    pub position: DataLabelPosition,
    /// Whether `<c:dLblPos>` was stated. A stated position outranks the
    /// grouping's default, so the two cannot be told apart by value alone —
    /// `ctr` is both a legal statement and the stacked default.
    pub position_stated: bool,
}

impl Default for DataLabels {
    fn default() -> Self {
        Self {
            show_value: false,
            show_category: false,
            show_series: false,
            show_percent: false,
            number_format: None,
            separator: "; ".to_string(),
            text_style: ChartTextStyle::default(),
            position: DataLabelPosition::Center,
            position_stated: false,
        }
    }
}

impl DataLabels {
    /// Whether anything at all is printed.
    pub fn is_empty(&self) -> bool {
        !(self.show_value || self.show_category || self.show_series || self.show_percent)
    }
}

/// Where a chart's legend sits relative to its plot, from `<c:legendPos>`.
///
/// ECMA-376 gives `ST_LegendPos` a default of `r`, which is also where every
/// legend used to be drawn.
#[derive(Debug, Clone, Copy, Default, PartialEq, Eq)]
pub enum LegendPosition {
    Bottom,
    Left,
    #[default]
    Right,
    Top,
    TopRight,
}

impl LegendPosition {
    /// Whether entries flow left to right rather than stacking downward.
    /// PowerPoint lays a legend out along the edge it sits on.
    pub fn is_horizontal(self) -> bool {
        matches!(self, LegendPosition::Bottom | LegendPosition::Top)
    }
}

/// How the series of one category are combined, from `<c:grouping>`.
#[derive(Debug, Clone, Copy, Default, PartialEq, Eq)]
pub enum ChartGrouping {
    /// Each series gets its own mark side by side, and so the shape a chart
    /// without `<c:grouping>` takes: ECMA-376 defaults `CT_BarGrouping` to
    /// `clustered` and `CT_Grouping` to `standard`, which both mean unstacked.
    #[default]
    Clustered,
    /// A category's series stack into one bar whose length is their total.
    Stacked,
    /// As `Stacked`, with every stack normalised to 100%.
    PercentStacked,
}

/// The type of chart.
#[derive(Debug, Clone, PartialEq, Eq)]
pub enum ChartType {
    Bar,
    Column,
    Line,
    Pie,
    /// A pie with a concentric hole; `Chart::hole_size_percent` carries the
    /// inner radius as a percentage of the outer (issue #679).
    Doughnut,
    Area,
    Scatter,
    Other(String),
}

/// The point symbol a series' `<c:marker><c:symbol>` names.
///
/// Only the values this renderer can actually draw are listed; `dash`, `dot`,
/// `plus`, `star` and `picture` have no shape here, so a series naming one is
/// left to the automatic cycle rather than drawn as some other symbol.
/// ECMA-376 §21.2.3.29 `ST_MarkerStyle` spells all of them.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum MarkerSymbol {
    /// `none` — the series draws no point markers at all.
    Off,
    Circle,
    Diamond,
    Square,
    Triangle,
    /// `x` — a diagonal cross.
    Cross,
}

/// A chart shape's fill declaration, independent of its colour and outline.
/// Keeping this separate from colour preserves the colour hints also used by
/// line and marker renderers: `<a:ln><a:noFill/>` is not a shape-fill request.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
pub enum ChartFillMode {
    /// No shape fill was declared; inherit the series or automatic fill.
    #[default]
    Automatic,
    /// A top-level `<a:noFill/>` suppresses the shape's fill.
    Suppressed,
    /// The shape paints even if its parent series suppresses its fill.
    /// This includes solid fills and classic pie points with their own
    /// shape properties that restore automatic paint.
    Explicit,
}

/// Styling declared by a series marker, separate from the plotted line.
#[derive(Debug, Clone, Copy, Default)]
pub struct ChartMarkerStyle {
    /// Declared marker size in points (`c:size`, integer 2..72).
    pub size_pt: Option<f64>,
    /// A declared marker fill is separate from its outline; automatic fill
    /// inherits the series color.
    pub fill_mode: ChartFillMode,
    pub fill: Option<Color>,
    /// Solid-fill opacity from 0.0 to 1.0; absent means opaque.
    pub fill_alpha: Option<f64>,
    /// The marker's own outline; automatic retains the renderer's default.
    pub line: ChartLine,
}

/// DrawingML's geometry at the endpoint of an open stroke.
///
/// `a:ln/@cap` spells this, and omitting the attribute selects `Flat`, which is
/// why that is the default here. A native macOS PowerPoint export of a 3.5pt
/// straight connector traces as PDF `linecap="0,0,0"` both with `cap="flat"`
/// and with the attribute absent (issue #1682).
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
pub enum LineCap {
    #[default]
    Flat,
    Round,
    Square,
}

/// Geometry declared by a chart series' own `c:spPr/a:ln`.
/// Missing properties remain absent; related chart-style inheritance is separate.
#[derive(Debug, Clone, Copy, Default)]
pub struct ChartStrokeGeometry {
    pub cap: Option<LineCap>,
    pub join: Option<LineJoin>,
    /// Extension relative to line width; native Excel uses 8 for `a:miter`
    /// without `lim`. Round and bevel joins have no miter limit.
    pub miter_limit: Option<f64>,
}

/// A data series within a chart.
#[derive(Debug, Clone)]
pub struct ChartSeries {
    /// Optional series name.
    pub name: Option<String>,
    /// Data values for this series; non-finite entries represent missing cache
    /// points and keep later points at their declared indices.
    pub values: Vec<f64>,
    /// Colour read from the series' `<c:spPr>`, also used by line and marker
    /// renderers. `None` falls back to the palette; `fill_mode` determines
    /// whether a filled mark paints this colour.
    pub fill: Option<Color>,
    /// The series' top-level shape fill declaration, separate from its outline.
    pub fill_mode: ChartFillMode,
    /// Per-point colours from `<c:dPt>` or resolved automatic pie colours.
    /// Explicit point and series fills take precedence over automatic colours.
    /// The vector may be shorter than `values`. Fill visibility and explicit
    /// overrides are recorded separately in `point_fill_modes`.
    pub point_fills: Vec<Option<Color>>,
    /// Sparse per-point shape fill declarations. Automatic or absent entries
    /// inherit `fill_mode`; an explicit point fill can restore a suppressed
    /// series fill without changing its values or plot slots.
    pub point_fill_modes: Vec<ChartFillMode>,
    /// What this series' `<c:dLbls>` prints beside each point.
    pub data_labels: DataLabels,
    /// The number format code from `<c:numCache><c:formatCode>`, when the
    /// series states one that is not `General`. A ratio is stored as a
    /// fraction and only this says to print it as a percentage (issue #865).
    pub number_format: Option<String>,
    /// The plot-area family that declared this series, when it is not the
    /// chart's own [`Chart::chart_type`].
    ///
    /// A `c:plotArea` may hold one element per chart family, so a workbook can
    /// put `<c:barChart>` beside `<c:lineChart>` and expect stacked columns
    /// with a line over them. `chart_type` names only the family that governs
    /// the axis, so before this every series drew as that one kind and the
    /// columns disappeared into polylines (issue #1067).
    ///
    /// `None` — the ordinary case — means the chart's own family, which is
    /// what every series of a single-family chart is.
    pub plot_type: Option<ChartType>,
    /// Which value axis this series is read against, from the `<c:axId>` pair
    /// of the family that declared it (issue #1374).
    ///
    /// A combo plot area may give its second family an axis group of its own,
    /// so a percentage series and a ratio series can share one plot: the
    /// `Success Ratios` chart of the #1220 deck reads its profit margin
    /// against a 0..20% axis on the left and its acid test against a 0..7
    /// axis on the right. Reading both against one collapsed scale printed the
    /// margin as a flat line under a 0..700% axis.
    pub value_axis: ChartValueAxisRole,
    /// The point symbol this series' own `<c:marker><c:symbol>` names.
    ///
    /// `None` means the file named none this renderer draws, so the automatic
    /// shape cycle picks one from the series index (issue #635). A file that
    /// does name one gets that symbol whatever its index, which is what issue
    /// #1107 was: a fourth series declaring `circle` drew the cycle's cross.
    pub marker_symbol: Option<MarkerSymbol>,
    /// Size, fill, and outline from the series' `c:marker`, independent of
    /// the series' own shape properties.
    pub marker_style: ChartMarkerStyle,
    /// Weight of the stroke this series is plotted with, from its own
    /// `<c:spPr><a:ln w="…"/>`, in points.
    ///
    /// `None` — no `<a:ln>`, or one stating only a colour — leaves the
    /// renderer's default weight. A stated width is Excel's: a workbook
    /// declaring `w="28440"` prints 2.24pt where the flat constant printed
    /// 2.0pt, thin enough to read beside gridlines that agree to the point
    /// (issue #1113).
    ///
    /// Only the families that plot a line read this — the line, radar and
    /// mixed-plot polylines and the legend key that samples them. A bar
    /// series' `<a:ln>` is its outline, which is a separate thing.
    pub line_width_pt: Option<f64>,
    /// Series cap/join geometry after local properties override chart-style
    /// defaults, shared by the plotted line and legend.
    pub line_geometry: ChartStrokeGeometry,
}

impl ChartSeries {
    /// The finite value at this point, or `None` when the cache leaves the
    /// slot empty or marks it with a non-numeric value such as `#N/A`.
    pub fn value_at_point(&self, point_index: usize) -> Option<f64> {
        self.values
            .get(point_index)
            .copied()
            .filter(|value| value.is_finite())
    }

    /// All finite values in their original point order.
    pub fn present_values(&self) -> impl Iterator<Item = f64> + '_ {
        self.values
            .iter()
            .copied()
            .filter(|value| value.is_finite())
    }

    /// Whether this point paints its fill; this does not hide its labels,
    /// outline, value, or contribution to a stack.
    pub fn paints_fill_for_point(&self, point_index: usize) -> bool {
        match self
            .point_fill_modes
            .get(point_index)
            .copied()
            .unwrap_or_default()
        {
            ChartFillMode::Automatic => self.fill_mode != ChartFillMode::Suppressed,
            ChartFillMode::Suppressed => false,
            ChartFillMode::Explicit => true,
        }
    }

    /// The colour for one data point: its own, else the series', else `None`
    /// for the palette. Filled marks also check `paints_fill_for_point`;
    /// lines and markers keep their colour when the shape fill is suppressed.
    pub fn fill_for_point(&self, point_index: usize) -> Option<Color> {
        self.point_fills
            .get(point_index)
            .copied()
            .flatten()
            .or(self.fill)
    }
}

/// A math equation (from OMML or similar).
#[derive(Debug, Clone)]
pub struct MathEquation {
    /// Typst math notation content (without surrounding `$` delimiters).
    pub content: String,
    /// Whether this is a display equation (on its own line) vs inline.
    pub display: bool,
    /// The equation as plain text in one line, such as `x^2/2`, for a reader who cannot
    /// see it.
    pub text: String,
    /// Where a display equation stands in a line of a paragraph that has other
    /// lines. `None` leaves it where the paragraph's alignment puts it.
    pub alignment: Option<super::style::Alignment>,
}

/// How text wraps around a floating image.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum WrapMode {
    /// Text wraps around the image on both sides (square bounding box).
    Square,
    /// Text wraps tightly around the image contour.
    Tight,
    /// Text appears above and below the image only (no side wrapping).
    TopAndBottom,
    /// Image is behind the text (no wrapping, text flows over).
    Behind,
    /// Image is in front of the text (no wrapping, image covers text).
    InFront,
    /// No text wrapping.
    None,
}

/// Fixed-position shapes, pictures, charts and searchable text within a flow frame.
#[derive(Debug, Clone)]
pub struct DrawingGroup {
    pub width: f64,
    pub height: f64,
    /// Extra inline layout space around the DrawingML frame, in points.
    pub effect_extent: Insets,
    pub elements: Vec<super::document::FixedElement>,
    /// None places the frame inline; an anchor positions it independently.
    pub anchor: Option<DrawingGroupAnchor>,
    pub description: DrawingDescription,
}

#[derive(Debug, Clone)]
pub struct DrawingGroupAnchor {
    pub offset_x: f64,
    pub offset_y: f64,
    pub horizontal_anchor: FrameAnchor,
    /// `<wp:align>` of the horizontal position, in place of `offset_x`.
    pub horizontal_align: Option<FrameAlign>,
    pub vertical_anchor: FrameAnchor,
    /// `<wp:align>` of the vertical position, in place of `offset_y`.
    pub vertical_position_align: Option<FrameAlign>,
    pub wrap_mode: WrapMode,
}

/// A floating image with positioning and text wrap mode.
#[derive(Debug, Clone)]
pub struct FloatingImage {
    pub image: ImageData,
    pub wrap_mode: WrapMode,
    /// Horizontal reference frame from DrawingML `wp:positionH/@relativeFrom`.
    pub horizontal_anchor: FrameAnchor,
    /// `<wp:align>` of the horizontal position, in place of `offset_x`.
    pub horizontal_align: Option<FrameAlign>,
    /// Vertical reference frame from DrawingML `wp:positionV/@relativeFrom`.
    pub vertical_anchor: FloatingImageVerticalAnchor,
    /// `<wp:align>` of the vertical position, in place of `offset_y`.
    pub vertical_position_align: Option<FrameAlign>,
    /// Horizontal offset in points from the anchor reference.
    pub offset_x: f64,
    /// Vertical offset in points from the anchor reference.
    pub offset_y: f64,
}

/// The source frame used by a floating picture's vertical offset.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
pub enum FloatingImageVerticalAnchor {
    BottomMargin,
    InsideMargin,
    Line,
    Margin,
    OutsideMargin,
    #[default]
    Page,
    Paragraph,
    TopMargin,
}

impl FloatingImageVerticalAnchor {
    /// The reference frame every other drawing states for the same source.
    pub(crate) fn frame_anchor(self) -> FrameAnchor {
        match self {
            Self::Page => FrameAnchor::Page,
            Self::Margin => FrameAnchor::Margin,
            Self::TopMargin => FrameAnchor::LeadingMargin,
            Self::BottomMargin => FrameAnchor::TrailingMargin,
            Self::InsideMargin => FrameAnchor::InsideMargin,
            Self::OutsideMargin => FrameAnchor::OutsideMargin,
            Self::Line | Self::Paragraph => FrameAnchor::Text,
        }
    }
}

/// A floating text box with positioning, size, and text wrap mode.
#[derive(Debug, Clone)]
pub struct FloatingTextBox {
    pub content: Vec<Block>,
    pub wrap_mode: WrapMode,
    /// On-page width in points after applying a supported relative width.
    pub width: f64,
    /// On-page height in points after applying a supported fixed-box percentage.
    pub height: f64,
    /// Single background colour. Standalone Word text boxes use the pattern
    /// background or the first gradient stop for complex fills.
    pub fill: Option<Color>,
    /// Outline from the floating shape's DrawingML `a:ln`.
    pub stroke: Option<BorderSide>,
    /// Clockwise rotation of the whole box about its centre, from the WPS
    /// shape's `<a:xfrm rot>`.
    pub shape_rotation_deg: Option<f64>,
    /// Distance from the box's edges to its text: the insets of `wps:bodyPr`
    /// (`lIns`/`tIns`/`rIns`/`bIns`) and the inner half of the outline.
    pub padding: Insets,
    /// Where the text stands in the box when it does not fill it, from the
    /// `anchor` of `wps:bodyPr`.
    pub vertical_align: TextBoxVerticalAlign,
    /// Clip the text at the bottom inset of a fixed Word text box.
    pub clip_text: bool,
    /// Reference frame for the source's vertical position.
    pub vertical_anchor: FrameAnchor,
    /// Vertical alignment within `vertical_anchor`, when the source uses
    /// `<wp:align>` instead of `<wp:posOffset>`.
    pub vertical_position_align: Option<FrameAlign>,
    /// Horizontal alignment relative to `horizontal_anchor`, when the source
    /// uses `<wp:align>` instead of `<wp:posOffset>`.
    pub horizontal_align: Option<FrameAlign>,
    /// Reference frame for the source's horizontal alignment.
    pub horizontal_anchor: FrameAnchor,
    /// Horizontal offset in points from the anchor reference.
    pub offset_x: f64,
    /// Vertical offset in points from the anchor reference.
    pub offset_y: f64,
}

/// An object that occupies one position on a paragraph line.
///
/// For a DrawingML text box (`wp:inline`), the line grows to hold the
/// box, the box's bottom edge sits on the baseline, and the
/// box's own paragraphs, tables, and pictures flow inside it. Emitting those
/// blocks into the body instead gives the box's content its own flow and loses
/// the outline, so the box travels with the run it was anchored to (issues
/// #1690, #1889). An inline cached diagram or chart, and every picture without a
/// position that states a size, ride the line in the same box (issues #2164, #2227,
/// #2503, #3032).
///
/// An inline drawing group holds [`Block::FloatingShape`] and
/// [`Block::FloatingTextBox`] children at their places in the group.
/// A transparent group can reserve space with no children (#3037, #3175).
///
/// A box that holds one [`Block::MathEquation`] and nothing else is the
/// equation itself: it is set in the line without a box, so its size is not
/// used (issue #2859).
#[derive(Debug, Clone)]
pub struct InlineTextBox {
    /// The box's own flow, including paragraphs, tables, and pictures. It is empty, and
    /// the box has no size, for the mark on a line that holds only pictures or spaces.
    pub content: Vec<Block>,
    /// On-page width in points, from `wp:extent`. A drawing group, a diagram, a
    /// chart and a turned picture add their `wp:effectExtent` to it.
    pub width: f64,
    /// On-page height in points, from `wp:extent`, as the width.
    pub height: f64,
    /// Distance from the box's edges to its text: the insets of `wps:bodyPr`
    /// (`lIns`/`tIns`/`rIns`/`bIns`) and the inner half of the outline. For a
    /// drawing group, a diagram and a chart, its `wp:effectExtent`.
    pub padding: Insets,
    /// Where the text stands in the box when it does not fill it, from the
    /// `anchor` of `wps:bodyPr`.
    pub vertical_align: TextBoxVerticalAlign,
    /// Clip the text at the bottom inset of a fixed Word text box.
    /// Pictures, groups and boxes that grow with their text leave this off.
    pub clip_text: bool,
    /// Outline from the shape's `a:ln`.
    pub stroke: Option<BorderSide>,
    /// Single background colour, including a pattern's background or a
    /// gradient's first stop for standalone Word text boxes.
    pub fill: Option<Color>,
}

impl InlineTextBox {
    /// A box of no size without content, which gives a line its height where no glyph
    /// does: on a line of nothing but pictures or spaces. Its run has the style of the
    /// font that Word takes there: that of a picture's run, of spaces before a picture, of
    /// the break or of the paragraph mark.
    pub(crate) fn paragraph_mark() -> Self {
        Self {
            content: Vec::new(),
            width: 0.0,
            height: 0.0,
            padding: Insets::default(),
            vertical_align: TextBoxVerticalAlign::Top,
            clip_text: false,
            stroke: None,
            fill: None,
        }
    }

    /// Whether the box is a [`Self::paragraph_mark`].
    pub(crate) fn is_paragraph_mark(&self) -> bool {
        self.content.is_empty() && self.width == 0.0 && self.height == 0.0
    }

    /// Whether the box contains a cached diagram or chart, or a nonempty
    /// group of positioned children.
    pub(crate) fn is_drawing(&self) -> bool {
        self.is_drawing_group()
            || self
                .content
                .iter()
                .any(|block| matches!(block, Block::DrawingGroup(_)))
    }

    /// Whether the content is nonempty and consists solely of
    /// [`Block::FloatingShape`] or [`Block::FloatingTextBox`] blocks.
    pub(crate) fn is_drawing_group(&self) -> bool {
        !self.content.is_empty()
            && self
                .content
                .iter()
                .all(|block| matches!(block, Block::FloatingShape(_) | Block::FloatingTextBox(_)))
    }
}

/// A positioned shape (`wps:wsp`) from a standalone drawing or a group.
/// Standalone shapes use `wp:extent` (#176). A grouped shape uses its own
/// extent scaled by its parent transforms and can have a separate text box.
#[derive(Debug, Clone)]
pub struct FloatingShape {
    pub shape: Shape,
    /// Bounding-box width in points.
    pub width: f64,
    /// Bounding-box height in points.
    pub height: f64,
    /// Reference frame for the source's horizontal position.
    pub horizontal_anchor: FrameAnchor,
    /// The edge of `horizontal_anchor` the shape stands at when the source uses
    /// `<wp:align>`; `offset_x` counts from there.
    pub horizontal_align: Option<FrameAlign>,
    /// Reference frame for the source's vertical position.
    pub vertical_anchor: FrameAnchor,
    /// The edge of `vertical_anchor` the shape stands at when the source uses
    /// `<wp:align>`; `offset_y` counts from there.
    pub vertical_position_align: Option<FrameAlign>,
    /// Horizontal offset in points from the anchor reference.
    pub offset_x: f64,
    /// Vertical offset in points from the anchor reference.
    pub offset_y: f64,
    pub wrap_mode: WrapMode,
}

/// Body paragraphs Word lifts out of the text flow into a `w:framePr` frame
/// (issue #2231). One that hangs `w:y` below the paragraph's own place in the
/// flow (`w:vAnchor="text"`) with a stated height is drawn in its frame, and
/// the text after it lies beside the frame. A group of empty paragraphs in a
/// frame at the top margin keeps the frame's box there, which a full-width
/// table on its page starts below. A paragraph group or table in a frame at
/// a fixed place on its page that keeps text off its sides (`text_below`) is
/// drawn there, and the body text that meets it starts below it.
#[derive(Debug, Clone)]
pub struct TextFrame {
    pub content: Vec<Block>,
    /// `w:x` in points. Before section resolution it is measured from
    /// `horizontal_anchor`, or replaced by `horizontal_align`; afterwards it is
    /// measured from the left edge of the page text area, and the anchor is
    /// Text.
    pub x: f64,
    pub horizontal_anchor: FrameAnchor,
    /// `w:xAlign` in place of `w:x`.
    pub horizontal_align: Option<FrameAlign>,
    /// What `y` is measured from: `Text`, the top of the paragraph's place in
    /// the flow, `Margin`, the top margin of the page the frame lands on, or
    /// `Page`, that page's top edge. Section resolution measures a `Page`
    /// frame's `y` from the top margin and makes it `Margin`.
    pub vertical_anchor: FrameAnchor,
    /// `w:y`: how far below `vertical_anchor` the frame starts, in points.
    pub y: f64,
    /// `w:w` in points, or zero for a frame that states none, which is as
    /// wide as its content.
    pub width: f64,
    /// `w:h` in points: the frame's height when `exact_height`, otherwise the
    /// least height its content stretches.
    pub height: f64,
    /// `w:hRule="exact"`.
    pub exact_height: bool,
    /// `w:hSpace`: how far body text beside the frame keeps from its left and
    /// right edges, in points.
    pub horizontal_space: f64,
    /// `w:vSpace`: how far body text keeps from its top and bottom edges, in
    /// points.
    pub vertical_space: f64,
    /// `w:wrap` `notBeside` or `none`: no body text lies beside the frame, so
    /// a line that meets its band starts below it.
    pub text_below: bool,
}

/// A DOCX body table whose `w:tblpPr` frame has been resolved against its
/// section's page, margin, or text area.
#[derive(Debug, Clone)]
pub struct FloatingTable {
    pub table: Table,
    pub frame: FloatingTableFrame,
}

/// Positioning for a DOCX floating table. Before section resolution, `x` and
/// `y` are offsets from their corresponding anchors. Afterwards both anchors
/// are Text, `x` is an offset from the left of the page text area, and `y` is
/// an offset from its top, or from the anchor paragraph's top edge when
/// `anchored_to_text` is set.
#[derive(Debug, Clone)]
pub struct FloatingTableFrame {
    pub x: Option<f64>,
    pub y: Option<f64>,
    pub horizontal_anchor: FrameAnchor,
    pub vertical_anchor: FrameAnchor,
    pub horizontal_align: Option<FrameAlign>,
    pub vertical_align: Option<FrameAlign>,
    /// `w:leftFromText`: how far body text beside the table keeps from its
    /// left edge, in points.
    pub left_from_text: f64,
    /// `w:rightFromText`: how far body text beside the table keeps from its
    /// right edge, in points.
    pub right_from_text: f64,
    /// `w:topFromText`: how far body text keeps from the table's top edge,
    /// in points.
    pub top_from_text: f64,
    /// `w:bottomFromText`: how far body text keeps from the table's bottom
    /// edge, in points.
    pub bottom_from_text: f64,
    /// Whether `w:vertAnchor` is `text`, hanging the table from its anchor
    /// paragraph. Section resolution keeps this while it rewrites
    /// `vertical_anchor`, except for a table aligned with `w:tblpYSpec`, which
    /// it aligns in the text area and clears this for. The renderer measures
    /// `y` from the top edge of that paragraph while this is set, rather than
    /// from the text area's (issue #2236).
    pub anchored_to_text: bool,
}

/// Vertical alignment for fixed text box content.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
pub enum TextBoxVerticalAlign {
    #[default]
    Top,
    Center,
    Bottom,
}

/// A fixed-position text box with content padding and vertical alignment.
#[derive(Debug, Clone)]
pub struct TextBoxData {
    pub content: Vec<Block>,
    pub padding: Insets,
    pub vertical_align: TextBoxVerticalAlign,
    /// Background fill color for the text box.
    pub fill: Option<Color>,
    /// Opacity from 0.0 (fully transparent) to 1.0 (fully opaque).
    pub opacity: Option<f64>,
    /// Border stroke for the text box.
    pub stroke: Option<BorderSide>,
    /// Shape geometry when the text box originates from a non-rectangular shape
    /// (e.g., `roundRect`, `homePlate`). `None` means default rectangle.
    pub shape_kind: Option<ShapeKind>,
    /// When true, text should not wrap — the content width is unconstrained.
    /// Corresponds to `<a:bodyPr wrap="none"/>` in OOXML.
    pub no_wrap: bool,
    /// Whether the renderer must dynamically shrink text to the box. This is
    /// set for `<a:normAutofit/>` only when PowerPoint did not save a
    /// `fontScale` or `lnSpcReduction`; saved results are applied while
    /// parsing. `<a:spAutoFit/>` grows the shape instead (issue #898).
    pub auto_fit: bool,
    /// Clockwise text rotation from `<a:bodyPr vert>` ("vert" = 90°,
    /// "vert270" = 270°); the box geometry itself stays unrotated.
    pub text_rotation_deg: Option<f64>,
    /// Clockwise rotation of the whole box about its centre: the shape's own
    /// `<a:xfrm rot>` composed with the angle of any rotated ancestor
    /// `<p:grpSp>`. Unlike `text_rotation_deg` the content lays out in the
    /// unrotated width x height box and the result is turned as a unit.
    pub shape_rotation_deg: Option<f64>,
}

/// The kind of list: ordered (numbered) or unordered (bulleted).
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum ListKind {
    Ordered,
    Unordered,
}

/// An ordered list label: literal text around counters.
///
/// Typst reads every counting symbol in a numbering pattern string (`1`, `a`,
/// `A`, `i`, `I`, `*`, ...) as a counter, so literal label text cannot share
/// that string: Word's `1.%1` printed `2` instead of `1.2` (issue #2221).
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct NumberingPattern {
    /// Each counter's numbering symbol (`1`, `a`, `A`, `i` or `I`), after
    /// the literal text that precedes it.
    pub pieces: Vec<(String, char)>,
    /// Literal text after the last counter.
    pub suffix: String,
}

impl NumberingPattern {
    /// Reads a pattern in which every `1`, `a`, `A`, `i` and `I` is a counter
    /// and every other character is literal text.
    pub fn parse(pattern: &str) -> Self {
        let mut pieces: Vec<(String, char)> = Vec::new();
        let mut literal: String = String::new();
        for character in pattern.chars() {
            if matches!(character, '1' | 'a' | 'A' | 'i' | 'I') {
                pieces.push((std::mem::take(&mut literal), character));
            } else {
                literal.push(character);
            }
        }
        Self {
            pieces,
            suffix: literal,
        }
    }
}

/// Numbering configuration for a specific list level.
#[derive(Debug, Clone, PartialEq)]
pub struct ListLevelStyle {
    pub kind: ListKind,
    /// Optional label pattern derived from Word's lvlText/numFmt.
    pub numbering_pattern: Option<NumberingPattern>,
    /// Whether parent numbers should be shown for nested ordered lists.
    pub full_numbering: bool,
    /// Optional concrete marker text for unordered PPTX bullet lists.
    pub marker_text: Option<String>,
    /// Optional concrete marker presentation resolved from the source format.
    pub marker_style: Option<TextStyle>,
}

/// A list block containing items at various indent levels.
#[derive(Debug, Clone)]
pub struct List {
    pub kind: ListKind,
    pub items: Vec<ListItem>,
    /// Per-level list style overrides. Levels not present fall back to `kind`.
    pub level_styles: BTreeMap<u32, ListLevelStyle>,
}

/// A single list item with content and indent level.
#[derive(Debug, Clone)]
pub struct ListItem {
    pub content: Vec<Paragraph>,
    pub level: u32,
    /// Ordered list item number when this item begins a new numbering run.
    pub start_at: Option<u32>,
}

/// A paragraph consisting of styled text runs.
#[derive(Debug, Clone)]
pub struct Paragraph {
    pub style: ParagraphStyle,
    pub runs: Vec<Run>,
}

/// Where a hyperlink leads.
#[derive(Debug, Clone, PartialEq, Eq)]
pub enum LinkTarget {
    /// An external address, written into the PDF as a URI action.
    Url(String),
    /// A page of the same document, by its index in [`super::Document::pages`].
    /// It becomes a GoTo action; a link to a page the document does not print
    /// is dropped rather than left dangling.
    Page(usize),
}

/// A run of text with uniform formatting.
#[derive(Debug, Clone)]
pub struct Run {
    pub text: String,
    pub style: TextStyle,
    /// Optional hyperlink. When present, the run is rendered as a clickable link.
    pub href: Option<LinkTarget>,
    /// The footnote or endnote that the run references, rendered at the bottom of the page.
    /// Its mark stands in the place of the run, whose `text` is empty, in its `style`; a
    /// `color_alpha` of 0.0 leaves the mark out, not the note.
    pub footnote: Option<Box<Footnote>>,
    /// An inline text box, picture, diagram, chart, drawing group or equation
    /// (see [`InlineTextBox`]). Boxing keeps runs without an inline object small.
    pub inline_box: Option<Box<InlineTextBox>>,
}

impl Run {
    /// Whether Word counts the run in the height of a line that holds text
    /// ([`text_counts_in_line_height`]).
    pub(crate) fn counts_in_line_height(&self) -> bool {
        self.inline_box.is_some()
            || self.footnote.is_some()
            || text_counts_in_line_height(&self.text)
    }
}

/// Whether Word counts text of its run's size in the height of a line that holds other
/// text. It leaves out tabs, line breaks and spaces, but not a no-break space (issue
/// #2328).
pub(crate) fn text_counts_in_line_height(text: &str) -> bool {
    const NO_BREAK_SPACE: char = '\u{a0}';
    text.chars()
        .any(|character| !character.is_whitespace() || character == NO_BREAK_SPACE)
}

/// A footnote or endnote.
#[derive(Debug, Clone, Default)]
pub struct Footnote {
    /// The text of the note. It has the number of the note wherever a run has the character
    /// U+0013.
    pub content: Vec<Run>,
    pub mark: FootnoteMark,
}

/// What stands for a [`Footnote`] in the text that references it.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub enum FootnoteMark {
    /// The number of the note among all notes of the document.
    #[default]
    Automatic,
    /// A number that the source gives the note.
    Number(String),
    /// The number of the note among those of its page that have such a mark.
    NumberOnPage(NoteNumberFormat),
    /// A mark in place of a number, which may be empty. The content of such a note has its
    /// mark, if any, as ordinary text.
    Custom(String),
}

/// The characters of a note number.
#[derive(Debug, Clone, Copy, Default, PartialEq, Eq)]
pub enum NoteNumberFormat {
    #[default]
    Decimal,
    /// `a` to `z`, then `aa`, `bb` and so on.
    LowerLetter,
    UpperLetter,
    LowerRoman,
    UpperRoman,
    /// `*`, `†`, `‡` and `§`, then each of them twice and so on.
    Symbols,
    /// `①` to `⑲`, then decimal numbers.
    EnclosedCircle,
    /// The syllables `가` to `하` in turn.
    Ganada,
    /// The consonants `ㄱ` to `ㅎ` in turn.
    Chosung,
}

impl NoteNumberFormat {
    /// `number` in this format.
    pub(crate) fn format(self, number: u32) -> String {
        use crate::numbering::{
            LARGEST_SPELLED_NUMBER, format_roman_counter, format_word_alphabetic_counter,
        };

        let Some(index) = number.checked_sub(1).map(|index| index as usize) else {
            return number.to_string();
        };
        let in_turn = |characters: &str| -> String {
            let count: usize = characters.chars().count();
            characters.chars().skip(index % count).take(1).collect()
        };
        match self {
            Self::Decimal => number.to_string(),
            Self::LowerLetter => format_word_alphabetic_counter(number, false),
            Self::UpperLetter => format_word_alphabetic_counter(number, true),
            Self::LowerRoman => format_roman_counter(number, false),
            Self::UpperRoman => format_roman_counter(number, true),
            Self::Symbols if number <= LARGEST_SPELLED_NUMBER => {
                in_turn("*†‡§").repeat(index / 4 + 1)
            }
            Self::Symbols => number.to_string(),
            Self::EnclosedCircle if number < 20 => in_turn("①②③④⑤⑥⑦⑧⑨⑩⑪⑫⑬⑭⑮⑯⑰⑱⑲"),
            Self::EnclosedCircle => number.to_string(),
            Self::Ganada => in_turn("가나다라마바사아자차카타파하"),
            Self::Chosung => in_turn("ㄱㄴㄷㄹㅁㅂㅅㅇㅈㅊㅋㅌㅍㅎ"),
        }
    }
}

/// In-text marker for a `PAGE` field's result in [`Run::text`]: the renderer
/// draws the number of the page the run lands on in its place, in the run's
/// style. A header or footer table cell holds ordinary runs rather than
/// [`HFInline`], so the field has no other way to reach it (issue #2338).
/// XML 1.0 admits no such character, so no document text can contain it.
pub(crate) const PAGE_NUMBER_FIELD_CHAR: char = '\u{11}';

/// As [`PAGE_NUMBER_FIELD_CHAR`], for a `NUMPAGES` field's result: the
/// document's page count.
pub(crate) const TOTAL_PAGES_FIELD_CHAR: char = '\u{12}';

/// In-text marker for the number of a note in the text of its own content: the renderer
/// prints it in the style of the run (issue #2137).
pub(crate) const NOTE_NUMBER_CHAR: char = '\u{13}';

/// In-text marker for a check box of a legacy form field that is not checked: the
/// renderer draws a square in its place, as large as the text of its run (issue
/// #3000). Unicode keeps the character for the internal use of a program, so document
/// text does not hold it.
pub(crate) const EMPTY_BOX_CHAR: char = '\u{FDD2}';

/// As [`EMPTY_BOX_CHAR`], for a check box that is checked.
pub(crate) const CHECKED_BOX_CHAR: char = '\u{FDD3}';

/// A table.
#[derive(Debug, Clone, Default)]
pub struct Table {
    pub rows: Vec<TableRow>,
    pub column_widths: Vec<f64>,
    /// Number of leading rows that should repeat as the table header.
    pub header_row_count: usize,
    /// Number of rows above the repeating header that belong to the header
    /// block but must not repeat. Excel's `_xlnm.Print_Titles` can name a row
    /// below the sheet top; the rows above it print once, on the first page.
    pub non_repeating_header_row_count: usize,
    /// Optional block alignment for the table within the flow.
    pub alignment: Option<Alignment>,
    /// Default cell padding applied by the table when cells don't override it.
    pub default_cell_padding: Option<Insets>,
    /// When true, row heights should be derived from content instead of forced to
    /// the exact source row sizes. PowerPoint often renders slide tables this way.
    pub use_content_driven_row_heights: bool,
    /// Default vertical alignment for cells that don't override it.
    /// Excel prints cells bottom-aligned by default; Word/PowerPoint keep
    /// the renderer default (top).
    pub default_vertical_align: Option<CellVerticalAlign>,
    /// When true, a bottom-aligned cell rests its last line's descender on the
    /// row's bottom inset edge, as Excel prints. Only spreadsheet tables set
    /// this: Word's and PowerPoint's bottom-cell seating is unverified against
    /// native GT, so their emission must not change (issue #618).
    pub seats_bottom_aligned_text_on_descender: bool,
    /// The gap that descender seat never comes closer than to the row's bottom
    /// boundary, in points, however small the font (issues #1097, #1199). The
    /// independently measured floor matrix gives the remapped Calibri/Aptos
    /// family 3pt and the script-face theme family 4pt; later face-specific
    /// row-track mappings do not change that split. Zero for Word and
    /// PowerPoint tables, which take no descender seat at all.
    pub bottom_aligned_descent_floor_pt: f64,
    /// How borders are painted relative to the nominal grid boundary.
    pub border_paint_model: TableBorderPaintModel,
    /// When true, `<printOptions gridLines="1"/>` asks Excel to print its
    /// gridline hairline on every cell boundary of the printed range, under
    /// any explicit border styling (issue #622). Only spreadsheet tables set
    /// this, and it is honoured only together with
    /// `TableBorderPaintModel::ExcelBoundaryBands` machinery the
    /// gridlines reuse; Word/PowerPoint tables never print gridlines.
    pub prints_gridlines: bool,
    /// When true, `<printOptions headings="1"/>` prints Excel's row-number
    /// gutter and column-letter strip on every page (issue #623). The XLSX
    /// parser materializes both in the IR — the gutter as a prepended first
    /// column so the numbers flow with row pagination, and the letter strip
    /// as `rows[0]` — and codegen re-emits that first row as a
    /// `table.header(repeat: true)` above any print-title headers and paints
    /// GT's 1pt black print frame on the table's exterior boundaries.
    /// `header_row_count` and `non_repeating_header_row_count` keep counting
    /// from the first row AFTER the strip. Word/PowerPoint tables never set
    /// this.
    pub prints_headings: bool,
    /// When true, `<printOptions horizontalCentered="1"/>` centres the sheet's
    /// printed grid between the left and right print margins instead of
    /// printing it flush to the left one (issue #1110). Only spreadsheet
    /// tables set this; the columns it centres are the ones on this page, so
    /// a sheet split into column groups centres each group by its own width,
    /// as Excel prints it. Word/PowerPoint place a table box with
    /// [`Self::alignment`] instead.
    pub centers_between_print_margins: bool,
    /// The print scale **already** applied to a sheet's sizes, from an explicit
    /// percentage or page fitting (issues #1163, #1238). `None` on an unscaled
    /// sheet and on every Word/PowerPoint table.
    ///
    /// The parser folds the scale into every width, height and type size, so
    /// nothing downstream has to know it — except a rule Excel evaluates at
    /// the *declared* size and scales afterwards. Its wrapped-line advance is
    /// one: the sheet of issue #1163 prints its 14pt Segoe UI panel 17.22pt
    /// per line, which is the unscaled 21.00pt times this 0.82, not a whole
    /// number of points in the scaled domain. Its whole-point line seats and
    /// glyph advances follow the same order (issue #1238). Fitted sheet paint
    /// is another exception: Excel constructs the paper-space origin and its
    /// positive-axis background bleed before applying this scale (issue
    /// #1538), and paints each declared-width border band — 1pt `thin`, 2pt
    /// `medium`, 3pt `thick`, the 1pt run-end extension — multiplied by it
    /// (issue #1564).
    pub print_scale: Option<f64>,
}

/// How a table paints borders relative to its grid boundaries.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
pub enum TableBorderPaintModel {
    /// Typst's native border stroke, centred on the boundary.
    #[default]
    CenteredStroke,
    /// Excel's printed bands, measured in #619 on the positive axis side for
    /// thin rules and with weight-specific offsets for wider rules.
    ExcelBoundaryBands,
    /// Word's filled border rectangles, anchored at the boundary and painted
    /// on its positive-axis side (issue #724).
    WordPositiveAxisBands,
}

/// A table row.
#[derive(Debug, Clone)]
pub struct TableRow {
    pub cells: Vec<TableCell>,
    /// The row's fixed height in points, from a `w:trHeight` whose
    /// `@w:hRule` is `exact`. In Word the rule above the row is part of it, and the
    /// widest lower margin of its cells comes on top.
    pub height: Option<f64>,
    /// The row's floor in points. Word supplies it through a `w:trHeight`
    /// whose `@w:hRule` is `atLeast` or omitted. PowerPoint supplies
    /// the same growable constraint through `a:tr/@h`. A row can grow past
    /// its minimum for taller content (issues #965 and #1253). The minimum
    /// includes the cell margins and excludes the rule above a Word row.
    /// When the minimum itself spans pages, the renderer limits the space
    /// reserved inside the margins to Word's maximum of 1,584pt (#3185).
    pub minimum_height: Option<f64>,
    /// Word's `w:cantSplit`: the row moves whole to the next page rather
    /// than continuing there (issue #2217).
    pub cant_split: bool,
}

/// Glyphs the parser records in [`TableCell::icon_text`] for the icons of
/// Excel's icon sets. The renderer draws the shape that each one stands for
/// and not the character.
pub const ICON_ARROW_UP: &str = "\u{25B2}"; // ▲ black up-pointing triangle
pub const ICON_ARROW_DOWN: &str = "\u{25BC}"; // ▼ black down-pointing triangle
pub const ICON_ARROW_RIGHT: &str = "\u{25B6}"; // ▶ black right-pointing triangle
pub const ICON_ARROW_UP_RIGHT: &str = "\u{25E5}"; // ◥ black upper-right triangle
pub const ICON_ARROW_DOWN_RIGHT: &str = "\u{25E2}"; // ◢ black lower-right triangle

/// Glyph the parser records for the circular icon sets — traffic lights and
/// signs. Excel draws these as filled discs rather than characters, so the
/// renderer recognizes this marker the same way it does the arrows (#536).
pub const ICON_CIRCLE: &str = "\u{25CF}"; // ● black circle

pub(crate) const ICON_LIGHT: &str = "\u{25C9}"; // ◉ a light in a black case
pub(crate) const ICON_DIAMOND: &str = "\u{25C6}"; // ◆
pub(crate) const ICON_WARNING: &str = "\u{26A0}"; // ⚠ a triangle without a mark
pub(crate) const ICON_CROSS: &str = "\u{2717}"; // ✗
pub(crate) const ICON_MARK: &str = "!";
pub(crate) const ICON_CHECK: &str = "\u{2713}"; // ✓
pub(crate) const ICON_DISC_CROSS: &str = "\u{2297}"; // ⊗ white on a disc
pub(crate) const ICON_DISC_MARK: &str = "\u{2757}"; // ❗ white on a disc
pub(crate) const ICON_DISC_CHECK: &str = "\u{2611}"; // ☑ white on a disc
pub(crate) const ICON_FLAG: &str = "\u{2691}"; // ⚑
pub(crate) const ICON_STAR: &str = "\u{2605}"; // ★
pub(crate) const ICON_HALF_STAR: &str = "\u{2BEA}"; // ⯪
pub(crate) const ICON_TRIANGLE_DOWN: &str = "\u{25BE}"; // ▾
pub(crate) const ICON_DASH: &str = "\u{25AC}"; // ▬
pub(crate) const ICON_TRIANGLE_UP: &str = "\u{25B4}"; // ▴
/// Four bars, of which none up to all are filled.
pub(crate) const ICON_RATINGS: [&str; 5] =
    ["\u{2581}", "\u{2582}", "\u{2583}", "\u{2585}", "\u{2587}"]; // ▁▂▃▅▇
/// A disc, of which none up to four quarters are filled.
pub(crate) const ICON_QUARTERS: [&str; 5] =
    ["\u{25CB}", "\u{25D4}", "\u{25D1}", "\u{25D5}", "\u{2B24}"]; // ○◔◑◕⬤
/// Four boxes, of which none up to all are filled.
pub(crate) const ICON_BOXES: [&str; 5] =
    ["\u{25A1}", "\u{2596}", "\u{2584}", "\u{2599}", "\u{2588}"]; // □▖▄▙█

/// The side of an icon in points, up to each size of the cell's font. The face
/// makes no difference.
const ICON_SIZES: [(f64, f64); 17] = [
    (6.0, 6.0),
    (7.0, 7.0),
    (8.0, 9.0),
    (9.0, 10.0),
    (10.0, 11.0),
    (13.0, 12.0),
    (15.0, 15.0),
    (17.0, 16.0),
    (18.0, 18.0),
    (19.0, 20.0),
    (20.0, 21.0),
    (22.0, 22.0),
    (24.0, 24.0),
    (26.0, 27.0),
    (28.0, 29.0),
    (32.0, 33.0),
    (36.0, 37.0),
];

/// How large Excel prints the icon of a cell, read from exports of Excel for
/// Mac 16.118.
pub(crate) fn icon_size_pt(font_size: f64) -> f64 {
    ICON_SIZES
        .iter()
        .find(|(largest, _)| font_size <= *largest)
        .map_or(font_size.round() + 1.0, |(_, size)| *size)
}

/// The paint Excel gives one icon-set icon that it prints as a shaded sprite.
///
/// Excel's arrows are not flat shapes: the interior ramps between two colours
/// down the icon box's diagonal, and the silhouette carries a flat outline in a
/// saturated dark hue of its own that is *not* a darkening of the interior —
/// the amber band's is `#D87103` against an interior around `#FEE489`.
/// [`TableCell::icon_color`] can only carry one colour, so a band measured
/// against a native export carries this beside it (issue #1134).
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct IconShading {
    /// Interior colour at the icon box's top-left corner.
    pub fill_start: Color,
    /// Interior colour at its bottom-right corner.
    pub fill_end: Color,
    /// The silhouette's outline, one flat colour across the whole sprite.
    pub outline: Color,
}

/// A data bar rendering within a cell (conditional formatting).
#[derive(Debug, Clone, PartialEq)]
pub struct DataBarInfo {
    /// Bar color.
    pub color: Color,
    /// Fill percentage in percentage points from 0.0 to 100.0.
    pub fill_pct: f64,
    /// Whether the color fades towards the end of the bar.
    pub is_gradient: bool,
    /// The line around the bar.
    pub border_color: Option<Color>,
    /// Whether bars start from the right edge of the cell.
    pub is_right_to_left: bool,
    /// Whether this bar runs against the direction: from the axis, or without
    /// one from the far edge, back towards the edge where bars start.
    pub is_reversed: bool,
    /// The line between the bars of negative and of positive values.
    pub axis: Option<DataBarAxis>,
}

impl DataBarInfo {
    /// A bar that fades from the left edge of its cell to the right.
    pub fn new(color: Color, fill_pct: f64) -> Self {
        Self {
            color,
            fill_pct,
            is_gradient: true,
            border_color: None,
            is_right_to_left: false,
            is_reversed: false,
            axis: None,
        }
    }
}

/// The axis that negative and positive data bars share.
#[derive(Debug, Clone, PartialEq)]
pub struct DataBarAxis {
    /// How far the axis is from the edge where bars start, in percentage
    /// points from 0.0 to 100.0.
    pub position_pct: f64,
    /// `None` for an axis that takes its place without being drawn.
    pub color: Option<Color>,
}

/// What a sparkline draws for its values.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum SparklineKind {
    Line,
    /// A column for each value, up or down from zero.
    Column,
    /// Blocks of one size, up for a positive and down for a negative value.
    WinLoss,
}

/// The value at the lower or at the upper edge of a sparkline.
#[derive(Debug, Clone, Copy, PartialEq)]
pub enum SparklineEdge {
    /// The lowest or the highest value of the sparkline itself.
    OwnValues,
    /// That of all sparklines that share the scale.
    Group(f64),
    /// A value that the author chose, whatever the data are.
    Stated(f64),
}

/// A sparkline painted inside a spreadsheet cell.
#[derive(Debug, Clone, PartialEq)]
pub struct SparklineInfo {
    pub kind: SparklineKind,
    /// Source values in display order. `None` leaves a gap.
    pub values: Vec<Option<f64>>,
    /// Series colour after workbook-theme resolution.
    pub color: Color,
    /// The colours of the points that are marked: of a marker on a line, or
    /// of the column itself. Points beyond the end of the list are not marked.
    pub point_colors: Vec<Option<Color>>,
    /// The thickness of a line in points.
    pub line_weight_pt: f64,
    pub lower_edge: SparklineEdge,
    pub upper_edge: SparklineEdge,
    /// The line along zero.
    pub axis_color: Option<Color>,
    /// Whether a line goes on over the places without a value.
    pub joins_gaps: bool,
}

impl SparklineInfo {
    /// A bare line.
    pub fn line(values: Vec<Option<f64>>, color: Color) -> Self {
        Self {
            kind: SparklineKind::Line,
            values,
            color,
            point_colors: Vec::new(),
            line_weight_pt: 0.75,
            lower_edge: SparklineEdge::OwnValues,
            upper_edge: SparklineEdge::OwnValues,
            axis_color: None,
            joins_gaps: false,
        }
    }

    /// The colour of a marked point.
    pub fn point_color(&self, index: usize) -> Option<Color> {
        self.point_colors.get(index).copied().flatten()
    }
}

/// Vertical alignment within a table cell.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum CellVerticalAlign {
    Top,
    Center,
    Bottom,
}

/// Insets/padding in points.
#[derive(Debug, Clone, Copy, PartialEq, Default)]
pub struct Insets {
    pub top: f64,
    pub right: f64,
    pub bottom: f64,
    pub left: f64,
}

/// How far an unwrapped worksheet line reaches, and what priced it.
///
/// Excel for Mac advances every sheet glyph a whole point, so a line's true
/// extent is the sum of its glyph advances each rounded to one — the quantity
/// that decides whether the line crosses a page-column boundary and continues
/// on the next (issue #1659). Where every run's face resolves on this host the
/// parser prices exactly that sum; where one does not it falls back to a
/// face-independent estimate, which cannot settle a boundary case on its own
/// and is marked so its reader can grant it the slack it needs (issue #1714).
#[derive(Debug, Clone, Copy, PartialEq)]
pub enum SheetLineExtent {
    /// The whole-point advance sum of the faces the line's runs resolve to.
    Measured(f64),
    /// The face-independent ASCII-ratio estimate, which runs under the
    /// resolved face's own advances.
    Estimated(f64),
}

/// Slack, in points, an [`SheetLineExtent::Estimated`] extent is granted
/// before it is taken to reach a point. The ASCII-ratio estimate runs
/// 0.6–9.1pt under the face's own advances on the 1,000 occupation strings of
/// `1000-customers.xlsx` (mean 4.7pt at Malgun Gothic 12); with 6pt of slack
/// no line the native export continues is taken for one that ends before the
/// boundary on that corpus, while a line ending well inside its reach — row
/// 1001's `Direct Creative Liaison`, 26pt short of it — still counts as
/// reaching nothing (issue #1714).
const ESTIMATED_LINE_REACH_TOLERANCE_PT: f64 = 6.0;

impl SheetLineExtent {
    /// How far the line may be taken to paint from its cell's own left
    /// gridline.
    ///
    /// [`Self::Measured`] uses the whole-point advance sum directly, even
    /// at a page-column boundary (#1659). [`Self::Estimated`] adds 6pt of
    /// slack because the ASCII width estimate can fall short of the actual
    /// advances (#1714).
    #[must_use]
    pub fn reach_pt(self) -> f64 {
        match self {
            Self::Measured(width_pt) => width_pt,
            Self::Estimated(width_pt) => width_pt + ESTIMATED_LINE_REACH_TOLERANCE_PT,
        }
    }
}

/// A table cell.
#[derive(Debug, Clone)]
pub struct TableCell {
    pub content: Vec<Block>,
    pub col_span: u32,
    pub row_span: u32,
    pub border: Option<CellBorder>,
    /// The rules between the corners of a Word table cell. They take no room.
    pub diagonals: Option<Box<CellDiagonals>>,
    pub background: Option<Color>,
    /// Opacity declared by the cell background color, from transparent `0.0`
    /// through opaque `1.0`. `None` keeps the legacy opaque paint.
    pub background_alpha: Option<f64>,
    /// DataBar conditional formatting render info.
    pub data_bar: Option<DataBarInfo>,
    /// Excel x14 sparkline painted over the cell without affecting layout.
    pub sparkline: Option<SparklineInfo>,
    /// The glyph that stands for the cell's icon of an icon set.
    pub icon_text: Option<String>,
    /// Fill color of the IconSet symbol (Excel draws icons in band colors).
    ///
    /// This is the band's flat stand-in, and the whole of its paint only for a
    /// band with no [`Self::icon_shading`].
    pub icon_color: Option<Color>,
    /// Excel's measured sprite paint for this band, where a native export has
    /// been read. `None` leaves the icon flat in [`Self::icon_color`].
    pub icon_shading: Option<IconShading>,
    /// Width in points that an unwrapped cell's single line paints across
    /// before it is clipped. `None` when the text fits its column and needs no
    /// clip box.
    ///
    /// Excel never moves a `wrapText="false"` cell's text to a second line, so
    /// this is what varies instead of the line count. A general/left cell paints
    /// on across consecutive empty columns to its right, giving its own column
    /// plus those; a centred or right-aligned cell, and any cell whose neighbour
    /// is occupied, gets its own column width alone and is clipped at its edge.
    pub spill_width: Option<f64>,
    /// How far left of this cell's own gridline, in points, the unwrapped line
    /// it continues began. Set only on the first cell of a page-column that
    /// carries the tail of a spill started on an earlier page-column: Excel
    /// prints the whole line again there, shifted left by the width already
    /// printed, and clips it at the page-column's edge (issue #1381). `None`
    /// on every cell that paints its own line.
    pub spill_continuation_offset_pt: Option<f64>,
    /// How far the unwrapped line itself extends, in points, from the cell's
    /// own left gridline to the end of its text, inset included. Set together
    /// with `spill_width`, which is the *reach* the line may paint across —
    /// whole columns, so a short line in a wide reach ends well before the
    /// reach does. Column pagination reads this to decide whether the line
    /// actually crosses a page-column boundary and continues there; `None` on
    /// a cell that paints no unwrapped line, and on table formats that never
    /// spill.
    pub spill_line_extent: Option<SheetLineExtent>,
    /// Vertical alignment of cell content.
    pub vertical_align: Option<CellVerticalAlign>,
    /// Optional cell padding override in points.
    pub padding: Option<Insets>,
    /// Whether the worksheet row this cell sits in carries Excel's
    /// `thickBot="1"` flag. Excel rests every bottom-aligned line of such a
    /// row one sheet point higher than in an unflagged row, whatever the
    /// cell's own bottom border weighs (issue #1545). Never set on
    /// Word/PowerPoint cells.
    pub row_has_thick_bottom: bool,
    /// Whether the worksheet cell carries Excel's `wrapText="1"` alignment
    /// flag. Excel starts a centred line one sheet point further left in a
    /// wrapped cell than in an unwrapped one of the same width and text
    /// (issue #1600); the renderer needs the flag because an unwrapped cell
    /// whose text fits leaves no other trace of it. Never set on
    /// Word/PowerPoint cells.
    pub wraps_text: bool,
}

impl Default for TableCell {
    fn default() -> Self {
        Self {
            content: Vec::new(),
            col_span: 1,
            row_span: 1,
            border: None,
            diagonals: None,
            background: None,
            background_alpha: None,
            data_bar: None,
            sparkline: None,
            icon_text: None,
            icon_color: None,
            icon_shading: None,
            spill_width: None,
            spill_continuation_offset_pt: None,
            spill_line_extent: None,
            vertical_align: None,
            padding: None,
            row_has_thick_bottom: false,
            wraps_text: false,
        }
    }
}

/// Cell border specification.
#[derive(Debug, Clone, PartialEq, Default)]
pub struct CellBorder {
    pub top: Option<BorderSide>,
    pub bottom: Option<BorderSide>,
    pub left: Option<BorderSide>,
    pub right: Option<BorderSide>,
}

/// The rules between the corners of a Word table cell (`w:tl2br` and `w:tr2bl`).
///
/// They run in the room that the rules around the cell leave, over its text. A row that
/// continues on the next page has them in each of its parts.
#[derive(Debug, Clone, PartialEq, Default)]
pub struct CellDiagonals {
    /// From the upper left to the lower right corner.
    pub falling: Option<BorderSide>,
    /// From the upper right to the lower left corner.
    pub rising: Option<BorderSide>,
    /// The distance of the upper corners from the rule above the row, in points.
    pub top_inset_pt: f64,
}

/// Border line style (dash pattern).
///
/// The first block is the cross-format set: Word `w:val` and Excel border
/// styles map onto it, and so do the three DrawingML presets that share its
/// names. The second block exists because DrawingML has more distinct dash
/// rhythms than that set can name — `lgDash` (8w on) and `sysDash` (3w on)
/// are not the same line as `dash` (4w on), and folding them together renders
/// one preset as another (issue #758). Word and Excel never produce them.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
pub enum BorderLineStyle {
    #[default]
    Solid,
    /// DrawingML `dash`.
    Dashed,
    /// DrawingML `dot`.
    Dotted,
    /// DrawingML `dashDot`.
    DashDot,
    /// No DrawingML preset maps here; Word `dotDotDash` and its Excel kin do.
    DashDotDot,
    Double,
    /// The source explicitly disables the outline. Shape codegen preserves
    /// this separately from an omitted stroke, which retains Typst defaults.
    None,
    /// DrawingML `sysDot`.
    SystemDot,
    /// DrawingML `sysDash`.
    SystemDash,
    /// DrawingML `lgDash`.
    LargeDash,
    /// DrawingML `sysDashDot`.
    SystemDashDot,
    /// DrawingML `lgDashDot`.
    LargeDashDot,
    /// DrawingML `sysDashDotDot`.
    SystemDashDotDot,
    /// DrawingML `lgDashDotDot`.
    LargeDashDotDot,
}

/// How a stroke turns a corner.
///
/// DrawingML spells this as at most one of `a:round`, `a:bevel` or `a:miter`
/// inside `a:ln`; naming none of them selects `Round`, which is why that is the
/// default here (issue #1090).
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
pub enum LineJoin {
    #[default]
    Round,
    Bevel,
    Miter,
}

/// A single border side.
///
/// `join` and `cap` describe a DrawingML `a:ln` and only shape and picture
/// outlines render them; Word and Excel have no corresponding border property,
/// so their sides leave both at the default and their codegen never writes
/// them out.
#[derive(Debug, Clone, PartialEq)]
pub struct BorderSide {
    pub width: f64,
    pub color: Color,
    pub style: BorderLineStyle,
    pub join: LineJoin,
    /// End geometry from `a:ln/@cap`, resolved against the `<a:lnRef>` theme
    /// line. `Flat` is both DrawingML's own default and Typst's, so it is the
    /// only value the codegen leaves unwritten (issue #1682).
    pub cap: LineCap,
}

/// Fractions of the source image cropped away from each edge.
#[derive(Debug, Clone, Copy, PartialEq, Default)]
pub struct ImageCrop {
    pub left: f64,
    pub top: f64,
    pub right: f64,
    pub bottom: f64,
}

impl ImageCrop {
    pub fn is_empty(&self) -> bool {
        self.left == 0.0 && self.top == 0.0 && self.right == 0.0 && self.bottom == 0.0
    }
}

/// DrawingML destination offsets, as signed fractions of the picture frame.
/// Positive values inset the source; negative values expand it before clipping.
#[derive(Debug, Clone, Copy, PartialEq, Default)]
pub struct ImageFillRect {
    pub left: f64,
    pub top: f64,
    pub right: f64,
    pub bottom: f64,
}

/// Picture-frame outline retained separately from image clipping. The line and the shadow of the
/// picture follow it.
#[derive(Debug, Clone)]
pub struct ImageStrokeOutline {
    pub geometry: ImageOutlineGeometry,
    /// DrawingML line-paint opacity, independent of the image's alpha.
    pub opacity: Option<f64>,
}

#[derive(Debug, Clone)]
pub enum ImageOutlineGeometry {
    Rectangle,
    Ellipse,
    RoundedRectangle {
        radius_fraction: f64,
    },
    /// Normalized frame-space paths, before the picture's flip/rotation.
    Path {
        subpaths: Vec<Subpath>,
    },
}

/// What a document says about one of its drawings to a reader who cannot see it.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub struct DrawingDescription {
    /// The alternative text. `None` where the document states none or a blank one.
    pub alt_text: Option<String>,
    /// The name of the drawing in the document, such as "Picture 3".
    pub name: Option<String>,
    /// Whether the document marks the drawing as decorative, so that a reader may pass
    /// over it.
    pub is_decorative: bool,
}

/// Image data.
#[derive(Debug, Clone)]
pub struct ImageData {
    pub data: Vec<u8>,
    /// Clockwise rotation in degrees about the image's centre: the picture's
    /// own `a:xfrm/@rot`, composed with the angle of any rotated ancestor
    /// `<p:grpSp>` in PPTX. `None` means upright (issues #682, #895, #1366).
    pub rotation_deg: Option<f64>,
    /// Mirror the picture left-to-right across its frame's vertical axis, for
    /// fixed PPTX pictures, inline DOCX pictures and the pictures of DOCX drawing
    /// groups. DrawingML stores this as `a:xfrm/@flipH`; the frame is flipped after
    /// source crop and geometry clipping, before its rotation (issues #1017, #3038).
    pub flip_h: bool,
    /// Mirror the picture top-to-bottom across its frame's horizontal axis
    /// (`a:xfrm/@flipV`; issues #1017, #3038).
    pub flip_v: bool,
    pub format: ImageFormat,
    /// Width of the picture's frame in points. For [`Block::Image`] and
    /// [`Block::InlineImages`] it is the room on the line, which stays upright
    /// when `rotation_deg` turns the picture in it (issue #3039).
    pub width: Option<f64>,
    /// Height of the picture's frame in points, as the width.
    pub height: Option<f64>,
    pub crop: Option<ImageCrop>,
    /// Optional border stroke around the image.
    pub stroke: Option<BorderSide>,
    /// Fixed-frame outline; absent means a rectangular picture border.
    pub stroke_outline: Option<ImageStrokeOutline>,
    /// Horizontal placement inherited from the containing paragraph
    /// (flow documents); None renders at the flow default (left).
    pub alignment: Option<Alignment>,
    /// Clip geometry from the picture's `<a:prstGeom>` (crop to shape).
    pub clip_shape: Option<ImageClipShape>,
    /// Stretch the cropped source into this rectangle before shape clipping.
    /// For [`Block::Image`] and [`Block::InlineImages`] it is where the picture
    /// lies in its room before it is turned and mirrored about its own centre;
    /// it is cut off above and below the room, not beside it (issue #3038).
    pub fill_rect: Option<ImageFillRect>,
    /// Outer shadow effect (`a:effectLst/a:outerShdw` on `p:pic`).
    pub shadow: Option<Shadow>,
    /// Vertical gaps declared by the containing paragraph's `w:spacing`
    /// (flow documents). Word advances a picture paragraph by the picture
    /// plus these, so they have to survive the paragraph being dropped.
    pub paragraph_spacing: Option<ImageParagraphSpacing>,
    /// Horizontal indents declared by the containing paragraph's `w:ind`
    /// (flow documents). A picture is a glyph-like inline object, so it starts
    /// where that paragraph's line of text would.
    pub paragraph_indent: Option<ImageParagraphIndent>,
    pub description: DrawingDescription,
}

/// The `w:ind` of the paragraph that held an inline picture, in points.
///
/// `first_line` is signed: a hanging indent is a negative first line, as in
/// [`ParagraphStyle::indent_first_line`].
#[derive(Debug, Clone, Copy, Default, PartialEq)]
pub struct ImageParagraphIndent {
    pub left: f64,
    pub right: f64,
    pub first_line: f64,
}

/// The `w:spacing` of the paragraph that held an inline picture, in points.
///
/// Kept apart from [`ImageData::alignment`] because a group of pictures in one
/// paragraph shares a single gap above and below rather than one per picture.
#[derive(Debug, Clone, Copy, Default, PartialEq)]
pub struct ImageParagraphSpacing {
    pub before: Option<f64>,
    pub after: Option<f64>,
}

/// Supported **preset** picture clip geometries (PowerPoint "crop to shape").
///
/// A custom `a:custGeom` crop, or a preset that none of these describe, is cut out of the
/// picture along its path instead and never reaches this enum (issue #872).
#[derive(Debug, Clone, Copy, PartialEq)]
pub enum ImageClipShape {
    /// Rounded rectangle with the corner radius as a fraction of the
    /// shorter side (PowerPoint's roundRect `adj`, default 1/6 ≈ 0.1667).
    RoundedRect(f64),
    Ellipse,
}

/// Supported image formats.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum ImageFormat {
    Png,
    Jpeg,
    Gif,
    Bmp,
    Tiff,
    Svg,
}

impl ImageFormat {
    /// Return the file extension for this image format.
    pub fn extension(&self) -> &'static str {
        match self {
            Self::Png => "png",
            Self::Jpeg => "jpeg",
            Self::Gif => "gif",
            Self::Bmp => "bmp",
            Self::Tiff => "tiff",
            Self::Svg => "svg",
        }
    }
}

/// A node in a SmartArt diagram with hierarchy depth.
#[derive(Debug, Clone, PartialEq)]
pub struct SmartArtNode {
    /// The text content of this node.
    pub text: String,
    /// Depth in the hierarchy (0 = top-level node).
    pub depth: usize,
}

/// SmartArt diagram content extracted from a presentation.
///
/// Contains nodes extracted from the SmartArt data model with hierarchy
/// information derived from the connection list.
/// Rendered as an indented tree or numbered steps since full SmartArt
/// layout engines are not feasible in a pure-Rust converter.
#[derive(Debug, Clone)]
pub struct SmartArt {
    /// Nodes extracted from SmartArt data points with hierarchy depth.
    pub items: Vec<SmartArtNode>,
    pub description: DrawingDescription,
}

/// A single stop in a gradient fill.
#[derive(Debug, Clone)]
pub struct GradientStop {
    /// Position along the gradient axis, from 0.0 (start) to 1.0 (end).
    pub position: f64,
    /// Color at this stop.
    pub color: Color,
    /// Opacity before any whole-fill mask, from 0.0 to 1.0. `None` means opaque.
    pub opacity: Option<f64>,
}

/// A linear gradient fill.
#[derive(Debug, Clone)]
pub struct GradientFill {
    /// Gradient color stops. The renderer orders them by position.
    pub stops: Vec<GradientStop>,
    /// Angle of the linear gradient in degrees (0 = left-to-right, 90 = top-to-bottom).
    pub angle: f64,
}

/// One of the preset DrawingML patterns from `ST_PresetPatternVal`.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum PatternPreset {
    Percent5,
    Percent10,
    Percent20,
    Percent25,
    Percent30,
    Percent40,
    Percent50,
    Percent60,
    Percent70,
    Percent75,
    Percent80,
    Percent90,
    Horizontal,
    Vertical,
    LightHorizontal,
    LightVertical,
    DarkHorizontal,
    DarkVertical,
    NarrowHorizontal,
    NarrowVertical,
    DashedHorizontal,
    DashedVertical,
    Cross,
    DownwardDiagonal,
    UpwardDiagonal,
    LightDownwardDiagonal,
    LightUpwardDiagonal,
    DarkDownwardDiagonal,
    DarkUpwardDiagonal,
    WideDownwardDiagonal,
    WideUpwardDiagonal,
    DashedDownwardDiagonal,
    DashedUpwardDiagonal,
    DiagonalCross,
    SmallCheck,
    LargeCheck,
    SmallGrid,
    LargeGrid,
    DotGrid,
    SmallConfetti,
    LargeConfetti,
    HorizontalBrick,
    DiagonalBrick,
    SolidDiamond,
    OpenDiamond,
    DottedDiamond,
    Plaid,
    Sphere,
    Weave,
    Divot,
    Shingle,
    Wave,
    Trellis,
    ZigZag,
}

impl PatternPreset {
    /// Every preset defined by DrawingML's `ST_PresetPatternVal`.
    pub const ALL: [Self; 54] = [
        Self::Percent5,
        Self::Percent10,
        Self::Percent20,
        Self::Percent25,
        Self::Percent30,
        Self::Percent40,
        Self::Percent50,
        Self::Percent60,
        Self::Percent70,
        Self::Percent75,
        Self::Percent80,
        Self::Percent90,
        Self::Horizontal,
        Self::Vertical,
        Self::LightHorizontal,
        Self::LightVertical,
        Self::DarkHorizontal,
        Self::DarkVertical,
        Self::NarrowHorizontal,
        Self::NarrowVertical,
        Self::DashedHorizontal,
        Self::DashedVertical,
        Self::Cross,
        Self::DownwardDiagonal,
        Self::UpwardDiagonal,
        Self::LightDownwardDiagonal,
        Self::LightUpwardDiagonal,
        Self::DarkDownwardDiagonal,
        Self::DarkUpwardDiagonal,
        Self::WideDownwardDiagonal,
        Self::WideUpwardDiagonal,
        Self::DashedDownwardDiagonal,
        Self::DashedUpwardDiagonal,
        Self::DiagonalCross,
        Self::SmallCheck,
        Self::LargeCheck,
        Self::SmallGrid,
        Self::LargeGrid,
        Self::DotGrid,
        Self::SmallConfetti,
        Self::LargeConfetti,
        Self::HorizontalBrick,
        Self::DiagonalBrick,
        Self::SolidDiamond,
        Self::OpenDiamond,
        Self::DottedDiamond,
        Self::Plaid,
        Self::Sphere,
        Self::Weave,
        Self::Divot,
        Self::Shingle,
        Self::Wave,
        Self::Trellis,
        Self::ZigZag,
    ];

    /// Parse the serialized value of DrawingML's `ST_PresetPatternVal`.
    pub(crate) fn from_ooxml(value: &str) -> Option<Self> {
        Some(match value {
            "pct5" => Self::Percent5,
            "pct10" => Self::Percent10,
            "pct20" => Self::Percent20,
            "pct25" => Self::Percent25,
            "pct30" => Self::Percent30,
            "pct40" => Self::Percent40,
            "pct50" => Self::Percent50,
            "pct60" => Self::Percent60,
            "pct70" => Self::Percent70,
            "pct75" => Self::Percent75,
            "pct80" => Self::Percent80,
            "pct90" => Self::Percent90,
            "horz" => Self::Horizontal,
            "vert" => Self::Vertical,
            "ltHorz" => Self::LightHorizontal,
            "ltVert" => Self::LightVertical,
            "dkHorz" => Self::DarkHorizontal,
            "dkVert" => Self::DarkVertical,
            "narHorz" => Self::NarrowHorizontal,
            "narVert" => Self::NarrowVertical,
            "dashHorz" => Self::DashedHorizontal,
            "dashVert" => Self::DashedVertical,
            "cross" => Self::Cross,
            "dnDiag" => Self::DownwardDiagonal,
            "upDiag" => Self::UpwardDiagonal,
            "ltDnDiag" => Self::LightDownwardDiagonal,
            "ltUpDiag" => Self::LightUpwardDiagonal,
            "dkDnDiag" => Self::DarkDownwardDiagonal,
            "dkUpDiag" => Self::DarkUpwardDiagonal,
            "wdDnDiag" => Self::WideDownwardDiagonal,
            "wdUpDiag" => Self::WideUpwardDiagonal,
            "dashDnDiag" => Self::DashedDownwardDiagonal,
            "dashUpDiag" => Self::DashedUpwardDiagonal,
            "diagCross" => Self::DiagonalCross,
            "smCheck" => Self::SmallCheck,
            "lgCheck" => Self::LargeCheck,
            "smGrid" => Self::SmallGrid,
            "lgGrid" => Self::LargeGrid,
            "dotGrid" => Self::DotGrid,
            "smConfetti" => Self::SmallConfetti,
            "lgConfetti" => Self::LargeConfetti,
            "horzBrick" => Self::HorizontalBrick,
            "diagBrick" => Self::DiagonalBrick,
            "solidDmnd" => Self::SolidDiamond,
            "openDmnd" => Self::OpenDiamond,
            "dotDmnd" => Self::DottedDiamond,
            "plaid" => Self::Plaid,
            "sphere" => Self::Sphere,
            "weave" => Self::Weave,
            "divot" => Self::Divot,
            "shingle" => Self::Shingle,
            "wave" => Self::Wave,
            "trellis" => Self::Trellis,
            "zigZag" => Self::ZigZag,
            _ => return None,
        })
    }
}

/// A DrawingML preset pattern with foreground and background colors.
#[derive(Debug, Clone)]
pub struct PatternFill {
    pub preset: PatternPreset,
    pub foreground: Color,
    pub background: Color,
    /// Opacity of the repeated motif, from 0 to 1. Defaults to opaque.
    pub foreground_opacity: Option<f64>,
    /// Opacity of the field behind the motif, from 0 to 1. Defaults to opaque.
    pub background_opacity: Option<f64>,
}

impl PatternFill {
    /// A pattern with two opaque paints.
    pub const fn new(preset: PatternPreset, foreground: Color, background: Color) -> Self {
        Self {
            preset,
            foreground,
            background,
            foreground_opacity: None,
            background_opacity: None,
        }
    }
}

/// An outer shadow effect on a shape.
#[derive(Debug, Clone)]
pub struct Shadow {
    /// Blur radius in points.
    pub blur_radius: f64,
    /// Distance from the shape in points.
    pub distance: f64,
    /// Direction angle in degrees (0 = right, 90 = down, 180 = left, 270 = up).
    pub direction: f64,
    /// Shadow color.
    pub color: Color,
    /// Opacity from 0.0 (fully transparent) to 1.0 (fully opaque).
    pub opacity: f64,
}

/// A supported DrawingML top/front-face bevel.
///
/// The current renderer models the default circular bevel under an
/// orthographic, top-directed three-point light rig. `width` is how far the
/// bevel reaches into the face; `height` is how far it rises above it. Rendering
/// is currently limited to rectangles with a solid, gradient, or pattern fill;
/// other shape kinds and unfilled shapes carry this value without drawing a
/// rim.
#[derive(Debug, Clone)]
pub struct TopBevel {
    pub width: f64,
    pub height: f64,
    /// Rotation of the light rig around the viewing axis, in degrees.
    pub light_rig_rotation_deg: f64,
}

/// What a chart axis, gridline, or marker declares for its outline.
///
/// The three states distinguish an absent declaration, explicit suppression,
/// and stated styling, as for [`ChartAreaOutline`]. Axes/gridlines use their
/// automatic stroke when undeclared; markers default to no outline. Absent
/// optional gridlines are also suppressed.
#[derive(Debug, Clone, Copy, PartialEq, Default)]
pub enum ChartLine {
    /// The part states no `<a:ln>`; axes/gridlines use their automatic stroke,
    /// while markers retain their default of no outline.
    #[default]
    Automatic,
    /// Draw nothing: the line declares `<a:noFill/>`, or its optional
    /// chart element (such as major gridlines) is absent.
    Suppressed,
    /// A stated line. An omitted width or colour keeps its automatic value.
    Explicit {
        width_pt: Option<f64>,
        color: Option<Color>,
        /// Opacity from `<a:alpha>`: 0.0 is transparent and 1.0 is opaque.
        /// `None` keeps the line opaque.
        alpha: Option<f64>,
    },
}

/// Basic geometric shape.
#[derive(Debug, Clone)]
pub struct Shape {
    pub kind: ShapeKind,
    pub fill: Option<Color>,
    /// Gradient fill for the shape (takes precedence over solid fill when present).
    pub gradient_fill: Option<GradientFill>,
    /// DrawingML preset pattern fill (takes precedence over gradient and solid fills).
    pub pattern_fill: Option<PatternFill>,
    pub stroke: Option<BorderSide>,
    /// Rotation angle in degrees (clockwise).
    pub rotation_deg: Option<f64>,
    /// Fill opacity from 0.0 (fully transparent) to 1.0 (fully opaque). It
    /// scales a solid fill and every stop of a gradient fill alike.
    pub opacity: Option<f64>,
    /// Outline opacity from the line paint's `<a:alpha>`, independent of the
    /// fill's. `None` keeps the outline opaque.
    pub stroke_opacity: Option<f64>,
    /// Outer shadow effect.
    pub shadow: Option<Shadow>,
    /// Top/front-face bevel effect (rendered on filled rectangles only).
    pub top_bevel: Option<TopBevel>,
    pub description: DrawingDescription,
}

/// Shape types.
#[derive(Debug, Clone)]
pub enum ShapeKind {
    Rectangle,
    Ellipse,
    /// Straight line from `(x1,y1)` to `(x2,y2)` in points, relative to element's top-left.
    Line {
        x1: f64,
        y1: f64,
        x2: f64,
        y2: f64,
        head_end: ArrowHead,
        tail_end: ArrowHead,
    },
    /// Multi-segment polyline in points, relative to element's top-left.
    Polyline {
        points: Vec<(f64, f64)>,
        head_end: ArrowHead,
        tail_end: ArrowHead,
    },
    /// Rectangle with rounded corners. `radius_fraction` is relative to `min(width, height)`.
    RoundedRectangle {
        radius_fraction: f64,
    },
    /// Arbitrary polygon defined by vertices normalized to 0.0–1.0 relative to the bounding box.
    Polygon {
        vertices: Vec<(f64, f64)>,
    },
    /// Several subpaths filled as one path under the even-odd rule, so an
    /// inner boundary carves a hole rather than painting solid.
    ///
    /// This is what a DrawingML `a:custGeom` or a preset without a kind of its own is:
    /// its `a:pathLst` may hold separate `a:path` elements, and one `a:path` may hold
    /// several subpaths.
    /// Vertices are normalized to 0.0-1.0 of the bounding box, like
    /// [`ShapeKind::Polygon`] (issue #870).
    Path {
        subpaths: Vec<Subpath>,
    },
}

/// One outline of a custom geometry.
///
/// Vertices are normalized to 0.0-1.0 of the shape's bounding box.
#[derive(Debug, Clone, PartialEq)]
pub struct Subpath {
    pub vertices: Vec<(f64, f64)>,
    /// Whether `a:close` ended the outline, so its stroke joins the last
    /// vertex back to the first. An open polyline must not be closed: the
    /// elbow connectors of the deck on issue #1205 are three-segment
    /// `moveTo lnTo lnTo lnTo` paths, and closing them draws a diagonal the
    /// deck never declared. A fill still treats an open outline as closed,
    /// which is what PowerPoint does.
    pub closed: bool,
}

impl Subpath {
    /// An outline that returns to its own start.
    pub fn closed_outline(vertices: Vec<(f64, f64)>) -> Self {
        Self {
            vertices,
            closed: true,
        }
    }

    /// An outline that stops at its last vertex.
    pub fn open_outline(vertices: Vec<(f64, f64)>) -> Self {
        Self {
            vertices,
            closed: false,
        }
    }

    /// A closed outline needs three vertices to enclose an area; an open one
    /// draws a line from two.
    pub(crate) fn encloses_or_draws(&self) -> bool {
        let needed: usize = if self.closed { 3 } else { 2 };
        self.vertices.len() >= needed
    }
}

/// Arrowhead decoration on a line endpoint.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
pub enum ArrowHead {
    #[default]
    None,
    Triangle,
}

#[cfg(test)]
#[path = "elements_tests.rs"]
mod tests;
