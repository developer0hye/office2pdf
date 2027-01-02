use std::cell::Cell;
use std::collections::{HashMap, HashSet};

#[path = "docx_context_table_regions.rs"]
mod regions;

pub(in super::super) use regions::TableCellPlace;
use regions::{BandSizes, RegionOutline, TableRegion};

use super::super::cell_diagonals::diagonal_side;
use super::super::shading::shading_color;
use super::super::tables::{BorderSideSpec, TableBorderSpec};
use super::super::{Block, Color, TextStyle, parse_hex_color};
use crate::ir::{
    Alignment, BorderLineStyle, BorderSide, CellBorder, Insets, LineCap, LineJoin, LineSpacing,
};
use crate::parser::units::twips_to_pt;

#[derive(Debug, Clone, Copy, Default, PartialEq)]
struct PartialInsets {
    top: Option<f64>,
    right: Option<f64>,
    bottom: Option<f64>,
    left: Option<f64>,
}

impl PartialInsets {
    fn overlay(self, other: Self) -> Self {
        Self {
            top: other.top.or(self.top),
            right: other.right.or(self.right),
            bottom: other.bottom.or(self.bottom),
            left: other.left.or(self.left),
        }
    }

    fn complete(self) -> Option<Insets> {
        Some(Insets {
            top: self.top?,
            right: self.right?,
            bottom: self.bottom?,
            left: self.left?,
        })
    }

    fn overlay_onto(self, inherited: Insets) -> Insets {
        Insets {
            top: self.top.unwrap_or(inherited.top),
            right: self.right.unwrap_or(inherited.right),
            bottom: self.bottom.unwrap_or(inherited.bottom),
            left: self.left.unwrap_or(inherited.left),
        }
    }
}

const NORMAL_TABLE_STYLE_NAME: &str = "Normal Table";

/// Word's latent built-in `Normal Table` cell margins are 0/108/0/108 twips.
const NORMAL_TABLE_CELL_MARGINS: Insets = Insets {
    top: 0.0,
    right: 5.4,
    bottom: 0.0,
    left: 5.4,
};

/// The rules that a region, or the whole table, states.
#[derive(Debug, Clone, Default)]
struct RegionBorders {
    top: BorderSideSpec,
    bottom: BorderSideSpec,
    left: BorderSideSpec,
    right: BorderSideSpec,
    inside_h: BorderSideSpec,
    inside_v: BorderSideSpec,
    falling: BorderSideSpec,
    rising: BorderSideSpec,
}

/// What the regions over a cell state for its sides and its diagonals.
#[derive(Debug, Clone, Default)]
struct CellSides {
    top: BorderSideSpec,
    bottom: BorderSideSpec,
    left: BorderSideSpec,
    right: BorderSideSpec,
    falling: BorderSideSpec,
    rising: BorderSideSpec,
}

fn overlay_side(below: BorderSideSpec, above: BorderSideSpec) -> BorderSideSpec {
    if above.is_stated() { above } else { below }
}

impl RegionBorders {
    fn overlay(self, other: Self) -> Self {
        Self {
            top: overlay_side(self.top, other.top),
            bottom: overlay_side(self.bottom, other.bottom),
            left: overlay_side(self.left, other.left),
            right: overlay_side(self.right, other.right),
            inside_h: overlay_side(self.inside_h, other.inside_h),
            inside_v: overlay_side(self.inside_v, other.inside_v),
            falling: overlay_side(self.falling, other.falling),
            rising: overlay_side(self.rising, other.rising),
        }
    }

    /// The sides of a cell whose place in the region is `outline`.
    fn sides_of(&self, outline: RegionOutline) -> CellSides {
        let side = |is_outer: bool, outer: &BorderSideSpec, inside: &BorderSideSpec| {
            if is_outer { outer } else { inside }.clone()
        };
        CellSides {
            top: side(outline.top, &self.top, &self.inside_h),
            bottom: side(outline.bottom, &self.bottom, &self.inside_h),
            left: side(outline.left, &self.left, &self.inside_v),
            right: side(outline.right, &self.right, &self.inside_v),
            falling: self.falling.clone(),
            rising: self.rising.clone(),
        }
    }
}

impl CellSides {
    fn overlay(self, other: Self) -> Self {
        Self {
            top: overlay_side(self.top, other.top),
            bottom: overlay_side(self.bottom, other.bottom),
            left: overlay_side(self.left, other.left),
            right: overlay_side(self.right, other.right),
            falling: overlay_side(self.falling, other.falling),
            rising: overlay_side(self.rising, other.rising),
        }
    }
}

/// `w:pPr/w:spacing` properties that can override document defaults in a cell.
#[derive(Debug, Clone, Copy, Default)]
pub(in super::super) struct TableParagraphSpacing {
    pub(in super::super) after: Option<f64>,
    pub(in super::super) line: Option<LineSpacing>,
}

#[derive(Debug, Clone, Default)]
struct TableRegionStyle {
    background: Option<Color>,
    text_color: Option<Color>,
    bold: Option<bool>,
    /// `w:caps` from the region's `w:rPr`. A table style is where an invoice
    /// template puts the uppercasing of its header row; the runs themselves
    /// stay mixed-case (issue #845).
    all_caps: Option<bool>,
    small_caps: Option<bool>,
    /// `w:jc` from the region's `w:pPr`, i.e. how text sits inside the cell.
    /// `w:tblPr/w:jc` is a different property — it places the table box — and
    /// is deliberately not read here.
    alignment: Option<Alignment>,
    spacing: TableParagraphSpacing,
    cell_margins: PartialInsets,
    borders: RegionBorders,
}

impl TableRegionStyle {
    fn overlay(self, other: Self) -> Self {
        Self {
            background: other.background.or(self.background),
            text_color: other.text_color.or(self.text_color),
            bold: other.bold.or(self.bold),
            all_caps: other.all_caps.or(self.all_caps),
            small_caps: other.small_caps.or(self.small_caps),
            alignment: other.alignment.or(self.alignment),
            spacing: TableParagraphSpacing {
                after: other.spacing.after.or(self.spacing.after),
                line: other.spacing.line.or(self.spacing.line),
            },
            cell_margins: self.cell_margins.overlay(other.cell_margins),
            borders: self.borders.overlay(other.borders),
        }
    }
}

#[derive(Debug, Clone, Default)]
struct TableStyleDefinition {
    name: Option<String>,
    based_on: Option<String>,
    base: TableRegionStyle,
    /// The regions for which the style states a property.
    regions: HashMap<TableRegion, TableRegionStyle>,
    row_band_size: Option<usize>,
    column_band_size: Option<usize>,
}

impl TableStyleDefinition {
    /// The definition of a style based on `self` that states `other` itself.
    fn overlay(mut self, other: Self) -> Self {
        for (region, style) in other.regions {
            let below: TableRegionStyle = self.regions.remove(&region).unwrap_or_default();
            self.regions.insert(region, below.overlay(style));
        }
        Self {
            name: other.name,
            based_on: other.based_on,
            base: self.base.overlay(other.base),
            regions: self.regions,
            row_band_size: other.row_band_size.or(self.row_band_size),
            column_band_size: other.column_band_size.or(self.column_band_size),
        }
    }

    fn is_normal_table(&self) -> bool {
        self.name
            .as_deref()
            .is_some_and(|name| name.eq_ignore_ascii_case(NORMAL_TABLE_STYLE_NAME))
    }
}

/// Which regions `w:tblLook` turns on.
#[derive(Debug, Clone, Copy)]
struct TableLook {
    first_row: bool,
    last_row: bool,
    first_column: bool,
    last_column: bool,
    horizontal_banding: bool,
    vertical_banding: bool,
}

impl Default for TableLook {
    /// The look of a table that states none, measured in Word 16.118 for Mac: `04A0`.
    fn default() -> Self {
        Self::from_bits(0x04A0)
    }
}

impl TableLook {
    fn from_bits(bits: u32) -> Self {
        Self {
            first_row: bits & 0x0020 != 0,
            last_row: bits & 0x0040 != 0,
            first_column: bits & 0x0080 != 0,
            last_column: bits & 0x0100 != 0,
            horizontal_banding: bits & 0x0200 == 0,
            vertical_banding: bits & 0x0400 == 0,
        }
    }

    /// Word 2007 writes only the bits of `w:val`, later versions also an attribute for each,
    /// which wins. Without `w:val` Word 16.118 takes an attribute that is left out for on.
    fn from_element(element: &quick_xml::events::BytesStart<'_>) -> Self {
        let bits: Option<u32> = attribute_value(element, b"val")
            .and_then(|value| u32::from_str_radix(value.trim(), 16).ok());
        let of_bits = Self::from_bits(bits.unwrap_or(0x07E0));
        let attribute =
            |name: &[u8], of_bits: bool| boolean_attribute(element, name).unwrap_or(of_bits);
        Self {
            first_row: attribute(b"firstRow", of_bits.first_row),
            last_row: attribute(b"lastRow", of_bits.last_row),
            first_column: attribute(b"firstColumn", of_bits.first_column),
            last_column: attribute(b"lastColumn", of_bits.last_column),
            horizontal_banding: !attribute(b"noHBand", !of_bits.horizontal_banding),
            vertical_banding: !attribute(b"noVBand", !of_bits.vertical_banding),
        }
    }
}

#[derive(Debug, Clone, Default)]
struct TableStyleApplication {
    style_id: Option<String>,
    look: TableLook,
}

struct TableApplicationScanState {
    application_index: usize,
    in_properties: bool,
}

pub(in super::super) struct TableStyleContext {
    styles: HashMap<String, TableStyleDefinition>,
    default_style_id: Option<String>,
    applications: Vec<TableStyleApplication>,
    cursor: Cell<usize>,
}

#[derive(Debug, Clone, Default)]
pub(in super::super) struct ResolvedTableCellStyle {
    pub(in super::super) background: Option<Color>,
    pub(in super::super) text_color: Option<Color>,
    pub(in super::super) bold: Option<bool>,
    pub(in super::super) all_caps: Option<bool>,
    pub(in super::super) small_caps: Option<bool>,
    pub(in super::super) alignment: Option<Alignment>,
    pub(in super::super) padding: Option<Insets>,
    pub(in super::super) border: Option<CellBorder>,
    pub(in super::super) falling: Option<BorderSide>,
    pub(in super::super) rising: Option<BorderSide>,
}

pub(in super::super) struct ResolvedTableStyle {
    definition: TableStyleDefinition,
    look: TableLook,
    default_cell_padding: Option<Insets>,
}

impl TableStyleContext {
    pub(in super::super) fn from_xml(document_xml: Option<&str>, styles_xml: Option<&str>) -> Self {
        let scanned = styles_xml.map(scan_table_styles).unwrap_or_default();
        Self {
            styles: scanned.styles,
            default_style_id: scanned.default_style_id,
            applications: document_xml
                .map(scan_table_style_applications)
                .unwrap_or_default(),
            cursor: Cell::new(0),
        }
    }

    pub(in super::super) fn consume_next(&self) -> Option<ResolvedTableStyle> {
        let index = self.cursor.get();
        self.cursor.set(index + 1);
        let application = self.applications.get(index)?;
        let style_id = application
            .style_id
            .as_deref()
            .or(self.default_style_id.as_deref())?;
        let definition = self.styles.get(style_id)?.clone();
        let default_style_margins = self
            .default_style_id
            .as_deref()
            .and_then(|default_id| self.styles.get(default_id))
            .map(|default| resolve_table_style_cell_margins(default, Insets::default()))
            .unwrap_or_default();
        let default_cell_padding = if self.default_style_id.as_deref() == Some(style_id) {
            default_style_margins
        } else {
            resolve_table_style_cell_margins(&definition, default_style_margins)
        };
        Some(ResolvedTableStyle {
            definition,
            look: application.look,
            default_cell_padding: Some(default_cell_padding),
        })
    }
}

fn resolve_table_style_cell_margins(
    definition: &TableStyleDefinition,
    inherited: Insets,
) -> Insets {
    if definition.is_normal_table() {
        return definition
            .base
            .cell_margins
            .complete()
            .unwrap_or(NORMAL_TABLE_CELL_MARGINS);
    }

    definition.base.cell_margins.overlay_onto(inherited)
}

impl ResolvedTableStyle {
    pub(in super::super) fn default_cell_padding(&self) -> Option<Insets> {
        self.default_cell_padding
    }

    pub(in super::super) fn paragraph_spacing(
        &self,
        place: TableCellPlace,
    ) -> TableParagraphSpacing {
        self.resolve_regions(place).0.spacing
    }

    /// What the style gives the cell at `place`. The rules of a region outrank those of the
    /// table itself (`direct_borders`), and these outrank those of the style.
    ///
    /// A stated `w:val="none"` or `nil` draws nothing and takes away what lies below it
    /// (issue #931).
    pub(in super::super) fn cell_style(
        &self,
        place: TableCellPlace,
        direct_borders: &TableBorderSpec,
    ) -> ResolvedTableCellStyle {
        let (region, sides) = self.resolve_regions(place);
        let base: &RegionBorders = &self.definition.base.borders;
        let of_table = |direct: &BorderSideSpec, of_style: &BorderSideSpec| {
            overlay_side(of_style.clone(), direct.clone())
        };
        let [is_top, is_bottom] = [place.row == 0, place.is_in_last_row()];
        let [is_left, is_right] = [place.is_in_first_column(), place.is_in_last_column()];
        let table_sides: CellSides = RegionBorders {
            top: of_table(&direct_borders.top, &base.top),
            bottom: of_table(&direct_borders.bottom, &base.bottom),
            left: of_table(&direct_borders.left, &base.left),
            right: of_table(&direct_borders.right, &base.right),
            inside_h: of_table(&direct_borders.inside_h, &base.inside_h),
            inside_v: of_table(&direct_borders.inside_v, &base.inside_v),
            ..RegionBorders::default()
        }
        .sides_of(RegionOutline {
            top: is_top,
            bottom: is_bottom,
            left: is_left,
            right: is_right,
        });
        let sides: CellSides = table_sides.overlay(sides);
        let border = CellBorder {
            top: sides.top.drawn(),
            bottom: sides.bottom.drawn(),
            left: sides.left.drawn(),
            right: sides.right.drawn(),
        };
        let has_border: bool = [&border.top, &border.bottom, &border.left, &border.right]
            .into_iter()
            .any(Option::is_some);

        ResolvedTableCellStyle {
            background: region.background,
            text_color: region.text_color,
            bold: region.bold,
            all_caps: region.all_caps,
            small_caps: region.small_caps,
            alignment: region.alignment,
            padding: (region.cell_margins != self.definition.base.cell_margins)
                .then(|| region.cell_margins.complete())
                .flatten(),
            border: has_border.then_some(border),
            // A diagonal of the whole table outranks those of the regions (issue #2167).
            falling: base.falling.drawn().or_else(|| sides.falling.drawn()),
            rising: base.rising.drawn().or_else(|| sides.rising.drawn()),
        }
    }

    /// The properties that the style and its regions over `place` add up to, and the rules
    /// that these regions state.
    fn resolve_regions(&self, place: TableCellPlace) -> (TableRegionStyle, CellSides) {
        let definition: &TableStyleDefinition = &self.definition;
        if definition.regions.is_empty() {
            return (definition.base.clone(), CellSides::default());
        }
        let bands = BandSizes {
            rows: definition.row_band_size.unwrap_or(0),
            cells: definition.column_band_size.unwrap_or(0),
        };
        let covering = place.regions(self.look, bands, |region| {
            definition.regions.contains_key(&region)
        });
        let mut style: TableRegionStyle = definition.base.clone();
        let mut sides = CellSides::default();
        for (region, outline) in covering {
            let region: &TableRegionStyle = &definition.regions[&region];
            style = style.overlay(region.clone());
            sides = sides.overlay(region.borders.sides_of(outline));
        }
        (style, sides)
    }
}

pub(in super::super) fn apply_table_text_style(
    blocks: &mut [Block],
    region: &ResolvedTableCellStyle,
) {
    for block in blocks {
        apply_text_style(block, region);
    }
}

fn apply_text_style(block: &mut Block, region: &ResolvedTableCellStyle) {
    if let Block::Paragraph(paragraph) = block {
        // Direct formatting wins, so the style only fills what the paragraph
        // left unsaid (issue #845).
        if paragraph.style.alignment.is_none() {
            paragraph.style.alignment = region.alignment;
        }
        for run in &mut paragraph.runs {
            let mut style: TextStyle = run.style.clone();
            if style.color.is_none() {
                style.color = region.text_color;
            }
            if style.bold.is_none() {
                style.bold = region.bold;
            }
            if style.all_caps.is_none() {
                style.all_caps = region.all_caps;
            }
            if style.small_caps.is_none() {
                style.small_caps = region.small_caps;
            }
            run.style = style;
        }
    }
}

/// The part of a table style that the scanner is in.
#[derive(Debug, Clone, Copy)]
enum StylePart {
    WholeTable,
    Region(TableRegion),
    Unsupported,
}

/// Parse one border side element (`<w:top w:val w:sz w:color/>`).
/// Widths are eighths of a point.
fn parse_border_side(element: &quick_xml::events::BytesStart<'_>) -> BorderSideSpec {
    let val = attribute_value(element, b"val").unwrap_or_default();
    match val.as_str() {
        "nil" | "none" => return BorderSideSpec::Suppressed,
        "" => return BorderSideSpec::Unstated,
        _ => {}
    }
    let width: f64 = attribute_value(element, b"sz")
        .and_then(|value| value.parse::<f64>().ok())
        .map(|eighths| eighths / 8.0)
        .unwrap_or(0.5);
    let color: Color = attribute_value(element, b"color")
        .filter(|value| value != "auto")
        .and_then(|value| parse_hex_color(&value))
        .unwrap_or(Color::new(0, 0, 0));
    let style = match val.as_str() {
        "dashed" | "dashSmallGap" => BorderLineStyle::Dashed,
        "dotted" => BorderLineStyle::Dotted,
        "dotDash" => BorderLineStyle::DashDot,
        "dotDotDash" => BorderLineStyle::DashDotDot,
        "double" | "doubleWave" => BorderLineStyle::Double,
        _ => BorderLineStyle::Solid,
    };
    BorderSideSpec::Stated(BorderSide {
        width,
        color,
        style,
        join: LineJoin::Round,
        cap: LineCap::Flat,
    })
}

#[derive(Default)]
struct ScannedTableStyles {
    styles: HashMap<String, TableStyleDefinition>,
    default_style_id: Option<String>,
}

fn scan_table_styles(xml: &str) -> ScannedTableStyles {
    let mut reader = quick_xml::Reader::from_str(xml);
    let mut buffer: Vec<u8> = Vec::new();
    let mut styles: HashMap<String, TableStyleDefinition> = HashMap::new();
    let mut default_style_id: Option<String> = None;
    let mut current_style_id: Option<String> = None;
    let mut current_definition = TableStyleDefinition::default();
    let mut current_part = StylePart::WholeTable;
    let mut in_cell_properties = false;
    let mut in_run_properties = false;
    let mut in_paragraph_properties = false;
    let mut in_borders = false;
    let mut in_cell_margins = false;

    loop {
        match reader.read_event_into(&mut buffer) {
            Ok(quick_xml::events::Event::Start(ref element)) => {
                match element.local_name().as_ref() {
                    b"style" if attribute_value(element, b"type").as_deref() == Some("table") => {
                        current_style_id = attribute_value(element, b"styleId");
                        if boolean_attribute(element, b"default").unwrap_or(false) {
                            default_style_id.clone_from(&current_style_id);
                        }
                        current_definition = TableStyleDefinition::default();
                        current_part = StylePart::WholeTable;
                    }
                    b"tblStylePr" if current_style_id.is_some() => {
                        current_part = attribute_value(element, b"type")
                            .as_deref()
                            .and_then(TableRegion::parse)
                            .map_or(StylePart::Unsupported, StylePart::Region);
                    }
                    b"tcPr" if current_style_id.is_some() => in_cell_properties = true,
                    b"rPr" if current_style_id.is_some() => in_run_properties = true,
                    b"pPr" if current_style_id.is_some() => in_paragraph_properties = true,
                    b"tblBorders" | b"tcBorders" if current_style_id.is_some() => in_borders = true,
                    b"tblCellMar" | b"tcMar" if current_style_id.is_some() => {
                        in_cell_margins = true
                    }
                    _ => {}
                }
                apply_style_element(
                    element,
                    &mut current_definition,
                    current_part,
                    StyleElementScope {
                        in_cell_properties,
                        in_run_properties,
                        in_paragraph_properties,
                        in_borders,
                        in_cell_margins,
                    },
                );
            }
            Ok(quick_xml::events::Event::Empty(ref element)) => {
                apply_style_element(
                    element,
                    &mut current_definition,
                    current_part,
                    StyleElementScope {
                        in_cell_properties,
                        in_run_properties,
                        in_paragraph_properties,
                        in_borders,
                        in_cell_margins,
                    },
                );
            }
            Ok(quick_xml::events::Event::End(ref element)) => match element.local_name().as_ref() {
                b"tcPr" => in_cell_properties = false,
                b"rPr" => in_run_properties = false,
                b"pPr" => in_paragraph_properties = false,
                b"tblBorders" | b"tcBorders" => in_borders = false,
                b"tblCellMar" | b"tcMar" => in_cell_margins = false,
                b"tblStylePr" => current_part = StylePart::WholeTable,
                b"style" => {
                    if let Some(style_id) = current_style_id.take() {
                        styles.insert(style_id, current_definition.clone());
                    }
                }
                _ => {}
            },
            Ok(quick_xml::events::Event::Eof) | Err(_) => break,
            _ => {}
        }
        buffer.clear();
    }

    inherit_from_base_styles(&mut styles);
    ScannedTableStyles {
        styles,
        default_style_id,
    }
}

/// Add to each style what the styles it is based on state.
fn inherit_from_base_styles(styles: &mut HashMap<String, TableStyleDefinition>) {
    let stated: HashMap<String, TableStyleDefinition> = styles.clone();
    for definition in styles.values_mut() {
        let mut bases: Vec<TableStyleDefinition> = Vec::new();
        let mut seen: HashSet<&str> = HashSet::new();
        let mut next: Option<&str> = definition.based_on.as_deref();
        while let Some(id) = next
            && seen.insert(id)
            && let Some(base) = stated.get(id)
        {
            let mut inherited: TableStyleDefinition = base.clone();
            if inherited.is_normal_table() {
                // `resolve_table_style_cell_margins` has the rule for its margins.
                inherited.base.cell_margins = PartialInsets::default();
            }
            bases.push(inherited);
            next = base.based_on.as_deref();
        }
        let own: TableStyleDefinition = std::mem::take(definition);
        *definition = bases
            .into_iter()
            .rev()
            .reduce(TableStyleDefinition::overlay)
            .unwrap_or_default()
            .overlay(own);
    }
}

/// Which property container the scanner is currently inside. `w:jc` appears
/// in both `w:pPr` and `w:tblPr` with unrelated meanings, so the containers
/// have to be distinguished rather than merged.
#[derive(Debug, Clone, Copy)]
struct StyleElementScope {
    in_cell_properties: bool,
    in_run_properties: bool,
    in_paragraph_properties: bool,
    in_borders: bool,
    in_cell_margins: bool,
}

fn apply_style_element(
    element: &quick_xml::events::BytesStart<'_>,
    definition: &mut TableStyleDefinition,
    part: StylePart,
    scope: StyleElementScope,
) {
    let StyleElementScope {
        in_cell_properties,
        in_run_properties,
        in_paragraph_properties,
        in_borders,
        in_cell_margins,
    } = scope;
    let target: &mut TableRegionStyle = match part {
        StylePart::WholeTable => {
            let value = || attribute_value(element, b"val");
            match element.local_name().as_ref() {
                b"name" => definition.name = value(),
                b"basedOn" => definition.based_on = value(),
                b"tblStyleRowBandSize" => {
                    definition.row_band_size = value().and_then(|size| size.parse().ok());
                }
                b"tblStyleColBandSize" => {
                    definition.column_band_size = value().and_then(|size| size.parse().ok());
                }
                _ => {}
            }
            &mut definition.base
        }
        StylePart::Region(region) => {
            // A region that states no property is none, so its empty containers do not count.
            if is_property_container(element.local_name().as_ref()) {
                return;
            }
            definition.regions.entry(region).or_default()
        }
        StylePart::Unsupported => return,
    };
    if in_borders {
        let side_slot: Option<&mut BorderSideSpec> = match element.local_name().as_ref() {
            b"top" => Some(&mut target.borders.top),
            b"bottom" => Some(&mut target.borders.bottom),
            b"left" | b"start" => Some(&mut target.borders.left),
            b"right" | b"end" => Some(&mut target.borders.right),
            b"insideH" => Some(&mut target.borders.inside_h),
            b"insideV" => Some(&mut target.borders.inside_v),
            _ => None,
        };
        if let Some(slot) = side_slot {
            *slot = parse_border_side(element);
            return;
        }
        let diagonal_slot: Option<&mut BorderSideSpec> = match element.local_name().as_ref() {
            b"tl2br" => Some(&mut target.borders.falling),
            b"tr2bl" => Some(&mut target.borders.rising),
            _ => None,
        };
        if let Some(slot) = diagonal_slot {
            *slot = diagonal_side(
                &attribute_value(element, b"val").unwrap_or_default(),
                attribute_value(element, b"sz").and_then(|size| size.parse().ok()),
                attribute_value(element, b"color").as_deref(),
            );
            return;
        }
    }
    if in_cell_margins {
        let value = attribute_value(element, b"w")
            .and_then(|value| value.parse::<f64>().ok())
            .map(crate::parser::units::twips_to_pt);
        let slot = match element.local_name().as_ref() {
            b"top" => Some(&mut target.cell_margins.top),
            b"right" | b"end" => Some(&mut target.cell_margins.right),
            b"bottom" => Some(&mut target.cell_margins.bottom),
            b"left" | b"start" => Some(&mut target.cell_margins.left),
            _ => None,
        };
        if let Some(slot) = slot {
            *slot = value;
            return;
        }
    }
    match element.local_name().as_ref() {
        b"shd" if in_cell_properties => {
            let attribute = |name: &[u8]| attribute_value(element, name);
            target.background = shading_color(
                attribute(b"val").as_deref(),
                attribute(b"color").as_deref(),
                attribute(b"fill").as_deref(),
            );
        }
        b"color" if in_run_properties => {
            target.text_color = attribute_value(element, b"val")
                .filter(|value| value != "auto")
                .and_then(|value| parse_hex_color(&value));
        }
        b"b" | b"bCs" if in_run_properties => {
            target.bold = Some(on_off_element_is_enabled(element));
        }
        b"caps" if in_run_properties => {
            target.all_caps = Some(on_off_element_is_enabled(element));
        }
        b"smallCaps" if in_run_properties => {
            target.small_caps = Some(on_off_element_is_enabled(element));
        }
        b"jc" if in_paragraph_properties => {
            target.alignment = attribute_value(element, b"val")
                .as_deref()
                .and_then(super::super::text::parse_alignment);
        }
        b"spacing" if in_paragraph_properties => {
            target.spacing.after = attribute_value(element, b"after")
                .and_then(|value| value.parse::<f64>().ok())
                .map(twips_to_pt)
                .or(target.spacing.after);
            if let Some(line) =
                attribute_value(element, b"line").and_then(|s| s.parse::<i32>().ok())
            {
                let rule = attribute_value(element, b"lineRule");
                target.spacing.line = Some(super::super::text::word_line_spacing(
                    f64::from(line),
                    rule.as_deref(),
                ));
            }
        }
        _ => {}
    }
}

/// Whether an element of `w:tblStylePr` only holds properties.
fn is_property_container(name: &[u8]) -> bool {
    matches!(
        name,
        b"tblStylePr"
            | b"pPr"
            | b"rPr"
            | b"tblPr"
            | b"trPr"
            | b"tcPr"
            | b"tblBorders"
            | b"tcBorders"
            | b"tblCellMar"
            | b"tcMar"
    )
}

fn scan_table_style_applications(xml: &str) -> Vec<TableStyleApplication> {
    let mut reader = quick_xml::Reader::from_str(xml);
    let mut buffer: Vec<u8> = Vec::new();
    let mut applications: Vec<TableStyleApplication> = Vec::new();
    let mut stack: Vec<TableApplicationScanState> = Vec::new();

    loop {
        match reader.read_event_into(&mut buffer) {
            Ok(quick_xml::events::Event::Start(ref element)) => {
                match element.local_name().as_ref() {
                    b"tbl" => {
                        applications.push(TableStyleApplication::default());
                        stack.push(TableApplicationScanState {
                            application_index: applications.len() - 1,
                            in_properties: false,
                        });
                    }
                    b"tblPr" => {
                        if let Some(state) = stack.last_mut() {
                            state.in_properties = true;
                        }
                    }
                    _ => {}
                }
                apply_table_application_element(element, &mut applications, stack.last());
            }
            Ok(quick_xml::events::Event::Empty(ref element)) => {
                apply_table_application_element(element, &mut applications, stack.last());
            }
            Ok(quick_xml::events::Event::End(ref element)) => match element.local_name().as_ref() {
                b"tblPr" => {
                    if let Some(state) = stack.last_mut() {
                        state.in_properties = false;
                    }
                }
                b"tbl" => {
                    stack.pop();
                }
                _ => {}
            },
            Ok(quick_xml::events::Event::Eof) | Err(_) => break,
            _ => {}
        }
        buffer.clear();
    }

    applications
}

fn apply_table_application_element(
    element: &quick_xml::events::BytesStart<'_>,
    applications: &mut [TableStyleApplication],
    state: Option<&TableApplicationScanState>,
) {
    let Some(state) = state else {
        return;
    };
    if !state.in_properties {
        return;
    }
    let application = &mut applications[state.application_index];
    match element.local_name().as_ref() {
        b"tblStyle" => application.style_id = attribute_value(element, b"val"),
        b"tblLook" => application.look = TableLook::from_element(element),
        _ => {}
    }
}

fn attribute_value(element: &quick_xml::events::BytesStart<'_>, name: &[u8]) -> Option<String> {
    element.attributes().flatten().find_map(|attribute| {
        (attribute.key.local_name().as_ref() == name)
            .then(|| String::from_utf8_lossy(attribute.value.as_ref()).into_owned())
    })
}

fn boolean_attribute(element: &quick_xml::events::BytesStart<'_>, name: &[u8]) -> Option<bool> {
    attribute_value(element, name).map(|value| {
        !value.eq_ignore_ascii_case("0")
            && !value.eq_ignore_ascii_case("false")
            && !value.eq_ignore_ascii_case("off")
    })
}

fn on_off_element_is_enabled(element: &quick_xml::events::BytesStart<'_>) -> bool {
    boolean_attribute(element, b"val").unwrap_or(true)
}

#[cfg(test)]
mod tests {
    use super::*;

    /// A place in a table of three rows and three columns.
    fn place(row: usize, column: usize) -> TableCellPlace {
        TableCellPlace {
            row,
            row_count: 3,
            heading_rows: 0,
            column,
            column_span: 1,
            column_count: 3,
            cell: column,
            cell_count: 3,
        }
    }

    const STYLES_XML: &str = r#"<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
      <w:style w:type="table" w:styleId="DarkGrid">
        <w:tblPr>
          <w:tblBorders>
            <w:top w:val="single" w:sz="4" w:color="FFFFFF"/>
            <w:left w:val="single" w:sz="4" w:color="FFFFFF"/>
            <w:bottom w:val="single" w:sz="4" w:color="FFFFFF"/>
            <w:right w:val="single" w:sz="4" w:color="FFFFFF"/>
            <w:insideH w:val="single" w:sz="4" w:color="FFFFFF"/>
            <w:insideV w:val="single" w:sz="4" w:color="FFFFFF"/>
          </w:tblBorders>
        </w:tblPr>
        <w:tcPr><w:shd w:val="clear" w:fill="404040"/></w:tcPr>
        <w:tblStylePr w:type="firstRow">
          <w:tcPr>
            <w:tcBorders>
              <w:bottom w:val="double" w:sz="8" w:color="FF0000"/>
            </w:tcBorders>
            <w:shd w:val="clear" w:fill="000000"/>
          </w:tcPr>
        </w:tblStylePr>
      </w:style>
    </w:styles>"#;

    const DOCUMENT_XML: &str = r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
      <w:body><w:tbl><w:tblPr>
        <w:tblStyle w:val="DarkGrid"/>
        <w:tblLook w:firstRow="1" w:noHBand="1" w:noVBand="1"/>
      </w:tblPr></w:tbl></w:body>
    </w:document>"#;

    #[test]
    fn test_table_style_borders_resolve_per_cell() {
        let context = TableStyleContext::from_xml(Some(DOCUMENT_XML), Some(STYLES_XML));
        let resolved = context.consume_next().expect("style application");

        // Interior cell: white grid on all sides from tblBorders.
        let interior = resolved.cell_style(place(1, 1), &TableBorderSpec::default());
        let border = interior.border.expect("interior cell gets style borders");
        for side in [&border.top, &border.bottom, &border.left, &border.right] {
            let side = side.as_ref().expect("all sides bordered");
            assert_eq!(side.color, Color::new(0xFF, 0xFF, 0xFF));
            assert_eq!(side.width, 0.5, "w:sz=4 eighths = 0.5pt");
        }

        // First-row cell: red double bottom border from the region override.
        let header = resolved.cell_style(place(0, 1), &TableBorderSpec::default());
        let border = header.border.expect("header cell gets style borders");
        let bottom = border.bottom.as_ref().expect("bottom side");
        assert_eq!(bottom.color, Color::new(0xFF, 0, 0));
        assert_eq!(bottom.width, 1.0, "w:sz=8 eighths = 1pt");
        assert_eq!(
            bottom.style,
            crate::ir::BorderLineStyle::Double,
            "double border style survives"
        );
        assert_eq!(header.background, Some(Color::new(0, 0, 0)));

        // Boundary edges use the outer borders (still white here).
        let top_left = resolved.cell_style(place(1, 0), &TableBorderSpec::default());
        let border = top_left.border.expect("boundary cell borders");
        assert!(border.left.is_some());
    }

    /// A table whose own `w:tblBorders` states `w:val="none"` on every side
    /// asks for no borders, and direct formatting outranks the style's grid.
    /// Reading `none` as "nothing stated" left the invoice of #841 drawing six
    /// grey rules the document turns off (issue #931).
    #[test]
    fn a_stated_none_suppresses_the_styles_grid() {
        let context = TableStyleContext::from_xml(Some(DOCUMENT_XML), Some(STYLES_XML));
        let resolved = context.consume_next().expect("style application");
        let all_none: TableBorderSpec = TableBorderSpec {
            top: BorderSideSpec::Suppressed,
            bottom: BorderSideSpec::Suppressed,
            left: BorderSideSpec::Suppressed,
            right: BorderSideSpec::Suppressed,
            inside_h: BorderSideSpec::Suppressed,
            inside_v: BorderSideSpec::Suppressed,
            ..TableBorderSpec::default()
        };

        // An interior cell keeps nothing at all.
        let interior = resolved.cell_style(place(1, 1), &all_none);
        assert!(
            interior.border.is_none(),
            "a suppressed grid draws no side: {:?}",
            interior.border
        );
        // A boundary cell likewise — the outer sides are suppressed too.
        let corner = resolved.cell_style(place(2, 0), &all_none);
        assert!(corner.border.is_none(), "{:?}", corner.border);

        // The conditional region still rules its own edge: `firstRow` states a
        // red double bottom border, which direct table-level formatting does
        // not reach.
        let header = resolved.cell_style(place(0, 1), &all_none);
        let border = header.border.expect("the firstRow region survives");
        let bottom = border.bottom.as_ref().expect("its bottom side");
        assert_eq!(bottom.color, Color::new(0xFF, 0, 0));
        assert!(
            border.top.is_none() && border.left.is_none() && border.right.is_none(),
            "only the side the region states survives: {border:?}"
        );
    }

    /// An unstated side still inherits, and a side the table states outright
    /// replaces the style's rather than being ignored (issue #931).
    #[test]
    fn an_unstated_side_inherits_while_a_stated_one_replaces() {
        let context = TableStyleContext::from_xml(Some(DOCUMENT_XML), Some(STYLES_XML));
        let resolved = context.consume_next().expect("style application");
        let only_inside_h: TableBorderSpec = TableBorderSpec {
            inside_h: BorderSideSpec::Stated(BorderSide {
                width: 2.0,
                color: Color::new(0, 0, 0xFF),
                style: crate::ir::BorderLineStyle::Solid,
                join: LineJoin::Round,
                cap: LineCap::Flat,
            }),
            ..TableBorderSpec::default()
        };
        let interior = resolved.cell_style(place(1, 1), &only_inside_h);
        let border = interior.border.expect("borders resolved");
        let top = border.top.as_ref().expect("insideH reaches the top edge");
        assert_eq!(
            top.color,
            Color::new(0, 0, 0xFF),
            "the table's own side wins"
        );
        assert_eq!(top.width, 2.0);
        let left = border.left.as_ref().expect("the vertical side is unstated");
        assert_eq!(
            left.color,
            Color::new(0xFF, 0xFF, 0xFF),
            "an unstated side still inherits the style's"
        );
    }
}
