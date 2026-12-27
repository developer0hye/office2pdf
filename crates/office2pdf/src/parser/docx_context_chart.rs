use std::cell::RefCell;
use std::collections::HashMap;

use crate::ir::{
    Chart, DrawingDescription, DrawingGroup, DrawingGroupAnchor, FixedElement, FixedElementKind,
};
use crate::parser::chart;

use super::notes::read_zip_text;
use super::picture::{PictureCropContext, PlacedChart};

#[derive(Default)]
pub(in super::super) struct ChartContext {
    /// In the order of the document.
    charts: Vec<BodyChart>,
}

struct BodyChart {
    /// The paragraph, table or content control of the body that holds it, counted from 0.
    block: usize,
    relationship_id: String,
    chart: Chart,
}

impl ChartContext {
    /// The charts of a block that have no place of their own. They follow it.
    pub(in super::super) fn take(&mut self, block: usize) -> Vec<Chart> {
        let (of_block, others): (Vec<BodyChart>, Vec<BodyChart>) = std::mem::take(&mut self.charts)
            .into_iter()
            .partition(|chart| chart.block == block);
        self.charts = others;
        of_block.into_iter().map(|chart| chart.chart).collect()
    }

    /// Takes the charts out that stand on their line or at the place of an anchor instead of
    /// below their paragraph (issue #2313).
    ///
    /// TODO(charts below their paragraph): a chart that text wraps around, one in a group and an
    /// anchored one in a table cell or a text box keep the size the renderer gives a chart
    /// without a frame instead of their own.
    ///
    /// TODO(positions in percent): the offset that Word repeats beside them is not read, so such
    /// a chart stands at the start of its frame.
    pub(in super::super) fn take_placed(&mut self, drawings: &PictureCropContext) -> PlacedCharts {
        let placed: HashMap<usize, DrawingGroup> = drawings
            .placed_charts()
            .filter_map(|placed| {
                let chart: Chart = self.take_related(placed.relationship_id)?;
                Some((placed.drawing, chart_in_frame(chart, &placed)))
            })
            .collect();
        PlacedCharts(RefCell::new(placed))
    }

    fn take_related(&mut self, relationship_id: &str) -> Option<Chart> {
        let index: usize = self
            .charts
            .iter()
            .position(|chart| chart.relationship_id == relationship_id)?;
        Some(self.charts.remove(index).chart)
    }
}

/// The charts that stand on their line or at the place of an anchor, by the number of their
/// drawing.
#[derive(Default)]
pub(in super::super) struct PlacedCharts(RefCell<HashMap<usize, DrawingGroup>>);

impl PlacedCharts {
    /// The chart of a drawing, which `DrawingMetadata::chart` numbers.
    pub(in super::super) fn take(&self, drawing: Option<usize>) -> Option<DrawingGroup> {
        self.0.borrow_mut().remove(&drawing?)
    }
}

/// A chart that fills a frame at the offsets of its anchor, or on its line without one.
/// `place_drawing` names what the offsets count from.
fn chart_in_frame(chart: Chart, placed: &PlacedChart<'_>) -> DrawingGroup {
    let (width, height): (f64, f64) = placed.size_pt;
    DrawingGroup {
        width,
        height,
        elements: vec![FixedElement {
            x: 0.0,
            y: 0.0,
            width,
            height,
            kind: FixedElementKind::Chart(Box::new(chart)),
        }],
        anchor: placed.anchor.map(|anchor| DrawingGroupAnchor {
            offset_x: anchor.horizontal.offset_pt.unwrap_or(0.0),
            offset_y: anchor.vertical.offset_pt.unwrap_or(0.0),
            horizontal_anchor: anchor.horizontal.frame(),
            horizontal_align: None,
            vertical_anchor: anchor.vertical.frame(),
            vertical_position_align: None,
            wrap_mode: anchor.wrap_mode(),
        }),
        effect_extent: placed.effect_extent,
        // The chart in it has its own.
        description: DrawingDescription::default(),
    }
}

pub(in super::super) fn build_chart_context_from_xml(
    doc_xml: Option<&str>,
    archive: &mut zip::ZipArchive<std::io::Cursor<&[u8]>>,
) -> ChartContext {
    let mut charts: Vec<BodyChart> = Vec::new();

    let Some(doc_xml) = doc_xml else {
        return ChartContext { charts };
    };

    let Some(relationships_xml) = read_zip_text(archive, "word/_rels/document.xml.rels") else {
        return ChartContext { charts };
    };

    let chart_references = chart::scan_chart_references(doc_xml);
    let chart_relationships = chart::scan_chart_rels(&relationships_xml);

    // A series that names no fill takes the document theme's accents rather
    // than the renderer's built-in palette (issue #670).
    // The same part settles chart text's face: a chart naming no `a:latin`
    // takes the theme's minor font rather than the engine's default (issue
    // #668).
    let theme_xml: Option<String> = read_zip_text(archive, "word/theme/theme1.xml");
    // The same scheme resolves a series' own `<a:schemeClr>` fill: the chart
    // part declares no theme, so it borrows the document's (issue #876).
    let theme_colors: std::collections::HashMap<String, crate::ir::Color> = theme_xml
        .as_deref()
        .map(crate::parser::drawingml::parse_theme_color_scheme)
        .unwrap_or_default();
    let no_aliases: std::collections::HashMap<String, String> = std::collections::HashMap::new();
    let scheme = crate::parser::drawingml::SchemeColors {
        colors: &theme_colors,
        aliases: &no_aliases,
    };
    let theme_accents: Vec<crate::ir::Color> =
        crate::parser::drawingml::theme_accent_palette(&theme_colors);
    let theme_fonts: crate::parser::drawingml::ThemeFontScheme = theme_xml
        .as_deref()
        .map(crate::parser::drawingml::parse_theme_font_scheme)
        .unwrap_or_default();
    let theme_line_styles: Vec<crate::parser::pptx::ThemeLineStyle> = theme_xml
        .as_deref()
        .map(crate::parser::pptx::parse_theme_line_styles)
        .unwrap_or_default();

    for (block, relationship_id, description) in chart_references {
        if let Some(chart_path) = chart_relationships.get(&relationship_id)
            && let Some(chart_xml) = read_zip_text(archive, chart_path)
            && let Some(mut chart) = crate::parser::chart_style::parse_chart_with_style(
                archive, chart_path, &chart_xml, &scheme,
            )
        {
            chart.theme_accent_colors = theme_accents.clone();
            chart.host = crate::ir::ChartHost::WordProcessing;
            chart.description = description;
            theme_fonts.resolve_chart_text_fonts(&mut chart);
            // The shapes the chart's own drawing part lays over it, which the
            // chart XML can only name through a relationship (issue #1186).
            chart.user_shapes = crate::parser::chart_drawing::load_chart_user_shapes(
                archive,
                chart_path,
                &chart_xml,
                &scheme,
                &theme_fonts,
                &theme_line_styles,
            );
            charts.push(BodyChart {
                block,
                relationship_id,
                chart,
            });
        }
    }

    ChartContext { charts }
}
