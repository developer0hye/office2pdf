use std::cell::RefCell;
use std::collections::HashMap;

use crate::ir::{
    Chart, DrawingDescription, DrawingGroup, DrawingGroupAnchor, FixedElement, FixedElementKind,
    Insets,
};
use crate::parser::chart;

use super::notes::read_zip_text;
use super::picture::{AnchorPlacement, PictureCropContext};

pub(in super::super) struct ChartContext {
    /// The charts of each body child with their relationship ids.
    charts: HashMap<usize, Vec<(String, Chart)>>,
}

impl ChartContext {
    pub(in super::super) fn empty() -> Self {
        Self {
            charts: HashMap::new(),
        }
    }

    pub(in super::super) fn take(&mut self, index: usize) -> Vec<Chart> {
        let charts: Vec<(String, Chart)> = self.charts.remove(&index).unwrap_or_default();
        charts.into_iter().map(|(_, chart)| chart).collect()
    }

    /// Takes the charts out that stand at the place of an anchor instead of below their
    /// paragraph (issue #2313).
    ///
    /// TODO(charts in the flow): an inline chart, one that text wraps around and one in a group,
    /// a table cell or a text box keep the size the renderer gives every chart instead of their
    /// own.
    ///
    /// TODO(positions in percent): the offset that Word repeats beside them is not read, so such
    /// a chart stands at the start of its frame.
    pub(in super::super) fn take_anchored(
        &mut self,
        drawings: &PictureCropContext,
    ) -> AnchoredCharts {
        let placed: HashMap<usize, DrawingGroup> = drawings
            .anchored_charts()
            .filter_map(|(drawing, relationship_id, anchor, size_pt)| {
                let chart: Chart = self.take_related(relationship_id)?;
                Some((drawing, chart_at_anchor(chart, &anchor, size_pt)))
            })
            .collect();
        AnchoredCharts(RefCell::new(placed))
    }

    fn take_related(&mut self, relationship_id: &str) -> Option<Chart> {
        self.charts.values_mut().find_map(|charts| {
            let index: usize = charts.iter().position(|(id, _)| id == relationship_id)?;
            Some(charts.remove(index).1)
        })
    }
}

/// The charts that stand at the place of an anchor, by the number of their drawing.
#[derive(Default)]
pub(in super::super) struct AnchoredCharts(RefCell<HashMap<usize, DrawingGroup>>);

impl AnchoredCharts {
    /// The chart of a drawing, which `DrawingMetadata::chart` numbers.
    pub(in super::super) fn take(&self, drawing: Option<usize>) -> Option<DrawingGroup> {
        self.0.borrow_mut().remove(&drawing?)
    }
}

/// A chart that fills a frame at the offsets of its anchor. `place_drawing` names what they
/// count from.
fn chart_at_anchor(
    chart: Chart,
    anchor: &AnchorPlacement,
    (width, height): (f64, f64),
) -> DrawingGroup {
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
        anchor: Some(DrawingGroupAnchor {
            offset_x: anchor.horizontal.offset_pt.unwrap_or(0.0),
            offset_y: anchor.vertical.offset_pt.unwrap_or(0.0),
            horizontal_anchor: anchor.horizontal.frame(),
            horizontal_align: None,
            vertical_anchor: anchor.vertical.frame(),
            vertical_position_align: None,
            wrap_mode: anchor.wrap_mode(),
        }),
        effect_extent: Insets::default(),
        // The chart in it has its own.
        description: DrawingDescription::default(),
    }
}

pub(in super::super) fn build_chart_context_from_xml(
    doc_xml: Option<&str>,
    archive: &mut zip::ZipArchive<std::io::Cursor<&[u8]>>,
) -> ChartContext {
    let mut charts: HashMap<usize, Vec<(String, Chart)>> = HashMap::new();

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

    for (body_index, relationship_id, description) in chart_references {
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
            charts
                .entry(body_index)
                .or_default()
                .push((relationship_id, chart));
        }
    }

    ChartContext { charts }
}
