//! Resolve related Office chart styles before applying classic chart defaults.

use std::io::{Read, Seek};

use quick_xml::Reader;
use quick_xml::events::Event;
use zip::ZipArchive;

use super::{chart, drawingml::SchemeColors, xml_util};
use crate::ir::{Chart, ChartStrokeGeometry};

const CHART_STYLE_REL: &str = "http://schemas.microsoft.com/office/2011/relationships/chartStyle";
const CHART_COLOR_STYLE_REL: &str =
    "http://schemas.microsoft.com/office/2011/relationships/chartColorStyle";

#[derive(Default)]
pub(super) struct ChartDefaults {
    pub stroke: ChartStrokeGeometry,
    pub has_related_style: bool,
}

/// Parse a package chart with its related stroke defaults. The XML parser
/// applies defaults before distinct OOXML families are normalized into IR.
pub(crate) fn parse_chart_with_style<R: Read + Seek>(
    archive: &mut ZipArchive<R>,
    chart_path: &str,
    xml: &str,
    scheme: &SchemeColors<'_>,
) -> Option<Chart> {
    let Some(defaults) = load_style(archive, chart_path) else {
        return chart::parse_chart_xml(xml, scheme);
    };
    chart::parse_chart_xml_with_defaults(xml, scheme, defaults)
}

fn load_style<R: Read + Seek>(
    archive: &mut ZipArchive<R>,
    chart_path: &str,
) -> Option<ChartDefaults> {
    let (directory, file) = chart_path.rsplit_once('/').unwrap_or(("", chart_path));
    let rels_path = if directory.is_empty() {
        format!("_rels/{file}.rels")
    } else {
        format!("{directory}/_rels/{file}.rels")
    };
    let rels_xml = read_part(archive, &rels_path)?;
    let (target, has_color_style) = chart_style_targets(&rels_xml);
    let mut defaults = ChartDefaults {
        has_related_style: has_color_style || target.is_some(),
        ..Default::default()
    };
    if let Some(target) = target {
        let style_path = resolve_part(directory, &target);
        if let Some(style_xml) = read_part(archive, &style_path) {
            defaults.stroke = chart::parse_series_stroke_defaults(&style_xml);
        } else {
            tracing::debug!(
                chart_path,
                style_path,
                "Related chart style part is unavailable"
            );
        }
    }
    Some(defaults)
}

fn read_part<R: Read + Seek>(archive: &mut ZipArchive<R>, path: &str) -> Option<String> {
    let mut part = archive.by_name(path).ok()?;
    let mut text = String::new();
    part.read_to_string(&mut text).ok()?;
    Some(text)
}

fn chart_style_targets(xml: &str) -> (Option<String>, bool) {
    let mut reader = Reader::from_str(xml);
    let mut style = None;
    let mut has_color_style = false;
    loop {
        match reader.read_event() {
            Ok(Event::Start(ref element)) | Ok(Event::Empty(ref element))
                if element.local_name().as_ref() == b"Relationship"
                    && xml_util::get_attr_str(element, b"TargetMode").as_deref()
                        != Some("External") =>
            {
                match xml_util::get_attr_str(element, b"Type").as_deref() {
                    Some(CHART_STYLE_REL) if style.is_none() => {
                        style = xml_util::get_attr_str(element, b"Target");
                    }
                    Some(CHART_COLOR_STYLE_REL) => has_color_style = true,
                    _ => {}
                }
            }
            Ok(Event::Eof) | Err(_) => return (style, has_color_style),
            _ => {}
        }
    }
}

fn resolve_part(directory: &str, target: &str) -> String {
    if let Some(absolute) = target.strip_prefix('/') {
        return absolute.to_owned();
    }
    let mut parts: Vec<&str> = directory
        .split('/')
        .filter(|part| !part.is_empty())
        .collect();
    for part in target.split('/') {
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

#[cfg(test)]
#[path = "chart_style_tests.rs"]
mod tests;
