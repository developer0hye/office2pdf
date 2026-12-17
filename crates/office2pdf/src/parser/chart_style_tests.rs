use std::io::{Cursor, Write};

use super::*;
use crate::ir::{ChartSeries, Color, LineCap, LineJoin};
use crate::parser::drawingml::SchemeColors;

fn styled_chart(
    chart_path: &str,
    relationships: &str,
    style_path: Option<&str>,
    style_line: &str,
    families: &[&str],
) -> Chart {
    let plots = families.iter().map(|family| {
        let (tag, properties) = if *family == "filledRadar" {
            ("radarChart", "<c:radarStyle val=\"filled\"/>")
        } else {
            (*family, "")
        };
        format!("<c:{tag}>{properties}<c:ser><c:val><c:numLit><c:pt idx=\"0\"><c:v>169</c:v></c:pt><c:pt idx=\"1\"><c:v>-771</c:v></c:pt></c:numLit></c:val></c:ser></c:{tag}>")
    }).collect::<String>();
    let xml =
        format!("<c:chartSpace><c:chart><c:plotArea>{plots}</c:plotArea></c:chart></c:chartSpace>");
    let colors = std::collections::HashMap::new();
    let aliases = std::collections::HashMap::new();
    let scheme = SchemeColors {
        colors: &colors,
        aliases: &aliases,
    };
    let (directory, file) = chart_path.rsplit_once('/').unwrap();
    let mut writer = zip::ZipWriter::new(Cursor::new(Vec::new()));
    let options = zip::write::SimpleFileOptions::default();
    writer
        .start_file(format!("{directory}/_rels/{file}.rels"), options)
        .unwrap();
    writer.write_all(relationships.as_bytes()).unwrap();
    if let Some(style_path) = style_path {
        writer.start_file(style_path, options).unwrap();
        writer.write_all(format!("<cs:chartStyle><cs:dataPointLine><cs:spPr>{style_line}</cs:spPr></cs:dataPointLine></cs:chartStyle>").as_bytes()).unwrap();
    }
    let mut archive =
        zip::ZipArchive::new(Cursor::new(writer.finish().unwrap().into_inner())).unwrap();
    parse_chart_with_style(&mut archive, chart_path, &xml, &scheme).unwrap()
}

fn relationships(target: &str, kind: &str, mode: &str) -> String {
    format!(
        "<Relationships><Relationship Id=\"style\" Type=\"{kind}\" Target=\"{target}\" TargetMode=\"{mode}\"/></Relationships>"
    )
}

fn automatic_pie_series(
    count: usize,
    style: &str,
    vary: &str,
    properties: &str,
    related: &str,
) -> ChartSeries {
    let points = (0..count)
        .map(|i| format!(r#"<c:pt idx="{i}"><c:v>1</c:v></c:pt>"#))
        .collect::<String>();
    let xml = format!(
        r#"<c:chartSpace>{style}<c:chart><c:plotArea><c:pieChart>{vary}
        <c:ser><c:idx val="0"/><c:order val="0"/>{properties}
        <c:val><c:numLit><c:ptCount val="{count}"/>{points}</c:numLit></c:val>
        </c:ser></c:pieChart></c:plotArea></c:chart></c:chartSpace>"#
    );
    let colors = [
        (50, 132, 237),
        (0, 188, 173),
        (249, 190, 56),
        (255, 107, 81),
        (172, 127, 235),
        (240, 85, 137),
    ]
    .into_iter()
    .enumerate()
    .map(|(i, (r, g, b))| (format!("accent{}", i + 1), Color::new(r, g, b)))
    .collect();
    let scheme = SchemeColors {
        colors: &colors,
        aliases: &Default::default(),
    };
    let mut writer = zip::ZipWriter::new(Cursor::new(Vec::new()));
    if !related.is_empty() {
        let options = zip::write::SimpleFileOptions::default();
        writer
            .start_file("ppt/charts/_rels/chart1.xml.rels", options)
            .unwrap();
        writer
            .write_all(relationships("style.xml", related, "Internal").as_bytes())
            .unwrap();
        writer.start_file("ppt/charts/style.xml", options).unwrap();
        let root = if related == CHART_STYLE_REL {
            "<cs:chartStyle/>"
        } else {
            "<cs:colorStyle/>"
        };
        writer.write_all(root.as_bytes()).unwrap();
    }
    let mut archive = zip::ZipArchive::new(writer.finish().unwrap()).unwrap();
    parse_chart_with_style(&mut archive, "ppt/charts/chart1.xml", &xml, &scheme)
        .unwrap()
        .series
        .remove(0)
}

#[test]
fn automatic_pie_cycles_change_at_multiples_of_six() {
    // Native Office colors at both sides of complete and partial cycles (#2510).
    let five = automatic_pie_series(5, "", "", "", "");
    assert_eq!(five.fill_for_point(0), None);
    for (count, index, expected) in [
        (6, 0, Color::new(43, 116, 210)),
        (7, 6, Color::new(138, 171, 241)),
        (11, 10, Color::new(195, 168, 240)),
        (12, 0, Color::new(39, 108, 196)),
        (13, 12, Color::new(164, 188, 244)),
        (19, 18, Color::new(177, 196, 245)),
    ] {
        let series = automatic_pie_series(count, "", "", "", "");
        assert_eq!(
            series.fill_for_point(index),
            Some(expected),
            "{count} points, index {index}"
        );
    }
}

#[test]
fn automatic_pie_preserves_point_series_and_suppressed_fills() {
    let points = r#"<c:dPt><c:idx val="0"/><c:spPr><a:solidFill><a:schemeClr val="accent1"/></a:solidFill></c:spPr></c:dPt>
        <c:dPt><c:idx val="2"/><c:spPr><a:noFill/></c:spPr></c:dPt>"#;
    let series = automatic_pie_series(6, r#"<c:style val="10"/>"#, "<c:varyColors/>", points, "");
    assert_eq!(series.fill_for_point(0), Some(Color::new(50, 132, 237)));
    assert_eq!(series.fill_for_point(1), Some(Color::new(0, 166, 153)));
    assert!(!series.paints_fill_for_point(2));
    assert_eq!(series.fill_for_point(3), Some(Color::new(226, 94, 71)));
    let solid = r#"<c:spPr><a:solidFill><a:srgbClr val="123456"/></a:solidFill></c:spPr>"#;
    let series = automatic_pie_series(7, "", "", solid, "");
    assert_eq!(series.fill_for_point(6), Some(Color::new(18, 52, 86)));
}

#[test]
fn automatic_pie_keeps_outlines_out_of_the_wedge_fill() {
    let line =
        r#"<c:spPr><a:ln><a:solidFill><a:srgbClr val="FFEEDD"/></a:solidFill></a:ln></c:spPr>"#;
    let point = format!(r#"<c:dPt><c:idx val="0"/>{line}</c:dPt>"#);
    let solid = r#"<c:spPr><a:solidFill><a:srgbClr val="123456"/></a:solidFill></c:spPr>"#;
    for (count, color) in [(5, Color::new(50, 132, 237)), (6, Color::new(43, 116, 210))] {
        for properties in [line, &point, &format!("{solid}{point}")] {
            let series = automatic_pie_series(count, "", "", properties, "");
            assert_eq!(series.fill_for_point(0), Some(color), "{properties}");
            if properties.starts_with(solid) {
                assert_eq!(series.fill_for_point(1), Some(Color::new(18, 52, 86)));
            }
        }
    }
}

#[test]
fn automatic_pie_point_shape_restarts_the_fill_but_an_index_alone_does_not() {
    let properties = r#"<c:spPr><a:noFill/></c:spPr>
        <c:dPt><c:idx val="0"/><c:spPr><a:ln><a:noFill/></a:ln></c:spPr></c:dPt>
        <c:dPt><c:idx val="2"/><c:bubble3D val="0"/></c:dPt>
        <c:dPt><c:idx val="3"/><c:spPr/></c:dPt>
        <c:dPt><c:idx val="4"/><c:spPr></c:spPr></c:dPt>"#;
    let series = automatic_pie_series(6, "", "", properties, "");
    assert!(series.paints_fill_for_point(0));
    assert_eq!(series.fill_for_point(0), Some(Color::new(43, 116, 210)));
    assert!(!series.paints_fill_for_point(1));
    assert!(!series.paints_fill_for_point(2));
    assert!(series.paints_fill_for_point(3));
    assert!(series.paints_fill_for_point(4));
}

#[test]
fn automatic_pie_keeps_point_fills_within_the_chart_cache_limit() {
    let properties = r#"<c:dPt><c:idx val="1048576"/><c:spPr><a:noFill/></c:spPr></c:dPt>"#;
    let series = automatic_pie_series(6, "", "", properties, "");
    assert_eq!(series.point_fills.len(), 6);
    assert!(series.point_fill_modes.is_empty());
}

#[test]
fn automatic_pie_reuses_shades_only_within_the_same_whole_percentage() {
    let series = automatic_pie_series(1680, "", "", "", "");
    for (index, color) in [
        (0, Color::new(25, 74, 138)),
        (6, Color::new(25, 74, 138)),
        (12, Color::new(25, 76, 140)),
        (840, Color::new(50, 132, 237)),
        (1674, Color::new(218, 226, 250)),
    ] {
        assert_eq!(series.fill_for_point(index), Some(color), "index {index}");
    }
}

#[test]
fn automatic_pie_honors_disabled_variation_and_excludes_other_styles() {
    let uniform = automatic_pie_series(7, "", r#"<c:varyColors val="0"/>"#, "", "");
    assert_eq!(uniform.fill_for_point(5), Some(Color::new(50, 132, 237)));
    for style in [1, 3, 9, 11, 48] {
        let series = automatic_pie_series(6, &format!(r#"<c:style val="{style}"/>"#), "", "", "");
        assert!(series.point_fills.is_empty());
    }
    for kind in [CHART_STYLE_REL, CHART_COLOR_STYLE_REL] {
        assert!(
            automatic_pie_series(7, "", "", "", kind)
                .point_fills
                .is_empty()
        );
    }
}

#[test]
fn test_chart_style_resolves_package_relative_and_absolute_parts() {
    for host in ["word", "ppt", "xl"] {
        let path = format!("{host}/charts/chart7.xml");
        let style = format!("{host}/styles/line.xml");
        for target in ["../styles/line.xml".to_owned(), format!("/{style}")] {
            let chart = styled_chart(
                &path,
                &relationships(&target, CHART_STYLE_REL, "Internal"),
                Some(&style),
                "<a:ln cap=\"sq\"><a:bevel/></a:ln>",
                &["lineChart"],
            );
            assert_eq!(
                chart.series[0].line_geometry.cap,
                Some(LineCap::Square),
                "{path}, {target}"
            );
            assert_eq!(chart.series[0].line_geometry.join, Some(LineJoin::Bevel));
        }
    }
}

#[test]
fn test_chart_style_leaves_external_missing_and_unrelated_parts_unresolved() {
    for (kind, mode, part) in [
        (CHART_STYLE_REL, "External", Some("xl/styles/line.xml")),
        (CHART_STYLE_REL, "Internal", None),
        (
            "http://schemas.microsoft.com/office/2011/relationships/chartColorStyle",
            "Internal",
            Some("xl/styles/line.xml"),
        ),
    ] {
        let chart = styled_chart(
            "xl/charts/chart7.xml",
            &relationships("../styles/line.xml", kind, mode),
            part,
            "<a:ln cap=\"rnd\"><a:round/></a:ln>",
            &["lineChart"],
        );
        assert_eq!(chart.series[0].line_geometry.cap, None);
        assert_eq!(chart.series[0].line_geometry.join, None);
        assert_eq!(chart.series[0].values, [169.0, -771.0]);
    }
}

#[test]
fn test_chart_style_applies_only_to_line_families_in_mixed_charts() {
    let families = [
        "barChart",
        "lineChart",
        "scatterChart",
        "radarChart",
        "areaChart",
        "pieChart",
    ];
    let chart = styled_chart(
        "ppt/charts/chart7.xml",
        &relationships("style.xml", CHART_STYLE_REL, "Internal"),
        Some("ppt/charts/style.xml"),
        "<a:ln cap=\"flat\"><a:miter lim=\"600000\"/></a:ln>",
        &families,
    );
    assert_eq!(chart.series.len(), families.len());
    for (index, series) in chart.series.iter().enumerate() {
        let should_inherit = (1..=3).contains(&index);
        assert_eq!(
            series.line_geometry.cap,
            should_inherit.then_some(LineCap::Flat),
            "{}",
            families[index]
        );
        assert_eq!(
            series.line_geometry.join,
            should_inherit.then_some(LineJoin::Miter)
        );
        assert_eq!(
            series.line_geometry.miter_limit,
            should_inherit.then_some(6.0)
        );
    }
}

#[test]
fn test_chart_style_inherited_miter_uses_measured_default_when_limit_is_omitted() {
    let chart = styled_chart(
        "word/charts/chart7.xml",
        &relationships("style.xml", CHART_STYLE_REL, "Internal"),
        Some("word/charts/style.xml"),
        "<a:ln><a:miter/></a:ln>",
        &["lineChart"],
    );
    assert_eq!(chart.series[0].line_geometry.cap, None);
    assert_eq!(chart.series[0].line_geometry.join, Some(LineJoin::Miter));
    assert_eq!(chart.series[0].line_geometry.miter_limit, Some(8.0));
}

#[test]
fn test_chart_style_excludes_3d_line_family() {
    let chart = styled_chart(
        "xl/charts/chart7.xml",
        &relationships("style.xml", CHART_STYLE_REL, "Internal"),
        Some("xl/charts/style.xml"),
        "<a:ln cap=\"rnd\"><a:round/></a:ln>",
        &["line3DChart"],
    );
    assert_eq!(chart.series[0].line_geometry.cap, None);
    assert_eq!(chart.series[0].line_geometry.join, None);
}

#[test]
fn test_chart_style_excludes_filled_radar_family() {
    let chart = styled_chart(
        "xl/charts/chart7.xml",
        &relationships("style.xml", CHART_STYLE_REL, "Internal"),
        Some("xl/charts/style.xml"),
        "<a:ln cap=\"rnd\"><a:round/></a:ln>",
        &["filledRadar"],
    );
    assert_eq!(chart.series[0].line_geometry.cap, None);
    assert_eq!(chart.series[0].line_geometry.join, None);
}
