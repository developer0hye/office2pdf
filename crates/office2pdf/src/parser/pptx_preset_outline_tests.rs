//! Presets drawn from the definitions of the standard, their paints, flips and text places.

use super::*;

const PT: i64 = 12_700;

/// A preset of 100 x 50pt at (10pt, 20pt). `flips` are attributes of its `a:xfrm`.
fn preset(name: &str, flips: &str, adjustments: &str, text: &str) -> String {
    preset_at(name, flips, adjustments, text, [10, 20, 100, 50])
}

fn preset_at(
    name: &str,
    flips: &str,
    adjustments: &str,
    text: &str,
    [x, y, width, height]: [i64; 4],
) -> String {
    format!(
        r#"<p:sp><p:nvSpPr><p:cNvPr id="2" name="S"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm{flips}><a:off x="{}" y="{}"/><a:ext cx="{}" cy="{}"/></a:xfrm><a:prstGeom prst="{name}"><a:avLst>{adjustments}</a:avLst></a:prstGeom><a:solidFill><a:srgbClr val="6496C8"/></a:solidFill><a:ln w="12700"><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:ln></p:spPr>{text}</p:sp>"#,
        x * PT,
        y * PT,
        width * PT,
        height * PT,
    )
}

fn elements_of(shape: String) -> Vec<FixedElement> {
    let data = build_test_pptx(SLIDE_CX, SLIDE_CY, &[make_slide_xml(&[shape])]);
    let (doc, _warnings) = PptxParser.parse(&data, &ConvertOptions::default()).unwrap();
    first_fixed_page(&doc).elements.clone()
}

/// The outlines of an element, whose points are shares of its box.
fn subpaths(element: &FixedElement) -> &[crate::ir::Subpath] {
    match &get_shape(element).kind {
        ShapeKind::Path { subpaths } => subpaths,
        other => panic!("expected a path, got {other:?}"),
    }
}

fn assert_points(actual: &[(f64, f64)], expected: &[(f64, f64)]) {
    assert_eq!(actual.len(), expected.len(), "{actual:?}");
    for (a, b) in actual.iter().zip(expected) {
        assert!(
            (a.0 - b.0).abs() < 1e-6 && (a.1 - b.1).abs() < 1e-6,
            "{actual:?} instead of {expected:?}"
        );
    }
}

#[test]
fn a_preset_without_code_of_its_own_has_the_outline_of_the_standard() {
    // The slant is a quarter of the shorter side: 12.5 of 100pt.
    let elements = elements_of(preset("trapezoid", "", "", ""));
    let [outline] = subpaths(&elements[0]) else {
        panic!("one outline");
    };
    assert_points(
        &outline.vertices,
        &[(0.0, 1.0), (0.125, 0.0), (0.875, 0.0), (1.0, 1.0)],
    );
    assert!(outline.closed);
}

#[test]
fn an_adjustment_of_the_shape_replaces_that_of_the_preset() {
    let elements = elements_of(preset(
        "trapezoid",
        "",
        r#"<a:gd name="adj" fmla="val 50000"/>"#,
        "",
    ));
    assert_points(
        &subpaths(&elements[0])[0].vertices,
        &[(0.0, 1.0), (0.25, 0.0), (0.75, 0.0), (1.0, 1.0)],
    );
}

#[test]
fn a_ring_keeps_its_hole() {
    let elements = elements_of(preset("donut", "", "", ""));
    assert_eq!(elements.len(), 1);
    assert_eq!(subpaths(&elements[0]).len(), 2);
}

/// A can has a side in the fill of the shape, a lighter top without a line, and lines without
/// a fill.
#[test]
fn each_path_of_a_preset_has_its_own_paint() {
    let elements = elements_of(preset("can", "", "", ""));
    let paints: Vec<(bool, bool)> = elements
        .iter()
        .map(|element| {
            let shape: &Shape = get_shape(element);
            (shape.fill.is_some(), shape.stroke.is_some())
        })
        .collect();
    assert_eq!(paints, [(true, false), (true, false), (false, true)]);

    let fill = |index: usize| get_shape(&elements[index]).fill.unwrap();
    assert_eq!(fill(0), Color::new(0x64, 0x96, 0xC8));
    assert!(fill(1).r > fill(0).r && fill(1).g > fill(0).g && fill(1).b > fill(0).b);
}

#[test]
fn a_preset_is_mirrored_by_its_own_flips() {
    // The tip stands half of the height from the end: 25 of 100pt.
    for (flips, tip_x, shoulder_x) in [
        ("", 1.0, 0.75),
        (r#" flipH="1""#, 0.0, 0.25),
        (r#" flipH="1" flipV="1""#, 0.0, 0.25),
    ] {
        let elements = elements_of(preset("homePlate", flips, "", ""));
        let vertices = &subpaths(&elements[0])[0].vertices;
        assert!(vertices.contains(&(tip_x, 0.5)), "{flips}: {vertices:?}");
        assert!(
            vertices.contains(&(shoulder_x, 0.0)),
            "{flips}: {vertices:?}"
        );
    }

    let elements = elements_of(preset("rtTriangle", r#" flipV="1""#, "", ""));
    let vertices = &subpaths(&elements[0])[0].vertices;
    let mut corners: Vec<(f64, f64)> = vertices.clone();
    corners.sort_by(|a, b| a.partial_cmp(b).unwrap());
    assert_points(&corners, &[(0.0, 0.0), (0.0, 1.0), (1.0, 0.0)]);
}

/// PowerPoint moves the shapes of a mirrored group to the other side and mirrors each.
#[test]
fn a_flipped_group_mirrors_its_shapes() {
    let child = preset_at("homePlate", "", "", "", [10, 10, 50, 20]);
    let group = format!(
        r#"<p:grpSp><p:nvGrpSpPr><p:cNvPr id="10" name="G"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm flipH="1"><a:off x="0" y="0"/><a:ext cx="{w}" cy="{h}"/><a:chOff x="0" y="0"/><a:chExt cx="{w}" cy="{h}"/></a:xfrm></p:grpSpPr>{child}</p:grpSp>"#,
        w = 200 * PT,
        h = 100 * PT,
    );
    let elements = elements_of(group);
    assert_eq!(elements.len(), 1);
    assert!((elements[0].x - 140.0).abs() < 1e-6, "{}", elements[0].x);
    assert!((elements[0].y - 10.0).abs() < 1e-6, "{}", elements[0].y);
    let vertices = &subpaths(&elements[0])[0].vertices;
    assert!(
        vertices.contains(&(0.0, 0.5)),
        "the tip is left: {vertices:?}"
    );
}

#[test]
fn a_curved_connector_is_a_curve_with_ends() {
    let connector = format!(
        r#"<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="2" name="C"/><p:cNvCxnSpPr/><p:nvPr/></p:nvCxnSpPr><p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="{}" cy="{}"/></a:xfrm><a:prstGeom prst="curvedConnector3"><a:avLst/></a:prstGeom><a:ln w="12700"><a:solidFill><a:srgbClr val="000000"/></a:solidFill><a:tailEnd type="triangle"/></a:ln></p:spPr></p:cxnSp>"#,
        100 * PT,
        50 * PT,
    );
    let elements = elements_of(connector);
    let ShapeKind::Polyline {
        points, tail_end, ..
    } = &get_shape(&elements[0]).kind
    else {
        panic!("a line of several points");
    };
    assert_eq!(*tail_end, ArrowHead::Triangle);
    assert_points(
        &[points[0], points[points.len() - 1]],
        &[(0.0, 0.0), (100.0, 50.0)],
    );
    // It passes the middle upright, and leaves the ends level.
    assert!(
        points
            .iter()
            .any(|(x, y)| (x - 50.0).abs() < 1e-6 && (y - 25.0).abs() < 1e-6)
    );
    assert!(points[1].1 < points[1].0 * 0.25, "{points:?}");
}

/// The place of text in a triangle is the middle half of its lower half.
#[test]
fn text_stands_where_the_preset_puts_it() {
    let text = r#"<p:txBody><a:bodyPr lIns="0" tIns="0" rIns="0" bIns="0"/><a:p><a:r><a:t>Go</a:t></a:r></a:p></p:txBody>"#;
    for (flips, top) in [("", 45.0), (r#" flipV="1""#, 20.0)] {
        let elements = elements_of(preset("triangle", flips, "", text));
        let place = elements
            .iter()
            .find(|element| matches!(element.kind, FixedElementKind::TextBox(_)))
            .expect("a text box");
        assert_eq!(
            [place.x, place.y, place.width, place.height].map(|value| (value * 100.0).round()),
            [35.0, top, 50.0, 25.0].map(|value: f64| value * 100.0),
            "{flips}"
        );
    }
}

#[test]
fn an_arc_of_a_flat_ellipse_ends_on_the_ray_of_its_angle() {
    // The chord ends 45 degrees below the centre line, and starts at the top.
    let elements = elements_of(preset("chord", "", "", ""));
    let vertices = &subpaths(&elements[0])[0].vertices;
    let offset = |point: (f64, f64)| ((point.0 - 0.5) * 100.0, (point.1 - 0.5) * 50.0);
    let start = offset(vertices[0]);
    assert!(
        (start.0 - start.1).abs() < 1e-6 && start.0 > 0.0,
        "{start:?}"
    );
    let end = offset(*vertices.last().unwrap());
    assert!(end.0.abs() < 1e-6 && (end.1 + 25.0).abs() < 1e-6, "{end:?}");
    for &(x, y) in vertices {
        let share: f64 = ((x - 0.5) / 0.5).powi(2) + ((y - 0.5) / 0.5).powi(2);
        assert!(
            (share - 1.0).abs() < 1e-6,
            "({x}, {y}) is not on the ellipse"
        );
    }
}

#[test]
fn a_line_after_a_closed_outline_starts_where_that_one_did() {
    // The bar beside the text of the callout: a move, a close, and a line.
    let elements = elements_of(preset("accentCallout1", "", "", ""));
    let lines: Vec<&[(f64, f64)]> = elements
        .iter()
        .flat_map(subpaths)
        .filter(|subpath| subpath.vertices.len() == 2 && !subpath.closed)
        .map(|subpath| subpath.vertices.as_slice())
        .collect();
    let [bar, leader] = lines.as_slice() else {
        panic!("the bar and the line to it: {lines:?}");
    };
    assert_points(bar, &[(-0.08333, 0.0), (-0.08333, 1.0)]);
    assert_points(leader, &[(-0.08333, 0.1875), (-0.38333, 1.125)]);
}

#[test]
fn the_lines_of_a_shape_lie_over_all_its_fills() {
    // The standard names the lines of the cross before the box behind them.
    let elements = elements_of(preset("chartPlus", "", "", ""));
    let [behind, before] = elements.as_slice() else {
        panic!("a box and the lines: {}", elements.len());
    };
    assert!(get_shape(behind).fill.is_some() && get_shape(behind).stroke.is_none());
    assert!(get_shape(before).fill.is_none() && get_shape(before).stroke.is_some());
}

#[test]
fn an_elbow_connector_bends_where_the_standard_says() {
    let connector = |name: &str, flips: &str, adjustments: &str| -> Vec<(f64, f64)> {
        let elements = elements_of(preset(name, flips, adjustments, ""));
        match &get_shape(&elements[0]).kind {
            ShapeKind::Polyline { points, .. } => points.clone(),
            other => panic!("a line, not {other:?}"),
        }
    };
    let adjustments = concat!(
        r#"<a:gd name="adj1" fmla="val 20000"/>"#,
        r#"<a:gd name="adj2" fmla="val 60000"/>"#,
        r#"<a:gd name="adj3" fmla="val 80000"/>"#,
    );
    let points = [
        (0.0, 0.0),
        (20.0, 0.0),
        (20.0, 30.0),
        (80.0, 30.0),
        (80.0, 50.0),
        (100.0, 50.0),
    ];
    assert_points(&connector("bentConnector5", "", adjustments), &points);
    assert_points(
        &connector("bentConnector5", r#" flipH="1""#, adjustments),
        &points.map(|(x, y)| (100.0 - x, y)),
    );
    assert_points(
        &connector("bentConnector4", "", adjustments),
        &[
            (0.0, 0.0),
            (20.0, 0.0),
            (20.0, 30.0),
            (100.0, 30.0),
            (100.0, 50.0),
        ],
    );
}

#[test]
fn a_gradient_that_does_not_turn_with_the_shape_is_not_mirrored_with_it() {
    let angle = |attribute: &str| {
        let shape = preset("rtTriangle", r#" flipH="1""#, "", "").replacen(
            r#"<a:solidFill><a:srgbClr val="6496C8"/></a:solidFill>"#,
            &format!(
                r#"<a:gradFill{attribute}><a:gsLst><a:gs pos="0"><a:srgbClr val="FF0000"/></a:gs><a:gs pos="100000"><a:srgbClr val="0000FF"/></a:gs></a:gsLst><a:lin ang="0" scaled="0"/></a:gradFill>"#
            ),
            1,
        );
        let elements = elements_of(shape);
        get_shape(&elements[0])
            .gradient_fill
            .as_ref()
            .unwrap()
            .angle
    };
    assert_eq!(angle(r#" rotWithShape="1""#), 180.0);
    assert_eq!(angle(r#" rotWithShape="0""#), 0.0);
}

#[test]
fn the_guides_of_a_shape_in_a_group_take_its_drawn_size() {
    // The arrow is 100 x 50pt in the group, which draws it 100 x 25pt: its head is half of
    // the height long, 12.5pt.
    let group = format!(
        r#"<p:grpSp><p:nvGrpSpPr><p:cNvPr id="9" name="G"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="{0}" cy="{1}"/><a:chOff x="0" y="0"/><a:chExt cx="{0}" cy="{0}"/></a:xfrm></p:grpSpPr>{2}</p:grpSp>"#,
        200 * PT,
        100 * PT,
        preset("rightArrow", "", "", ""),
    );
    let elements = elements_of(group);
    assert_eq!((elements[0].width, elements[0].height), (100.0, 25.0));
    let head = subpaths(&elements[0])[0]
        .vertices
        .iter()
        .filter(|point| point.1 == 0.0)
        .map(|point| point.0)
        .collect::<Vec<f64>>();
    assert_eq!(head, [0.875]);
}
