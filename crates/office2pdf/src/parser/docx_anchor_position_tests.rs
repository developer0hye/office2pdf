//! A text box, a shape, a group and a picture of the body stand where their `wp:anchor` places
//! them, whichever frames it counts from. The positions for #2313 were measured in Word 16.118
//! for Mac. The size tests for #3215 calculate the expected extents from the section.
use super::*;
use std::io::{Cursor, Write};

#[path = "docx_paper_override_tests.rs"]
mod paper_override;

const NAMESPACES: &str = r#"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:wp14="http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" xmlns:wpg="http://schemas.microsoft.com/office/word/2010/wordprocessingGroup" xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="wp14""#;

/// A page of 595pt by 842pt with margins of 90pt above, 60pt on the right, 50pt below and 100pt
/// on the left. The second section of a test has others.
const PAGE: &str = r#"<w:pgSz w:w="11900" w:h="16840"/><w:pgMar w:top="1800" w:right="1200" w:bottom="1000" w:left="2000" w:header="720" w:footer="500" w:gutter="0"/>"#;

/// The default drawing size that `places` uses to find the test objects.
const WIDTH_PT: f64 = 40.0;
const HEIGHT_PT: f64 = 16.0;

const EMU_PER_PT: f64 = 12_700.0;

const TOLERANCE_PT: f64 = 0.15;

const KINDS: [Kind; 4] = [Kind::TextBox, Kind::Shape, Kind::Group, Kind::Picture];

#[derive(Clone, Copy, Debug, PartialEq)]
enum Kind {
    TextBox,
    Shape,
    Group,
    Picture,
}

#[derive(Clone, Copy, Debug)]
enum At {
    Offset(f64),
    Edge(&'static str),
    /// An `mc:Choice` in percent, and the offset Word repeats it as.
    Percent(f64, f64),
}
use At::{Edge, Offset, Percent};

type Axis = (&'static str, At);

fn position(element: &str, (relative_from, at): Axis) -> String {
    let stated = |place: String| {
        format!(r#"<wp:{element} relativeFrom="{relative_from}">{place}</wp:{element}>"#)
    };
    let offset = |points: f64| {
        stated(format!(
            "<wp:posOffset>{}</wp:posOffset>",
            (points * EMU_PER_PT) as i64
        ))
    };
    match at {
        Offset(points) => offset(points),
        Edge(edge) => stated(format!("<wp:align>{edge}</wp:align>")),
        Percent(percent, points) => format!(
            r#"<mc:AlternateContent><mc:Choice Requires="wp14">{}</mc:Choice><mc:Fallback>{}</mc:Fallback></mc:AlternateContent>"#,
            stated(format!(
                "<wp14:pctPos{axis}Offset>{}</wp14:pctPos{axis}Offset>",
                (percent * 1000.0) as i64,
                axis = &element[element.len() - 1..],
            )),
            offset(points)
        ),
    }
}

/// A filled rectangle of `size_pt` at `(x, y)` in its group, with a text in it when it is a box.
fn member(id: u32, (x, y): (f64, f64), (width, height): (f64, f64), text: Option<&str>) -> String {
    let emu = |points: f64| (points * EMU_PER_PT) as i64;
    let text: String = text.map_or(String::new(), |text| {
        format!("<wps:txbx><w:txbxContent><w:p><w:r><w:t>{text}</w:t></w:r></w:p></w:txbxContent></wps:txbx>")
    });
    format!(
        r#"<wps:wsp><wps:cNvPr id="{id}" name="Member {id}"/><wps:cNvSpPr/><wps:spPr><a:xfrm><a:off x="{x}" y="{y}"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="2F75B5"/></a:solidFill><a:ln><a:noFill/></a:ln></wps:spPr>{text}<wps:bodyPr lIns="0" tIns="0" rIns="0" bIns="0"><a:noAutofit/></wps:bodyPr></wps:wsp>"#,
        x = emu(x),
        y = emu(y),
        cx = emu(width),
        cy = emu(height),
    )
}

/// A run that anchors `graphic`, which takes `size_pt` on the page.
fn anchor_run(
    graphic: &str,
    (width, height): (f64, f64),
    (horizontal, vertical): (Axis, Axis),
    wrap: &str,
    hidden: bool,
) -> String {
    format!(
        r#"<w:r><w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="1" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/>{}{}<wp:extent cx="{}" cy="{}"/>{wrap}<wp:docPr id="1" name="Drawing"{}/><a:graphic>{graphic}</a:graphic></wp:anchor></w:drawing></w:r>"#,
        position("positionH", horizontal),
        position("positionV", vertical),
        (width * EMU_PER_PT) as i64,
        (height * EMU_PER_PT) as i64,
        if hidden { r#" hidden="1""# } else { "" },
    )
}

fn group_graphic((width, height): (f64, f64), members: &str) -> String {
    let (cx, cy) = ((width * EMU_PER_PT) as i64, (height * EMU_PER_PT) as i64);
    format!(
        r#"<a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingGroup"><wpg:wgp><wpg:cNvGrpSpPr/><wpg:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="{cx}" cy="{cy}"/><a:chOff x="0" y="0"/><a:chExt cx="{cx}" cy="{cy}"/></a:xfrm></wpg:grpSpPr>{members}</wpg:wgp></a:graphicData>"#
    )
}

fn graphic(kind: Kind) -> String {
    let size: (f64, f64) = (WIDTH_PT, HEIGHT_PT);
    let shape = |text: Option<&str>| {
        format!(
            r#"<a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">{}</a:graphicData>"#,
            member(2, (0.0, 0.0), size, text)
        )
    };
    match kind {
        Kind::TextBox => shape(Some("x")),
        Kind::Shape => shape(None),
        Kind::Group => group_graphic(size, &member(2, (0.0, 0.0), size, None)),
        Kind::Picture => format!(
            r#"<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="2" name="image1.bmp"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rIdImage1"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="{}" cy="{}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData>"#,
            (WIDTH_PT * EMU_PER_PT) as i64,
            (HEIGHT_PT * EMU_PER_PT) as i64,
        ),
    }
}

fn wrapped(kind: Kind, horizontal: Axis, vertical: Axis, wrap: &str) -> String {
    let size: (f64, f64) = (WIDTH_PT, HEIGHT_PT);
    anchor_run(&graphic(kind), size, (horizontal, vertical), wrap, false)
}

fn drawing(kind: Kind, horizontal: Axis, vertical: Axis) -> String {
    wrapped(kind, horizontal, vertical, "<wp:wrapNone/>")
}

/// A paragraph of lines 20pt high, with these gaps above and below in twips.
fn paragraph(before: u32, after: u32, runs: &str) -> String {
    format!(
        r#"<w:p><w:pPr><w:spacing w:before="{before}" w:after="{after}" w:line="400" w:lineRule="exact"/></w:pPr>{runs}</w:p>"#
    )
}

fn text(text: &str) -> String {
    format!("<w:r><w:t>{text}</w:t></w:r>")
}

/// The mark of a section's last paragraph.
fn section_mark(section: &str) -> String {
    format!(
        r#"<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="400" w:lineRule="exact"/><w:sectPr>{section}</w:sectPr></w:pPr></w:p>"#
    )
}

/// A package whose main part holds `body` and `section`, with the parts `(name, root, content)`:
/// a header is an `hdr`, a footer an `ftr` and a chart a `chartSpace`.
fn package(body: &str, section: &str, stories: &[(&str, &str, String)]) -> Vec<u8> {
    const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    const OFFICE: &str = "application/vnd.openxmlformats-officedocument";
    let kind = |root: &str| match root {
        "hdr" => ("wordprocessingml.header", "header"),
        "ftr" => ("wordprocessingml.footer", "footer"),
        _ => ("drawingml.chart", "chart"),
    };
    let mut types = String::new();
    let mut relationships =
        format!(r#"<Relationship Id="rIdImage1" Type="{REL}/image" Target="media/image1.bmp"/>"#);
    for (name, root, _) in stories {
        types.push_str(&format!(
            r#"<Override PartName="/word/{name}.xml" ContentType="{OFFICE}.{}+xml"/>"#,
            kind(root).0
        ));
        relationships.push_str(&format!(
            r#"<Relationship Id="{name}" Type="{REL}/{}" Target="{name}.xml"/>"#,
            kind(root).1
        ));
    }
    let mut parts: Vec<(String, Vec<u8>)> = vec![
        ("[Content_Types].xml".to_string(), format!(r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="bmp" ContentType="image/bmp"/><Override PartName="/word/document.xml" ContentType="{OFFICE}.wordprocessingml.document.main+xml"/>{types}</Types>"#).into_bytes()),
        ("_rels/.rels".to_string(), format!(r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{REL}/officeDocument" Target="word/document.xml"/></Relationships>"#).into_bytes()),
        ("word/_rels/document.xml.rels".to_string(), format!(r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">{relationships}</Relationships>"#).into_bytes()),
        ("word/document.xml".to_string(), format!("<w:document {NAMESPACES}><w:body>{body}<w:sectPr>{section}</w:sectPr></w:body></w:document>").into_bytes()),
        ("word/media/image1.bmp".to_string(), super::image_tests::make_test_bmp()),
    ];
    for (name, root, content) in stories {
        parts.push((
            format!("word/{name}.xml"),
            match *root {
                "chartSpace" => format!("<c:{root} {NAMESPACES}>{content}</c:{root}>"),
                _ => format!("<w:{root} {NAMESPACES}>{content}</w:{root}>"),
            }
            .into_bytes(),
        ));
    }
    let mut zip = zip::ZipWriter::new(Cursor::new(Vec::new()));
    for (name, content) in parts {
        zip.start_file(name, zip::write::SimpleFileOptions::default())
            .unwrap();
        zip.write_all(&content).unwrap();
    }
    zip.finish().unwrap().into_inner()
}

/// The page and the top left corner of a drawing.
type Place = (usize, f64, f64);

fn render_with_options(
    data: &[u8],
    options: &ConvertOptions,
) -> crate::render::typst_gen::TypstOutput {
    let (document, _) = DocxParser.parse(data, options).unwrap();
    crate::render::typst_gen::generate_typst_with_options(&document, options).unwrap()
}

fn places_of(data: &[u8], size: (f64, f64)) -> Vec<Place> {
    places_in(&render_with_options(data, &ConvertOptions::default()), size)
}

/// Solid-filled rectangles and images of the requested size, in page and paint order.
fn places_in(
    output: &crate::render::typst_gen::TypstOutput,
    (width, height): (f64, f64),
) -> Vec<Place> {
    use crate::render::pdf::{PaintedKind, compiled_page_paint_sequences};
    let round = |points: f64| (points * 10.0).round() / 10.0;
    compiled_page_paint_sequences(&output.source, &output.images)
        .unwrap()
        .iter()
        .zip(1..)
        .flat_map(|(page, number)| page.iter().map(move |paint| (number, paint)))
        .filter(|(_, paint)| paint.kind == PaintedKind::Image || paint.rectangle_fill.is_some())
        .map(|(number, paint)| (number, paint.bounds))
        .filter(|(_, (left, top, right, bottom))| {
            (right - left - width).abs() < 0.05 && (bottom - top - height).abs() < 0.05
        })
        .map(|(number, (left, top, _, _))| (number, round(left), round(top)))
        .collect()
}

fn places(data: &[u8]) -> Vec<Place> {
    places_of(data, (WIDTH_PT, HEIGHT_PT))
}

/// Checks that each kind of drawing stands at the places Word gives it when `package_of` puts
/// one at every pair of positions.
fn assert_places(kinds: &[Kind], package_of: impl Fn(Kind) -> Vec<u8>, expected: &[Place]) {
    for kind in kinds {
        let found: Vec<Place> = places(&package_of(*kind));
        let is_near = |(place, word): (&Place, &Place)| {
            place.0 == word.0
                && (place.1 - word.1).abs() < TOLERANCE_PT
                && (place.2 - word.2).abs() < TOLERANCE_PT
        };
        assert!(
            found.len() == expected.len() && found.iter().zip(expected).all(is_near),
            "{kind:?}\n found: {found:?}\n Word:  {expected:?}"
        );
    }
}

/// The first paragraph is 20pt high and has 6pt below it, so the second starts at 116pt. Its own
/// 10pt above stand below that.
fn second_paragraph(runs: &str) -> String {
    paragraph(0, 120, &text("First")) + &paragraph(200, 0, &format!("{runs}{}", text("Second")))
}

#[test]
fn a_drawing_counts_from_the_frame_that_each_axis_names() {
    const DOWN: Axis = ("page", Offset(200.0));
    const ACROSS: Axis = ("page", Offset(30.0));
    #[rustfmt::skip]
    let cases: Vec<(Axis, Axis, Place)> = [
        (("page", Offset(30.0)), 30.0), (("margin", Offset(30.0)), 130.0),
        (("column", Offset(30.0)), 130.0), (("character", Offset(30.0)), 130.0),
        (("leftMargin", Offset(30.0)), 30.0), (("rightMargin", Offset(10.0)), 545.0),
        (("insideMargin", Offset(30.0)), 30.0), (("outsideMargin", Offset(10.0)), 545.0),
        (("page", Offset(-5.0)), -5.0), (("margin", Offset(-60.0)), 40.0),
        (("page", Edge("left")), 0.0), (("page", Edge("center")), 277.5), (("page", Edge("right")), 555.0),
        (("page", Edge("inside")), 0.0), (("page", Edge("outside")), 555.0),
        (("margin", Edge("left")), 100.0), (("margin", Edge("center")), 297.5), (("margin", Edge("right")), 495.0),
        (("margin", Edge("inside")), 100.0), (("margin", Edge("outside")), 495.0),
        (("column", Edge("left")), 100.0), (("column", Edge("center")), 297.5), (("column", Edge("right")), 495.0),
        (("leftMargin", Edge("center")), 30.0), (("leftMargin", Edge("right")), 60.0),
        (("rightMargin", Edge("left")), 535.0), (("rightMargin", Edge("right")), 555.0),
    ]
    .into_iter()
    .map(|(horizontal, x)| (horizontal, DOWN, (1, x, 200.0)))
    .chain([
        (("page", Offset(30.0)), 30.0), (("margin", Offset(30.0)), 120.0),
        (("topMargin", Offset(30.0)), 30.0), (("bottomMargin", Offset(10.0)), 802.0),
        (("insideMargin", Offset(30.0)), 30.0), (("outsideMargin", Offset(10.0)), 802.0),
        (("paragraph", Offset(30.0)), 146.0), (("line", Offset(30.0)), 146.0),
        (("page", Edge("top")), 0.0), (("page", Edge("center")), 413.0), (("page", Edge("bottom")), 826.0),
        (("margin", Edge("top")), 90.0), (("margin", Edge("center")), 433.0), (("margin", Edge("bottom")), 776.0),
        (("margin", Edge("inside")), 90.0), (("margin", Edge("outside")), 776.0),
        (("topMargin", Edge("center")), 37.0), (("topMargin", Edge("bottom")), 74.0),
        (("bottomMargin", Edge("top")), 792.0), (("bottomMargin", Edge("bottom")), 826.0),
    ]
    .into_iter()
    .map(|(vertical, y)| (ACROSS, vertical, (1, 30.0, y))))
    .collect();
    let expected: Vec<Place> = cases.iter().map(|(_, _, place)| *place).collect();
    assert_places(
        &KINDS,
        |kind| {
            let runs: String = cases
                .iter()
                .map(|(horizontal, vertical, _)| drawing(kind, *horizontal, *vertical))
                .collect();
            package(&second_paragraph(&runs), PAGE, &[])
        },
        &expected,
    );
}

#[test]
fn a_character_is_the_place_of_the_anchor_in_its_line() {
    const DOWN: Axis = ("page", Offset(200.0));
    // The place has no width, so an aligned drawing stands beside it or around it.
    assert_places(
        &KINDS,
        |kind| {
            let line = |indent: &str, positions: &[At]| {
                let runs: String = positions
                    .iter()
                    .map(|at| drawing(kind, ("character", *at), DOWN))
                    .collect();
                format!(
                    "<w:p><w:pPr><w:ind {indent}/></w:pPr>{runs}{}</w:p>",
                    text("Text")
                )
            };
            let body: String = line(
                r#"w:left="600" w:firstLine="300""#,
                &[Offset(10.0), Edge("left"), Edge("center"), Edge("right")],
            ) + &line(r#"w:left="600" w:hanging="300""#, &[Offset(10.0)]);
            package(&body, PAGE, &[])
        },
        &[
            (1, 155.0, 200.0),
            (1, 145.0, 200.0),
            (1, 125.0, 200.0),
            (1, 105.0, 200.0),
            (1, 125.0, 200.0),
        ],
    );
}

#[test]
fn only_the_column_moves_a_drawing_to_the_second_column() {
    // Two columns of 200pt with 35pt between them.
    let section: String = format!(r#"{PAGE}<w:cols w:num="2" w:space="700"/>"#);
    let positions: [(Axis, f64); 6] = [
        (("page", Offset(10.0)), 10.0),
        (("margin", Offset(10.0)), 110.0),
        (("column", Offset(10.0)), 345.0),
        (("column", Edge("center")), 415.0),
        (("column", Edge("right")), 495.0),
        (("rightMargin", Offset(10.0)), 545.0),
    ];
    assert_places(
        &KINDS,
        |kind| {
            let runs: String = positions
                .iter()
                .map(|(horizontal, _)| drawing(kind, *horizontal, ("page", Offset(200.0))))
                .collect();
            let body: String = paragraph(0, 0, r#"<w:r><w:br w:type="column"/></w:r>"#)
                + &paragraph(0, 0, &(runs + &text("Second column")));
            package(&body, &section, &[])
        },
        &positions.map(|(_, x)| (1, x, 200.0)),
    );
}

#[test]
fn a_landscape_section_has_a_page_and_margins_of_its_own() {
    let landscape: &str = r#"<w:pgSz w:w="16840" w:h="11900" w:orient="landscape"/><w:pgMar w:top="1000" w:right="1600" w:bottom="1400" w:left="800" w:header="500" w:footer="500" w:gutter="0"/>"#;
    let positions: [(Axis, Axis); 4] = [
        (("page", Offset(10.0)), ("page", Offset(20.0))),
        (("margin", Offset(10.0)), ("margin", Offset(20.0))),
        (
            ("rightMargin", Offset(10.0)),
            ("bottomMargin", Offset(20.0)),
        ),
        (("margin", Edge("right")), ("page", Edge("bottom"))),
    ];
    assert_places(
        &KINDS,
        |kind| {
            let runs: String = positions
                .iter()
                .map(|(horizontal, vertical)| drawing(kind, *horizontal, *vertical))
                .collect();
            let body: String = paragraph(0, 0, &(runs.clone() + &text("Portrait")))
                + &section_mark(PAGE)
                + &paragraph(0, 0, &(runs + &text("Landscape")));
            package(&body, landscape, &[])
        },
        &[
            (1, 10.0, 20.0),
            (1, 110.0, 110.0),
            (1, 545.0, 812.0),
            (1, 495.0, 826.0),
            (2, 10.0, 20.0),
            (2, 50.0, 70.0),
            (2, 772.0, 545.0),
            (2, 722.0, 579.0),
        ],
    );
}

#[test]
fn inside_and_outside_follow_the_number_that_the_page_shows() {
    const DOWN: Axis = ("page", Offset(200.0));
    let section: String = format!(r#"{PAGE}<w:pgNumType w:start="2"/>"#);
    let package_of = |kind: Kind, positions: &[(Axis, Axis)]| {
        let runs: String = positions
            .iter()
            .map(|(horizontal, vertical)| drawing(kind, *horizontal, *vertical))
            .collect();
        let page = |name: &str| paragraph(0, 0, &(runs.clone() + &text(name)));
        let body: String =
            page("Two") + r#"<w:p><w:pPr><w:pageBreakBefore/></w:pPr></w:p>"# + &page("Three");
        package(&body, &section, &[])
    };
    let margins: [(Axis, Axis); 3] = [
        (("insideMargin", Offset(10.0)), DOWN),
        (("outsideMargin", Offset(10.0)), DOWN),
        (("page", Offset(10.0)), ("outsideMargin", Offset(10.0))),
    ];
    assert_places(
        &KINDS,
        |kind| package_of(kind, &margins),
        &[
            (1, 545.0, 200.0),
            (1, 10.0, 200.0),
            (1, 10.0, 10.0),
            (2, 10.0, 200.0),
            (2, 545.0, 200.0),
            (2, 10.0, 802.0),
        ],
    );
    let edges: [(Axis, Axis); 2] = [
        (("margin", Edge("inside")), DOWN),
        (("column", Edge("outside")), DOWN),
    ];
    // A group stands on the side of an odd page, a known limit of `place_group`.
    assert_places(
        &[Kind::TextBox, Kind::Shape, Kind::Picture],
        |kind| package_of(kind, &edges),
        &[
            (1, 495.0, 200.0),
            (1, 100.0, 200.0),
            (2, 100.0, 200.0),
            (2, 495.0, 200.0),
        ],
    );
}

#[test]
fn a_tall_header_and_a_tall_footer_move_the_margins() {
    // The default header reaches down to 36pt + 120pt, and the footer up from 25pt to 105pt
    // above the bottom of the page. The first page has a header of one line.
    let line = |height: u32, name: &str| {
        format!(
            r#"<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="{height}" w:lineRule="exact"/></w:pPr>{}</w:p>"#,
            text(name)
        )
    };
    let stories: [(&str, &str, String); 4] = [
        ("header1", "hdr", line(800, "Header").repeat(3)),
        ("header2", "hdr", line(400, "First header")),
        ("footer1", "ftr", line(800, "Footer").repeat(2)),
        ("footer2", "ftr", line(800, "First footer").repeat(2)),
    ];
    let section: String = format!(
        r#"<w:headerReference w:type="default" r:id="header1"/><w:headerReference w:type="first" r:id="header2"/><w:footerReference w:type="default" r:id="footer1"/><w:footerReference w:type="first" r:id="footer2"/>{PAGE}<w:titlePg/>"#
    );
    let positions: [Axis; 6] = [
        ("margin", Offset(10.0)),
        ("margin", Edge("center")),
        ("margin", Edge("bottom")),
        ("topMargin", Edge("bottom")),
        ("bottomMargin", Offset(10.0)),
        ("page", Offset(10.0)),
    ];
    let expected: Vec<Place> = [
        (1, [100.0, 405.5, 721.0, 74.0, 747.0, 10.0]),
        (2, [166.0, 438.5, 721.0, 140.0, 747.0, 10.0]),
    ]
    .iter()
    .flat_map(|(page, tops)| tops.map(|top| (*page, 10.0, top)))
    .collect();
    assert_places(
        &KINDS,
        |kind| {
            let runs: String = positions
                .iter()
                .map(|vertical| drawing(kind, ("page", Offset(10.0)), *vertical))
                .collect();
            let page = |name: &str| paragraph(0, 0, &(runs.clone() + &text(name)));
            let body: String =
                page("One") + r#"<w:p><w:pPr><w:pageBreakBefore/></w:pPr></w:p>"# + &page("Two");
            package(&body, &section, &stories)
        },
        &expected,
    );
}

#[test]
fn a_paragraph_starts_above_its_own_space() {
    let at_paragraph = |kind| drawing(kind, ("column", Offset(0.0)), ("paragraph", Offset(0.0)));
    // The first paragraph of a page has nothing above it, whatever it asks for.
    let at_page_top: String =
        r#"<w:pPr><w:pageBreakBefore/><w:spacing w:before="360" w:after="0" w:line="400" w:lineRule="exact"/></w:pPr>"#
            .to_string();
    assert_places(
        &KINDS,
        |kind| {
            let body: String = paragraph(0, 120, &text("Six points below"))
                + &paragraph(
                    360,
                    0,
                    &(at_paragraph(kind) + &text("Eighteen points above")),
                )
                + &format!(
                    "<w:p>{at_page_top}{}{}</w:p>",
                    at_paragraph(kind),
                    text("Top")
                );
            package(&body, PAGE, &[])
        },
        &[(1, 100.0, 116.0), (2, 100.0, 90.0)],
    );
}

#[test]
fn an_aligned_group_keeps_its_members_together() {
    // A group of 200pt by 100pt whose members stand at its top left and its bottom right.
    let size: (f64, f64) = (200.0, 100.0);
    let member_size: (f64, f64) = (WIDTH_PT, HEIGHT_PT);
    for text_in_member in [None, Some("x")] {
        let members: String = member(2, (0.0, 0.0), member_size, text_in_member)
            + &member(3, (160.0, 84.0), member_size, text_in_member);
        let group = |horizontal: Axis, vertical: Axis| {
            anchor_run(
                &group_graphic(size, &members),
                size,
                (horizontal, vertical),
                "<wp:wrapNone/>",
                false,
            )
        };
        let runs: String = group(("page", Edge("right")), ("page", Edge("bottom")))
            + &group(("margin", Edge("center")), ("margin", Edge("center")))
            + &group(("margin", Offset(10.0)), ("page", Offset(20.0)));
        assert_eq!(
            places(&package(&second_paragraph(&runs), PAGE, &[])),
            [
                (1, 395.0, 742.0),
                (1, 555.0, 826.0),
                (1, 217.5, 391.0),
                (1, 377.5, 475.0),
                (1, 110.0, 20.0),
                (1, 270.0, 104.0),
            ],
            "{text_in_member:?}"
        );
    }
}

#[test]
fn an_anchored_chart_fills_its_frame() {
    let size: (f64, f64) = (120.0, 80.0);
    let charts: [(&str, Axis, Axis); 5] = [
        (
            "chart1",
            ("margin", Offset(10.0)),
            ("margin", Offset(200.0)),
        ),
        (
            "chart2",
            ("margin", Edge("right")),
            ("page", Edge("bottom")),
        ),
        (
            "chart3",
            ("column", Edge("center")),
            ("paragraph", Offset(20.0)),
        ),
        (
            "chart4",
            ("leftMargin", Offset(5.0)),
            ("bottomMargin", Offset(-100.0)),
        ),
        (
            "chart5",
            ("character", Offset(30.0)),
            ("paragraph", Offset(20.0)),
        ),
    ];
    let graphic_of = |name: &str| {
        format!(
            r#"<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart r:id="{name}"/></a:graphicData>"#
        )
    };
    let runs: Vec<String> = charts
        .iter()
        .map(|(name, horizontal, vertical)| {
            anchor_run(
                &graphic_of(name),
                size,
                (*horizontal, *vertical),
                "<wp:wrapNone/>",
                false,
            )
        })
        .collect();
    let chart: &str = r#"<c:chart><c:plotArea><c:barChart><c:barDir val="col"/><c:grouping val="clustered"/><c:ser><c:idx val="0"/><c:cat><c:strRef><c:strCache><c:pt idx="0"><c:v>A</c:v></c:pt></c:strCache></c:strRef></c:cat><c:val><c:numRef><c:numCache><c:pt idx="0"><c:v>3</c:v></c:pt></c:numCache></c:numRef></c:val></c:ser></c:barChart></c:plotArea></c:chart><c:spPr><a:solidFill><a:srgbClr val="2F75B5"/></a:solidFill><a:ln><a:noFill/></a:ln></c:spPr>"#;
    let parts: Vec<(&str, &str, String)> = charts
        .iter()
        .map(|(name, _, _)| (*name, "chartSpace", chart.to_string()))
        .collect();
    // The third paragraph starts below the 20pt of the second.
    let body: String = second_paragraph(&runs[..4].concat())
        + &paragraph(200, 0, &format!("{}{}", runs[4], text("Third")));
    assert_eq!(
        places_of(&package(&body, PAGE, &parts), size),
        [
            (1, 110.0, 290.0),
            (1, 415.0, 762.0),
            (1, 257.5, 136.0),
            (1, 5.0, 692.0),
            (1, 130.0, 166.0),
        ]
    );

    // A group has one anchor for all it holds, so its chart keeps its place in the flow.
    let in_group: String = group_graphic(
        size,
        &format!(
            "<wpg:graphicFrame><a:graphic>{}</a:graphic></wpg:graphicFrame>",
            graphic_of("chart1")
        ),
    );
    let run: String = anchor_run(
        &in_group,
        size,
        (("page", Offset(0.0)), ("page", Offset(0.0))),
        "<wp:wrapNone/>",
        false,
    );
    let data: Vec<u8> = package(&second_paragraph(&run), PAGE, &parts);
    assert_eq!(places_of(&data, size), []);
}

#[test]
fn an_anchored_chart_is_drawn_once_whatever_it_stands_in() {
    let chart: String = r#"<c:chart><c:plotArea><c:barChart><c:ser><c:idx val="0"/><c:val><c:numRef><c:numCache><c:pt idx="0"><c:v>3</c:v></c:pt></c:numCache></c:numRef></c:val></c:ser></c:barChart></c:plotArea></c:chart>"#.to_string();
    let run: String = anchor_run(
        r#"<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart r:id="chart1"/></a:graphicData>"#,
        (120.0, 80.0),
        (("page", Offset(10.0)), ("page", Offset(20.0))),
        "<wp:wrapNone/>",
        false,
    );
    // The charts in the frame of their anchor, and those in the flow.
    let found = |open: &str, close: &str| -> (usize, usize) {
        let body: String = second_paragraph(&format!("{open}{run}{close}"));
        let data: Vec<u8> = package(&body, PAGE, &[("chart1", "chartSpace", chart.clone())]);
        let (document, _) = DocxParser.parse(&data, &ConvertOptions::default()).unwrap();
        let blocks: Vec<&Block> = document
            .pages
            .iter()
            .flat_map(|page| match page {
                Page::Flow(page) | Page::FlowContinuous(page) => page.content.as_slice(),
                _ => &[],
            })
            .collect();
        let count = |is: fn(&Block) -> bool| blocks.iter().filter(|block| is(block)).count();
        (
            count(|block| matches!(block, Block::DrawingGroup(_))),
            count(|block| matches!(block, Block::Chart(_))),
        )
    };
    for (open, close) in [
        ("", ""),
        ("<w:hyperlink w:anchor=\"x\">", "</w:hyperlink>"),
        ("<w:ins w:id=\"1\">", "</w:ins>"),
        ("<w:moveTo w:id=\"1\">", "</w:moveTo>"),
        ("<w:sdt><w:sdtContent>", "</w:sdtContent></w:sdt>"),
        ("<w:smartTag w:element=\"x\">", "</w:smartTag>"),
        ("<w:customXml w:element=\"x\">", "</w:customXml>"),
        ("<w:fldSimple w:instr=\"PAGE\">", "</w:fldSimple>"),
        ("<w:bdo w:val=\"ltr\">", "</w:bdo>"),
        ("<w:r><w:ruby><w:rubyBase>", "</w:rubyBase></w:ruby></w:r>"),
        ("<w:r><w:object>", "</w:object></w:r>"),
    ] {
        assert_eq!(found(open, close), (1, 0), "{open}");
    }
}

#[test]
fn a_position_in_percent_keeps_its_frame() {
    assert_places(
        &KINDS,
        |kind| {
            let runs: String = drawing(
                kind,
                ("page", Percent(10.0, 59.5)),
                ("margin", Percent(10.0, 70.2)),
            ) + &drawing(
                kind,
                ("margin", Percent(10.0, 43.5)),
                ("page", Percent(10.0, 84.2)),
            );
            package(&second_paragraph(&runs), PAGE, &[])
        },
        &[(1, 59.5, 160.2), (1, 143.5, 84.2)],
    );
}

#[test]
fn relative_text_box_uses_the_printable_width_before_laying_out_its_lines() {
    let data = include_bytes!("../../../../tests/fixtures/docx/issue-3215-relative-text-box.docx");
    // Half of 432pt less the 36pt and 60pt side margins. The stored 72pt
    // wraps the first sentence and pushes the last one below the cutoff.
    assert_eq!(places_of(data, (168.0, 52.0)), [(1, 24.0, 42.0)]);
}

fn relative_box(width: (&str, &str), height: (&str, &str)) -> String {
    let run = drawing(
        Kind::TextBox,
        ("page", Edge("right")),
        ("page", Offset(42.0)),
    );
    run.replace(
        "</wp:anchor>",
        &format!(
            r#"<wp14:sizeRelH relativeFrom="{}"><wp14:pctWidth>{}</wp14:pctWidth></wp14:sizeRelH>
               <wp14:sizeRelV relativeFrom="{}"><wp14:pctHeight>{}</wp14:pctHeight></wp14:sizeRelV></wp:anchor>"#,
            width.0, width.1, height.0, height.1,
        ),
    )
}

#[test]
fn relative_text_box_sizes_each_axis_before_alignment_in_its_own_section() {
    let run = relative_box(("page", "40000"), ("margin", "25000"));
    let landscape = r#"<w:pgSz w:w="16840" w:h="11900" w:orient="landscape"/><w:pgMar w:top="1000" w:right="1600" w:bottom="1400" w:left="800" w:header="500" w:footer="500" w:gutter="0"/>"#;
    let body = second_paragraph(&run) + &section_mark(PAGE) + &second_paragraph(&run);
    let data = package(&body, landscape, &[]);
    assert_eq!(places_of(&data, (238.0, 175.5)), [(1, 357.0, 42.0)]);
    assert_eq!(places_of(&data, (336.8, 118.75)), [(2, 505.2, 42.0)]);
}

#[test]
fn relative_text_box_uses_the_named_edge_and_keeps_an_unstated_axis() {
    for (width, height, size, x) in [
        (
            ("leftMargin", "150000"),
            ("margin", "0"),
            (150.0, 16.0),
            445.0,
        ),
        (
            ("page", "0"),
            ("bottomMargin", "81000"),
            (40.0, 40.5),
            555.0,
        ),
        (
            ("rightMargin", "75000"),
            ("topMargin", "125000"),
            (45.0, 112.5),
            550.0,
        ),
        (
            ("margin", "12500"),
            ("page", " 25000 "),
            (54.375, 210.5),
            540.6,
        ),
    ] {
        let run = relative_box(width, height);
        let data = package(&second_paragraph(&run), PAGE, &[]);
        assert_eq!(
            places_of(&data, size),
            [(1, x, 42.0)],
            "{width:?} {height:?}"
        );
    }
}

#[test]
fn relative_text_box_in_a_story_resizes_the_painted_frame() {
    let header = relative_box(("margin", "40000"), ("topMargin", "50000"));
    let footer = relative_box(("page", "20000"), ("bottomMargin", "60000"));
    let stories = [
        ("header1", "hdr", paragraph(0, 0, &header)),
        ("footer1", "ftr", paragraph(0, 0, &footer)),
    ];
    let section = format!(
        r#"<w:headerReference w:type="default" r:id="header1"/><w:footerReference w:type="default" r:id="footer1"/>{PAGE}"#
    );
    let data = package(&paragraph(0, 0, &text("Body")), &section, &stories);
    assert_eq!(places_of(&data, (174.0, 45.0)), [(1, 421.0, 42.0)]);
    assert_eq!(places_of(&data, (119.0, 30.0)), [(1, 476.0, 42.0)]);
}

#[test]
fn relative_text_box_recomputes_an_inherited_or_repeated_story_on_a_wider_page() {
    let header = relative_box(("margin", "40000"), ("topMargin", "50000")).replace(
        r#"lIns="0" tIns="0" rIns="0" bIns="0""#,
        r#"lIns="25400" tIns="12700" rIns="38100" bIns="25400""#,
    );
    let footer = relative_box(("page", "20000"), ("bottomMargin", "60000"));
    let table = r#"<w:tbl><w:tblPr><w:tblpPr w:horzAnchor="margin" w:vertAnchor="margin" w:tblpX="600" w:tblpY="600"/></w:tblPr><w:tblGrid><w:gridCol w:w="1200"/></w:tblGrid><w:tr><w:tc><w:p><w:r><w:t>Label</w:t></w:r></w:p></w:tc></w:tr></w:tbl>"#;
    let stories = [
        ("header1", "hdr", paragraph(0, 0, &header) + table),
        ("footer1", "ftr", paragraph(0, 0, &footer)),
    ];
    let first = format!(
        r#"<w:headerReference w:type="default" r:id="header1"/><w:footerReference w:type="default" r:id="footer1"/>{PAGE}"#
    );
    // The second section inherits the header and explicitly reuses the footer.
    let landscape = r#"<w:footerReference w:type="default" r:id="footer1"/><w:pgSz w:w="16840" w:h="11900" w:orient="landscape"/><w:pgMar w:top="1000" w:right="1600" w:bottom="1400" w:left="800" w:header="500" w:footer="500" w:gutter="0"/>"#;
    let body =
        paragraph(0, 0, &text("One")) + &section_mark(&first) + &paragraph(0, 0, &text("Two"));
    let data = package(&body, landscape, &stories);
    assert_eq!(places_of(&data, (288.8, 25.0)), [(2, 553.2, 42.0)]);
    assert_eq!(places_of(&data, (168.4, 42.0)), [(2, 673.6, 42.0)]);
    assert_eq!(places_of(&data, (174.0, 45.0)), [(1, 421.0, 42.0)]);
    assert_eq!(places_of(&data, (119.0, 30.0)), [(1, 476.0, 42.0)]);
    let (doc, _) = DocxParser.parse(&data, &ConvertOptions::default()).unwrap();
    for (page, (inner, clip)) in doc.pages.iter().zip([(169.0, 42.0), (283.8, 22.0)]) {
        let Page::Flow(page) = page else {
            panic!("expected flow page")
        };
        let story = page.header.as_ref().unwrap();
        let frame = story
            .paragraphs
            .iter()
            .find_map(|p| p.frame.as_ref())
            .unwrap();
        assert!((frame.width.unwrap() - inner).abs() < 0.01);
        assert_eq!(frame.text_clip_height, Some(clip));
        // The table retains the position set by the section that owns it.
        let table = story
            .shapes
            .iter()
            .find(|s| matches!(s.content, crate::ir::HeaderFooterShapeContent::Table(_)))
            .unwrap();
        assert_eq!((table.frame.x, table.frame.y), (Some(130.0), Some(120.0)));
    }
}

#[test]
fn relative_text_box_accepts_plain_percentages_without_exponent_notation() {
    let run = relative_box(("page", "40%"), ("margin", "12.5%"));
    let data = package(&second_paragraph(&run), PAGE, &[]);
    assert_eq!(places_of(&data, (238.0, 87.75)), [(1, 357.0, 42.0)]);
    let invalid = relative_box(("page", "4e1%"), ("margin", "12.%"));
    assert_eq!(
        places(&package(&second_paragraph(&invalid), PAGE, &[])),
        [(1, 555.0, 42.0)]
    );
}

#[test]
fn relative_text_box_rejects_an_invalid_axis_without_losing_its_neighbor() {
    for value in ["0", "-1", "123.5", "NaN", "3000000000", ""] {
        let run = relative_box(("margin", value), ("page", "25000"));
        let data = package(&second_paragraph(&run), PAGE, &[]);
        assert_eq!(
            places_of(&data, (40.0, 210.5)),
            [(1, 555.0, 42.0)],
            "{value}"
        );
    }
    for (h, v) in [
        ("column", "paragraph"),
        ("topMargin", "leftMargin"),
        ("foo", "bar"),
    ] {
        let run = relative_box((h, "40000"), (v, "25000"));
        let data = package(&second_paragraph(&run), PAGE, &[]);
        assert_eq!(places(&data), [(1, 555.0, 42.0)], "{h} {v}");
    }
}

#[test]
fn relative_text_box_only_reads_its_own_word_drawing_extension() {
    let run = relative_box(("page", "40000"), ("margin", "25000"));
    let foreign = run
        .replace("wp14:", "other:")
        .replace("<wp:anchor ", r#"<wp:anchor xmlns:other="urn:unrelated" "#);
    let renamed = run.replace("wp14:", "size:").replace(
        "<wp:anchor ",
        r#"<wp:anchor xmlns:size="http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing" "#,
    );
    let plain = drawing(
        Kind::TextBox,
        ("page", Offset(25.0)),
        ("page", Offset(60.0)),
    );
    let data = package(&second_paragraph(&(foreign + &renamed + &plain)), PAGE, &[]);
    assert_eq!(places(&data), [(1, 555.0, 42.0), (1, 25.0, 60.0)]);
    assert_eq!(places_of(&data, (238.0, 175.5)), [(1, 357.0, 42.0)]);
}

#[test]
fn relative_text_box_uses_the_full_xml_value_of_each_percentage() {
    let run = relative_box(("page", "4&#48;000"), ("margin", "2<![CDATA[5]]>000"));
    let data = package(&second_paragraph(&run), PAGE, &[]);
    assert_eq!(places_of(&data, (238.0, 175.5)), [(1, 357.0, 42.0)]);
}

#[test]
fn relative_text_box_keeps_its_size_across_drawing_extensions() {
    let extension = r#"<a:extLst><a:ext uri="urn:example"><custom:anchor xmlns:custom="urn:example"><wp14:sizeRelH relativeFrom="page"><wp14:pctWidth>100000</wp14:pctWidth></wp14:sizeRelH></custom:anchor></a:ext></a:extLst>"#;
    let run = relative_box(("page", "40000"), ("margin", "25000"));
    for drawing in [
        run.replace("</wps:spPr>", &format!("{extension}</wps:spPr>")),
        run.replace(
            r#"name="Drawing"/>"#,
            &format!(r#"name="Drawing">{extension}</wp:docPr>"#),
        ),
    ] {
        let data = package(&second_paragraph(&drawing), PAGE, &[]);
        assert_eq!(places_of(&data, (238.0, 175.5)), [(1, 357.0, 42.0)]);
    }
}

#[test]
fn relative_text_box_preserves_auto_height_with_a_relative_width() {
    let run = relative_box(("page", "40000"), ("margin", "20000"))
        .replace("<a:noAutofit/>", "<a:spAutoFit/>");
    let data = package(&second_paragraph(&run), PAGE, &[]);
    assert_eq!(places_of(&data, (238.0, HEIGHT_PT)), [(1, 357.0, 42.0)]);
}

#[test]
fn each_drawing_takes_its_own_anchor() {
    // A drawing that is not shown has an anchor too, which must not reach the next one.
    let hidden: String = anchor_run(
        &graphic(Kind::Shape),
        (WIDTH_PT, HEIGHT_PT),
        (("rightMargin", Offset(0.0)), ("bottomMargin", Offset(0.0))),
        "<wp:wrapNone/>",
        true,
    );
    assert_places(
        &KINDS,
        |kind| {
            let last: String = drawing(kind, ("margin", Offset(20.0)), ("margin", Offset(30.0)));
            let runs: String = [Kind::Picture, Kind::Group, Kind::Shape, Kind::TextBox]
                .map(|other| drawing(other, ("page", Offset(5.0)), ("page", Offset(6.0))))
                .concat();
            package(
                &second_paragraph(&(hidden.clone() + &runs + &last)),
                PAGE,
                &[],
            )
        },
        &[
            (1, 5.0, 6.0),
            (1, 5.0, 6.0),
            (1, 5.0, 6.0),
            (1, 5.0, 6.0),
            (1, 120.0, 120.0),
        ],
    );
}

#[test]
fn a_drawing_in_a_table_cell_counts_from_the_cell() {
    let table = |kind: Kind| {
        let rows: String = ["margin", "leftMargin", "column"]
            .map(|horizontal| {
                format!(
                    r#"<w:tr><w:trPr><w:trHeight w:val="800" w:hRule="exact"/></w:trPr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>{}</w:tc></w:tr>"#,
                    paragraph(
                        0,
                        0,
                        &(drawing(kind, (horizontal, Offset(20.0)), ("paragraph", Offset(5.0)))
                            + &text("Cell"))
                    )
                )
            })
            .concat();
        format!(
            r#"<w:tbl><w:tblPr><w:tblW w:w="4000" w:type="dxa"/><w:tblLayout w:type="fixed"/><w:tblCellMar><w:left w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tblCellMar></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid>{rows}</w:tbl>"#
        )
    };
    assert_places(
        &KINDS,
        |kind| {
            package(
                &(paragraph(0, 0, &text("Table")) + &table(kind) + &paragraph(0, 0, "")),
                PAGE,
                &[],
            )
        },
        &[(1, 120.0, 115.0), (1, 120.0, 155.0), (1, 120.0, 195.0)],
    );
}

#[test]
fn a_drawing_with_text_beside_it_stays_at_its_place_in_the_text() {
    const SQUARE: &str = r#"<wp:wrapSquare wrapText="bothSides"/>"#;
    for kind in [Kind::TextBox, Kind::Shape, Kind::Group] {
        let runs: String = wrapped(
            kind,
            ("margin", Offset(20.0)),
            ("paragraph", Offset(0.0)),
            SQUARE,
        );
        assert_eq!(
            places(&package(
                &paragraph(0, 0, &(runs + &text("Text"))),
                PAGE,
                &[]
            )),
            [(1, 120.0, 90.0)],
            "{kind:?}"
        );
    }
}

#[test]
fn the_drawings_of_the_fixture_stand_where_word_puts_them() {
    const FIXTURE: &[u8] =
        include_bytes!("../../../../tests/fixtures/docx/issue-2313-anchor-positions.docx");
    // The drawings of each size in the order of the document.
    let expected: [((f64, f64), &[Place]); 6] = [
        (
            (150.0, 24.0),
            &[(1, 20.0, 30.0), (1, 375.0, 30.0), (1, 100.0, 530.0)],
        ),
        ((80.0, 34.0), &[(1, 10.0, 240.0)]),
        ((160.0, 24.0), &[(1, 200.0, 732.0)]),
        ((170.0, 24.0), &[(1, 300.0, 191.1)]),
        ((120.0, 24.0), &[(1, 100.0, 191.1)]),
        (
            (90.0, 60.0),
            &[(1, 40.0, 420.0), (1, 220.0, 290.1), (1, 340.0, 290.1)],
        ),
    ];
    for (size, word) in expected {
        let found: Vec<Place> = places_of(FIXTURE, size);
        // Word rounds the lines above a paragraph to its device pixels.
        let is_near = |(place, word): (&Place, &Place)| {
            place.0 == word.0
                && (place.1 - word.1).abs() < TOLERANCE_PT
                && (place.2 - word.2).abs() < 1.0
        };
        assert!(
            found.len() == word.len() && found.iter().zip(word).all(is_near),
            "{size:?}\n found: {found:?}\n Word:  {word:?}"
        );
    }
}
