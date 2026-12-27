//! Seat of an embedded object's preview picture (issue #2500). The expected
//! geometry comes from PowerPoint for Mac 16.118 exports of one-factor probes:
//! the preview fills the graphic frame's `p:xfrm`, whose `rot` and `flipH` turn
//! it, and the `a:xfrm` of the nested `p:pic` is never read. `flipV` was not
//! probed; it is expected to act like `flipH`.

use super::background_image_tests::{BG_IMAGE_RID, build_test_pptx_with_bg_layers};
use super::image_tests::{
    TestSlideImage, build_test_pptx_with_images, get_image, make_test_bmp,
    make_test_emf_polybezier_fill,
};
use super::*;

/// The frame every case uses, in points.
const FRAME: (f64, f64, f64, f64) = (100.0, 120.0, 200.0, 80.0);
/// `a:xfrm` of a preview that agrees with [`FRAME`].
const SAME_XFRM: &str =
    r#"<a:xfrm><a:off x="1270000" y="1524000"/><a:ext cx="2540000" cy="1016000"/></a:xfrm>"#;
/// `a:xfrm` of a preview that disagrees with [`FRAME`] in every respect.
const STALE_XFRM: &str = r#"<a:xfrm rot="5400000" flipH="1" flipV="1"><a:off x="5080000" y="3810000"/><a:ext cx="635000" cy="1905000"/></a:xfrm>"#;

/// How a slide wraps the object: the two forms PowerPoint and other writers
/// use, with and without the shape id of a legacy VML preview.
#[derive(Clone, Copy, Debug)]
enum Wrapper {
    AlternateContent { spid: &'static str },
    Direct,
}

const WRAPPERS: [Wrapper; 3] = [
    Wrapper::AlternateContent {
        spid: r#" spid="_x0000_s1026""#,
    },
    Wrapper::AlternateContent { spid: "" },
    Wrapper::Direct,
];

fn preview(rid: &str, crop: &str, shape_properties: &str) -> String {
    format!(
        r#"<p:pic><p:nvPicPr><p:cNvPr id="0" name=""/><p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="{rid}"/>{crop}<a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr>{shape_properties}</p:spPr></p:pic>"#
    )
}

fn ole_frame(
    wrapper: Wrapper,
    frame_attributes: &str,
    object_attributes: &str,
    pic: &str,
) -> String {
    let object = |spid: &str, content: &str| {
        format!(
            r#"<p:oleObj{spid} name="Worksheet" r:id="rId7" imgW="2540000" imgH="1016000" progId="Excel.Sheet.12"><p:embed/>{content}</p:oleObj>"#
        )
    };
    let data = match wrapper {
        Wrapper::AlternateContent { spid } => format!(
            r#"<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice xmlns:v="urn:schemas-microsoft-com:vml" Requires="v">{}</mc:Choice><mc:Fallback>{}</mc:Fallback></mc:AlternateContent>"#,
            object(spid, ""),
            object("", pic)
        ),
        Wrapper::Direct => object("", pic),
    };
    let emu = |points: f64| (points * 12_700.0) as i64;
    let (x, y, width, height) = FRAME;
    format!(
        r#"<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="4" name="Object 3"{object_attributes}/><p:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect="1"/></p:cNvGraphicFramePr><p:nvPr/></p:nvGraphicFramePr><p:xfrm{frame_attributes}><a:off x="{}" y="{}"/><a:ext cx="{}" cy="{}"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/presentationml/2006/ole">{data}</a:graphicData></a:graphic></p:graphicFrame>"#,
        emu(x),
        emu(y),
        emu(width),
        emu(height)
    )
}

/// Parse a slide holding `shapes`, with `image` behind `rId3`.
fn parse_slide(
    shapes: String,
    file_name: &str,
    image: Vec<u8>,
) -> (Vec<FixedElement>, Vec<String>) {
    let slide_images = vec![TestSlideImage {
        rid: "rId3".to_string(),
        path: format!("../media/{file_name}"),
        data: image,
        relationship_type: None,
    }];
    let data = build_test_pptx_with_images(
        SLIDE_CX,
        SLIDE_CY,
        &[(make_slide_xml(&[shapes]), slide_images)],
    );
    let (doc, warnings) = PptxParser.parse(&data, &ConvertOptions::default()).unwrap();
    (
        first_fixed_page(&doc).elements.clone(),
        warnings.iter().map(ToString::to_string).collect(),
    )
}

fn parse_bitmap_slide(shapes: String) -> (Vec<FixedElement>, Vec<String>) {
    parse_slide(shapes, "image1.bmp", make_test_bmp())
}

fn assert_seat(element: &FixedElement, expected: (f64, f64, f64, f64), case: &str) {
    let image = get_image(element);
    let actual = (element.x, element.y, element.width, element.height);
    let close = |a: f64, b: f64| (a - b).abs() < 0.01;
    assert!(
        close(actual.0, expected.0)
            && close(actual.1, expected.1)
            && close(actual.2, expected.2)
            && close(actual.3, expected.3)
            && close(image.width.unwrap(), expected.2)
            && close(image.height.unwrap(), expected.3),
        "{case}: expected {expected:?}, got {actual:?} holding {:?} x {:?}",
        image.width,
        image.height
    );
}

#[test]
fn an_ole_preview_fills_its_graphic_frame() {
    for wrapper in WRAPPERS {
        for (label, own_xfrm) in [
            ("agreeing", SAME_XFRM),
            ("stale", STALE_XFRM),
            ("absent", ""),
        ] {
            let case = format!("{wrapper:?}, {label} picture transform");
            let frame = ole_frame(wrapper, "", "", &preview("rId3", "", own_xfrm));
            let (elements, warnings) = parse_bitmap_slide(frame);

            assert_eq!(elements.len(), 1, "{case}");
            assert_seat(&elements[0], FRAME, &case);
            let image = get_image(&elements[0]);
            assert_eq!(image.rotation_deg.unwrap_or(0.0), 0.0, "{case}");
            assert!(!image.flip_h && !image.flip_v, "{case}");
            assert!(warnings.is_empty(), "{case}: {warnings:?}");
        }
    }
}

#[test]
fn the_frames_own_rotation_and_mirrors_turn_the_preview() {
    for (attributes, rotation, flip_h, flip_v) in [
        (r#" rot="1800000""#, 30.0, false, false),
        (r#" flipH="1""#, 0.0, true, false),
        (r#" rot="5400000" flipV="true""#, 90.0, false, true),
    ] {
        // The picture states nothing, or a stale transform.
        for own_xfrm in ["", STALE_XFRM] {
            let frame = ole_frame(
                Wrapper::AlternateContent { spid: "" },
                attributes,
                "",
                &preview("rId3", "", own_xfrm),
            );
            let (elements, _) = parse_bitmap_slide(frame);

            assert_seat(&elements[0], FRAME, attributes);
            let image = get_image(&elements[0]);
            assert_eq!(
                image.rotation_deg.unwrap_or(0.0),
                rotation,
                "{attributes} {own_xfrm}"
            );
            assert_eq!(
                (image.flip_h, image.flip_v),
                (flip_h, flip_v),
                "{attributes} {own_xfrm}"
            );
        }
    }
}

/// Each frame starts afresh: the transform of the object before it does not carry
/// over, and an ordinary picture after them still takes its own.
#[test]
fn an_ordinary_picture_after_an_ole_frame_keeps_its_own_transform() {
    let turned = ole_frame(
        Wrapper::Direct,
        r#" rot="1800000""#,
        "",
        &preview("rId3", "", SAME_XFRM),
    );
    let upright = ole_frame(Wrapper::Direct, "", "", &preview("rId3", "", SAME_XFRM));
    let picture = preview("rId3", "", STALE_XFRM);
    let (elements, _) = parse_bitmap_slide(format!("{turned}{upright}{picture}"));

    assert_eq!(elements.len(), 3);
    assert_eq!(get_image(&elements[0]).rotation_deg, Some(30.0));
    assert_seat(&elements[1], FRAME, "object");
    assert_eq!(get_image(&elements[1]).rotation_deg.unwrap_or(0.0), 0.0);
    assert_seat(&elements[2], (400.0, 300.0, 50.0, 150.0), "picture");
    let picture = get_image(&elements[2]);
    assert_eq!(picture.rotation_deg, Some(90.0));
    assert!(picture.flip_h && picture.flip_v);
}

/// The frame's transform is in the group's child coordinates, like any other
/// member's: PowerPoint draws a 100 x 50pt child frame of a doubled group at
/// 200 x 100pt.
#[test]
fn a_group_maps_the_graphic_frame_of_an_ole_preview() {
    let frame = ole_frame(
        Wrapper::AlternateContent { spid: "" },
        "",
        "",
        &preview("rId3", "", STALE_XFRM),
    );
    // Children in (50, 70) + 400 x 300pt land in (10, 20) + 800 x 600pt.
    let group = |attributes: &str| {
        format!(
            r#"<p:grpSp><p:nvGrpSpPr><p:cNvPr id="9" name="Group"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm{attributes}><a:off x="127000" y="254000"/><a:ext cx="10160000" cy="7620000"/><a:chOff x="635000" y="889000"/><a:chExt cx="5080000" cy="3810000"/></a:xfrm></p:grpSpPr>{frame}</p:grpSp>"#
        )
    };
    let (elements, warnings) = parse_bitmap_slide(group(""));
    assert_eq!(elements.len(), 1);
    assert_seat(&elements[0], (110.0, 120.0, 400.0, 160.0), "group");
    assert!(warnings.is_empty(), "{warnings:?}");

    let (elements, _) = parse_bitmap_slide(group(r#" rot="5400000""#));
    assert_eq!(get_image(&elements[0]).rotation_deg, Some(90.0));
}

#[test]
fn an_ole_preview_on_a_layout_or_master_prints_on_its_slide() {
    let frame = ole_frame(
        Wrapper::AlternateContent { spid: "" },
        "",
        "",
        &preview(BG_IMAGE_RID, "", STALE_XFRM),
    );
    let part = |root: &str, shapes: &str| {
        format!(
            r#"<?xml version="1.0" encoding="UTF-8"?><p:{root} xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>{shapes}</p:spTree></p:cSld></p:{root}>"#
        )
    };
    for (layout, master) in [(frame.as_str(), ""), ("", frame.as_str())] {
        let data = build_test_pptx_with_bg_layers(
            &part("sld", ""),
            &part("sldLayout", layout),
            &part("sldMaster", master),
        );
        let (doc, warnings) = PptxParser.parse(&data, &ConvertOptions::default()).unwrap();
        let elements = &first_fixed_page(&doc).elements;

        let case = if layout.is_empty() {
            "master"
        } else {
            "layout"
        };
        assert_eq!(elements.len(), 1, "{case}");
        assert_seat(&elements[0], FRAME, case);
        assert!(warnings.is_empty(), "{case}: {warnings:?}");
    }
}

/// Only the seat comes from the frame. The crop, the outline and the shape the
/// preview is cut to are the picture's.
#[test]
fn an_ole_preview_keeps_its_crop_outline_and_shape() {
    let properties = format!(
        r#"{STALE_XFRM}<a:prstGeom prst="roundRect"><a:avLst/></a:prstGeom><a:ln w="50800"><a:solidFill><a:srgbClr val="7030A0"/></a:solidFill></a:ln>"#
    );
    let frame = ole_frame(
        Wrapper::AlternateContent { spid: "" },
        "",
        "",
        &preview("rId3", r#"<a:srcRect l="50000" b="25000"/>"#, &properties),
    );
    let (elements, _) = parse_bitmap_slide(frame);

    assert_seat(&elements[0], FRAME, "cropped preview");
    let image = get_image(&elements[0]);
    let crop = image.crop.expect("the crop survives");
    assert_eq!((crop.left, crop.bottom), (0.5, 0.25));
    let stroke = image.stroke.as_ref().expect("the outline survives");
    assert_eq!(
        (stroke.width, stroke.color),
        (4.0, Color::new(112, 48, 160))
    );
    assert!(image.clip_shape.is_some());
}

#[test]
fn an_emf_preview_is_drawn_and_a_broken_wmf_preview_is_reported() {
    let frame = ole_frame(
        Wrapper::AlternateContent { spid: "" },
        "",
        "",
        &preview("rId3", "", STALE_XFRM),
    );
    let (elements, warnings) =
        parse_slide(frame.clone(), "image1.emf", make_test_emf_polybezier_fill());
    assert_eq!(elements.len(), 1);
    assert_seat(&elements[0], FRAME, "EMF");
    assert_eq!(get_image(&elements[0]).format, ImageFormat::Svg);
    assert!(warnings.is_empty(), "{warnings:?}");

    let placeable_wmf_key = vec![0xD7, 0xCD, 0xC6, 0x9A, 0, 0];
    let (elements, warnings) = parse_slide(frame, "image1.wmf", placeable_wmf_key);
    assert!(elements.is_empty());
    assert_eq!(warnings.len(), 1, "{warnings:?}");
    assert!(warnings[0].contains("image1.wmf"), "{warnings:?}");
}

/// Add-ins keep their state in a hidden object that PowerPoint does not print,
/// so its preview is neither drawn nor reported as missing.
#[test]
fn a_hidden_ole_object_draws_and_reports_nothing() {
    for (file_name, image) in [
        ("image1.bmp", make_test_bmp()),
        ("image1.wmf", vec![0xD7, 0xCD, 0xC6, 0x9A]),
    ] {
        for hidden in [r#" hidden="1""#, r#" hidden="true""#] {
            let frame = ole_frame(
                Wrapper::AlternateContent { spid: "" },
                "",
                hidden,
                &preview("rId3", "", SAME_XFRM),
            );
            // The properties also come with children, such as an identifier.
            let with_children = frame.replacen(
                &format!("{hidden}/>"),
                &format!("{hidden}><a:extLst/></p:cNvPr>"),
                1,
            );
            assert_ne!(frame, with_children);
            for frame in [frame, with_children] {
                let (elements, warnings) = parse_slide(frame, file_name, image.clone());
                assert!(elements.is_empty(), "{file_name}");
                assert!(warnings.is_empty(), "{file_name}: {warnings:?}");
            }
        }
    }
    let frame = ole_frame(
        Wrapper::Direct,
        "",
        r#" hidden="0""#,
        &preview("rId3", "", SAME_XFRM),
    );
    assert_eq!(parse_bitmap_slide(frame).0.len(), 1);
}

/// PowerPoint 2007 keeps the preview in the slide's VML drawing alone.
#[test]
fn an_ole_object_without_a_preview_picture_is_reported() {
    for (attributes, expected_warnings) in [("", 1), (r#" hidden="1""#, 0)] {
        let frame = ole_frame(Wrapper::Direct, "", attributes, "");
        let (elements, warnings) = parse_bitmap_slide(frame);
        assert!(elements.is_empty());
        assert_eq!(warnings.len(), expected_warnings, "{warnings:?}");
        assert!(
            warnings
                .iter()
                .all(|warning| warning.contains("slide 1 OLE object omitted")),
            "{warnings:?}"
        );
    }
}
