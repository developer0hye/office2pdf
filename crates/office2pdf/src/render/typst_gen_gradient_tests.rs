use super::*;
use crate::config::ConvertOptions;
use crate::internal::{DocxParser, Parser, PptxParser};

fn check_gradient_opacities(doc: &crate::ir::Document) {
    let source = super::super::generate_typst(doc).unwrap().source;
    assert_eq!(source.matches("gradient.linear(").count(), 3);
    // The top band fades from opaque to 20%, the second starts clear,
    // and the last one must reveal both colours of its split backdrop.
    for stop in [
        "(rgb(128, 0, 128, 51), 100%)",
        "(rgb(85, 230, 175, 0), 0%)",
        "(rgb(191, 36, 93, 128), 0%)",
        "(rgb(191, 36, 93, 128), 100%)",
    ] {
        assert!(source.contains(stop), "missing {stop} in {source}");
    }
}

#[test]
fn pptx_gradient_stops_reveal_the_backdrop() {
    let data = include_bytes!("../../../../tests/fixtures/pptx/issue-3069-stop-opacity.pptx");
    let (doc, _) = PptxParser.parse(data, &ConvertOptions::default()).unwrap();
    check_gradient_opacities(&doc);
}

#[test]
fn docx_gradient_stops_reveal_the_backdrop() {
    let data = include_bytes!("../../../../tests/fixtures/docx/issue-3069-stop-opacity.docx");
    let (doc, _) = DocxParser.parse(data, &ConvertOptions::default()).unwrap();
    check_gradient_opacities(&doc);
}

fn written(stops: &[(f64, [u8; 3])]) -> String {
    let gradient = GradientFill {
        stops: stops
            .iter()
            .map(|&(position, [r, g, b])| GradientStop {
                position,
                color: Color::new(r, g, b),
                opacity: None,
            })
            .collect(),
        angle: 0.0,
    };
    let mut out = String::new();
    write_gradient_fill(&mut out, &gradient, None);
    out
}

const ORANGE: [u8; 3] = [255, 165, 0];
const PURPLE: [u8; 3] = [128, 0, 128];

#[test]
fn a_single_colour_fade_needs_only_its_endpoints() {
    let gradient = GradientFill {
        stops: [Some(0.2), None]
            .into_iter()
            .enumerate()
            .map(|(i, opacity)| GradientStop {
                position: 1.0 - i as f64,
                color: Color::new(18, 85, 212),
                opacity,
            })
            .collect(),
        angle: 90.0,
    };
    let mut out = String::new();
    write_gradient_fill(&mut out, &gradient, Some(0.5));
    assert_eq!(
        out,
        "gradient.linear((rgb(18, 85, 212, 128), 0%), (rgb(18, 85, 212, 26), 100%), angle: 90deg, space: rgb)"
    );
}

#[test]
fn opacity_is_linear_even_where_the_rgb_curve_is_not() {
    let mut gradient = GradientFill {
        stops: vec![
            GradientStop {
                position: 1.0,
                color: Color::new(128, 0, 128),
                opacity: Some(0.2),
            },
            GradientStop {
                position: 0.0,
                color: Color::new(255, 165, 0),
                opacity: None,
            },
        ],
        angle: 0.0,
    };
    let mut source = String::new();
    write_gradient_fill(&mut source, &gradient, None);
    for stop in [
        "(rgb(246, 153, 53, 204), 25%)",
        "(rgb(221, 121, 94, 153), 50%)",
        "(rgb(181, 69, 119, 102), 75%)",
        "(rgb(128, 0, 128, 51), 100%)",
    ] {
        assert!(source.contains(stop), "{stop} in {source}");
    }
    gradient.stops.reverse();
    let mut forward = String::new();
    write_gradient_fill(&mut forward, &gradient, None);
    assert_eq!(source, forward);
}

#[test]
fn a_lone_resolved_stop_keeps_its_opacity_in_the_solid_fallback() {
    let gradient = GradientFill {
        stops: vec![GradientStop {
            position: 0.4,
            color: Color::new(90, 110, 230),
            opacity: Some(0.5),
        }],
        angle: 45.0,
    };
    let mut source = String::new();
    write_gradient_fill(&mut source, &gradient, Some(0.75));
    assert_eq!(source, "rgb(90, 110, 230, 96)");
}

#[test]
fn two_colours_are_blended_along_the_curve_of_office() {
    // PowerPoint's page at 110 DPI shows (248, 155, 47), (224, 124, 91) and (184, 75, 119)
    // at the quarters of this gradient.
    let source = written(&[(0.0, ORANGE), (1.0, PURPLE)]);
    for stop in [
        "gradient.linear((rgb(255, 165, 0), 0%), ",
        "(rgb(246, 153, 53), 25%)",
        "(rgb(221, 121, 94), 50%)",
        "(rgb(181, 69, 119), 75%)",
        ", (rgb(128, 0, 128), 100%), space: rgb)",
    ] {
        assert!(source.contains(stop), "{stop} in {source}");
    }
}

#[test]
fn the_order_of_the_stops_in_the_file_does_not_matter() {
    assert_eq!(
        written(&[(1.0, PURPLE), (0.0, ORANGE)]),
        written(&[(0.0, ORANGE), (1.0, PURPLE)])
    );
}

#[test]
fn three_colours_are_blended_evenly() {
    assert_eq!(
        written(&[(0.0, ORANGE), (0.375, [0, 160, 80]), (1.0, PURPLE)]),
        "gradient.linear((rgb(255, 165, 0), 0%), (rgb(0, 160, 80), 37.5%), \
         (rgb(128, 0, 128), 100%), space: rgb)"
    );
}

#[test]
fn stops_short_of_an_end_leave_the_rest_of_the_shape_in_their_colour() {
    // PowerPoint blends this one evenly, although it has two colours only.
    assert_eq!(
        written(&[(0.2, ORANGE), (0.7, PURPLE)]),
        "gradient.linear((rgb(255, 165, 0), 0%), (rgb(255, 165, 0), 20%), \
         (rgb(128, 0, 128), 70%), (rgb(128, 0, 128), 100%), space: rgb)"
    );
}
