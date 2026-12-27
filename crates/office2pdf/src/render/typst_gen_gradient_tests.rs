use super::*;

fn written(stops: &[(f64, [u8; 3])]) -> String {
    let gradient = GradientFill {
        stops: stops
            .iter()
            .map(|&(position, [r, g, b])| GradientStop {
                position,
                color: Color::new(r, g, b),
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
