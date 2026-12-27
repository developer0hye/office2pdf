//! The places and sizes were read from exports of Excel for Mac 16.118.

use super::*;

const RED: Color = Color { r: 255, g: 0, b: 0 };
const PLAIN: [&str; 21] = [
    ICON_ARROW_UP,
    ICON_ARROW_DOWN,
    ICON_ARROW_RIGHT,
    ICON_ARROW_UP_RIGHT,
    ICON_ARROW_DOWN_RIGHT,
    ICON_CIRCLE,
    ICON_LIGHT,
    ICON_DIAMOND,
    ICON_WARNING,
    ICON_CROSS,
    ICON_MARK,
    ICON_CHECK,
    ICON_DISC_CROSS,
    ICON_DISC_MARK,
    ICON_DISC_CHECK,
    ICON_FLAG,
    ICON_STAR,
    ICON_HALF_STAR,
    ICON_TRIANGLE_DOWN,
    ICON_TRIANGLE_UP,
    ICON_DASH,
];

fn seat(font_size: f64, row_height: f64, vertical_align: Option<CellVerticalAlign>) -> IconSeat {
    IconSeat {
        cell_inset: Insets::default(),
        alignment: None,
        cell_width: Some(60.0),
        vertical_align,
        row_height: Some(row_height),
        font_size,
        scale: 1.0,
    }
}

fn source(glyph: &str, seat: &IconSeat) -> String {
    let mut out = String::new();
    write_icon(&mut out, glyph, Some(RED), None, seat);
    out
}

#[test]
fn every_icon_is_drawn_within_its_sprite() {
    let glyphs = PLAIN
        .iter()
        .chain(&ICON_RATINGS)
        .chain(&ICON_QUARTERS)
        .chain(&ICON_BOXES);
    for glyph in glyphs {
        let shapes = shapes(glyph, Paint::Flat(RED)).expect("a drawn icon");
        for (shape, _) in &shapes {
            let points: Vec<Point> = match shape {
                Shape::Polygon(points) => points.clone(),
                Shape::Disc { center, radius } => vec![
                    (center.0 - radius, center.1 - radius),
                    (center.0 + radius, center.1 + radius),
                ],
            };
            // The bars of a rating reach a pixel farther to the right.
            let width: f64 = RATING_PIXELS;
            let is_within = |value: f64, limit: f64| (-1e-9..=limit + 1e-9).contains(&value);
            assert!(
                points
                    .iter()
                    .all(|(x, y)| is_within(*x, width) && is_within(*y, SPRITE_SIZE)),
                "{glyph}: {points:?}"
            );
        }
        assert!(!source(glyph, &seat(10.0, 13.0, None)).contains(glyph));
    }
    assert!(shapes("?", Paint::Flat(RED)).is_none());
}

/// Of the four bars or boxes of an icon as many are filled as it counts.
#[test]
fn ratings_and_boxes_fill_up_one_by_one() {
    for glyphs in [ICON_RATINGS, ICON_BOXES] {
        let filled: Vec<usize> = glyphs
            .iter()
            .map(|glyph| {
                let shapes = shapes(glyph, Paint::Flat(RED)).expect("a drawn icon");
                assert_eq!(shapes.len(), 4);
                shapes
                    .iter()
                    .filter(|(_, paint)| matches!(paint, Paint::Flat(_)))
                    .count()
            })
            .collect();
        assert_eq!(filled, [0, 1, 2, 3, 4]);
    }
}

#[test]
fn quarters_run_clockwise_from_the_top() {
    let ends: Vec<(f64, f64)> = [1, 2, 3]
        .map(|quarters| *sector(quarters).last().expect("a rim"))
        .map(|(x, y)| (x.round(), y.round()))
        .to_vec();
    // The disc of 11 pixels has its centre at 5.5.
    assert_eq!(ends, [(11.0, 6.0), (6.0, 11.0), (0.0, 6.0)]);
}

/// The size and the distance from the left edge follow the font. The lower
/// edge stays one point above that of the row, and the upper one of a value at
/// the top one point below it.
#[test]
fn an_icon_follows_the_font_and_the_line_of_its_cell() {
    let place = |seat: &IconSeat| -> [f64; 4] {
        let source: String = source(ICON_CIRCLE, seat);
        ["dx: ", "dy: ", "box(width: ", "height: "].map(|name| {
            let (_, rest) = source.split_once(name).expect("a length");
            let (length, _) = rest.split_once("pt").expect("in points");
            length.parse().expect("a number")
        })
    };
    let bottom = Some(CellVerticalAlign::Bottom);
    let center = Some(CellVerticalAlign::Center);
    let top = Some(CellVerticalAlign::Top);
    assert_eq!(place(&seat(8.0, 36.0, bottom)), [1.0, 26.0, 9.0, 9.0]);
    assert_eq!(place(&seat(10.0, 36.0, bottom)), [2.0, 24.0, 11.0, 11.0]);
    assert_eq!(place(&seat(10.0, 36.0, None)), [2.0, 24.0, 11.0, 11.0]);
    assert_eq!(place(&seat(14.0, 36.0, bottom)), [2.0, 20.0, 15.0, 15.0]);
    assert_eq!(place(&seat(16.0, 36.0, bottom)), [3.0, 19.0, 16.0, 16.0]);
    assert_eq!(place(&seat(24.0, 36.0, bottom)), [4.0, 11.0, 24.0, 24.0]);
    assert_eq!(place(&seat(10.0, 14.0, center)), [2.0, 1.0, 11.0, 11.0]);
    assert_eq!(place(&seat(10.0, 36.0, center)), [2.0, 12.0, 11.0, 11.0]);
    assert_eq!(place(&seat(16.0, 36.0, center)), [3.0, 10.0, 16.0, 16.0]);
    assert_eq!(place(&seat(10.0, 19.0, top)), [2.0, 1.0, 11.0, 11.0]);

    let half = IconSeat {
        scale: 0.5,
        cell_inset: Insets {
            top: 0.5,
            left: 3.0,
            ..Insets::default()
        },
        ..seat(10.0, 18.0, bottom)
    };
    assert_eq!(place(&half), [-2.0, 11.5, 5.5, 5.5]);
}

/// An icon without a value stands in the middle, rounded to whole points, or a
/// point farther from the right edge than others are from the left one.
#[test]
fn an_icon_without_a_value_follows_the_alignment() {
    let left = |glyph: &str, font_size: f64, alignment: Alignment, width: f64| -> f64 {
        let seat = IconSeat {
            alignment: Some(alignment),
            cell_width: Some(width),
            ..seat(font_size, 24.0, None)
        };
        let source: String = source(glyph, &seat);
        let (_, rest) = source.split_once("dx: ").expect("a place");
        let (length, _) = rest.split_once("pt").expect("in points");
        length.parse().expect("a number")
    };
    let centered = |size: f64, width: f64| left(ICON_CIRCLE, size, Alignment::Center, width);
    assert_eq!(centered(8.0, 60.0), 26.0);
    assert_eq!(centered(8.0, 54.0), 23.0);
    assert_eq!(centered(10.0, 54.0), 22.0);
    assert_eq!(centered(14.0, 60.0), 23.0);
    assert_eq!(centered(16.0, 60.0), 22.0);
    // The bars of a rating are wider.
    assert_eq!(left(ICON_RATINGS[1], 10.0, Alignment::Center, 54.0), 21.0);
    let to_the_right = |size: f64| left(ICON_CIRCLE, size, Alignment::Right, 66.0);
    assert_eq!(to_the_right(8.0), 55.0);
    assert_eq!(to_the_right(10.0), 52.0);
    assert_eq!(to_the_right(16.0), 46.0);
    assert_eq!(left(ICON_CIRCLE, 10.0, Alignment::Left, 66.0), 2.0);
}

/// A shape that covers a part of the sprite takes that part of its ramp.
#[test]
fn a_small_shape_takes_a_part_of_the_ramp() {
    let shading = IconShading {
        fill_start: Color { r: 0, g: 0, b: 0 },
        fill_end: Color {
            r: 230,
            g: 230,
            b: 230,
        },
        outline: RED,
    };
    let arrow = Shape::Polygon(UP_ARROW.to_vec());
    assert_eq!(
        ramp(&arrow, &shading),
        "gradient.linear(angle: 45deg, space: rgb, rgb(0, 0, 0), rgb(230, 230, 230))"
    );
    let triangle = Shape::Polygon(TRIANGLE_UP.to_vec());
    assert_eq!(
        ramp(&triangle, &shading),
        "gradient.linear(angle: 45deg, space: rgb, rgb(40, 40, 40), rgb(190, 190, 190))"
    );
}
