//! The icons of conditional formats.
//!
//! Excel for Mac 16.118 prints them as sprites of 12 x 12 pixels, the ratings
//! as sprites of 15 x 14. They are drawn as shapes here, whose corners are
//! stated in the pixels of the first.

use std::f64::consts::TAU;
use std::fmt::Write;

use super::{format_f64, format_geometry, rgb};
use crate::ir::{
    Alignment, Block, CellVerticalAlign, Color, ICON_ARROW_DOWN, ICON_ARROW_DOWN_RIGHT,
    ICON_ARROW_RIGHT, ICON_ARROW_UP, ICON_ARROW_UP_RIGHT, ICON_BOXES, ICON_CHECK, ICON_CIRCLE,
    ICON_CROSS, ICON_DASH, ICON_DIAMOND, ICON_DISC_CHECK, ICON_DISC_CROSS, ICON_DISC_MARK,
    ICON_FLAG, ICON_HALF_STAR, ICON_LIGHT, ICON_MARK, ICON_QUARTERS, ICON_RATINGS, ICON_STAR,
    ICON_TRIANGLE_DOWN, ICON_TRIANGLE_UP, ICON_WARNING, IconShading, Insets, TableCell,
    icon_size_pt,
};

type Point = (f64, f64);

/// The sprite, in its own pixels.
const SPRITE_SIZE: f64 = 12.0;

/// Where the ramp of the arrows ends, as the sum of both coordinates.
const RAMP_LENGTH: f64 = 23.0;

/// The outline of a shape is one pixel wide and lies within the shape
/// (issue #1201).
const OUTLINE_WIDTH: f64 = 1.0;

/// How far an icon stays above the lower edge of its row, and below the upper
/// one, in points.
const VERTICAL_INSET_PT: f64 = 1.0;

/// An up arrow, read from the soft mask of its sprite. The head takes half of
/// the length, and the shaft 5 of the 11 columns (issue #1135). The other
/// arrows are its mirror images.
const UP_ARROW: [Point; 7] = [
    (5.5, 0.0),
    (11.0, 6.0),
    (8.0, 6.0),
    (8.0, 12.0),
    (3.0, 12.0),
    (3.0, 6.0),
    (0.0, 6.0),
];
const DOWN_RIGHT_ARROW: [Point; 7] = [
    (3.3, 0.0),
    (9.2, 5.9),
    (12.0, 3.8),
    (12.0, 12.0),
    (3.8, 12.0),
    (5.9, 9.2),
    (0.0, 3.3),
];
const DIAMOND: [Point; 4] = [(6.5, 0.0), (12.0, 6.0), (6.5, 12.0), (1.0, 6.0)];
const WARNING: [Point; 3] = [(6.5, 0.0), (12.0, 11.0), (1.0, 11.0)];
const CROSS: [Point; 12] = [
    (1.0, 2.6),
    (2.6, 1.0),
    (6.0, 4.2),
    (9.4, 1.0),
    (11.0, 2.6),
    (7.8, 6.0),
    (11.0, 9.4),
    (9.4, 11.0),
    (6.0, 7.8),
    (2.6, 11.0),
    (1.0, 9.4),
    (4.2, 6.0),
];
const MARK_BAR: [Point; 6] = [
    (5.0, 1.0),
    (8.0, 1.0),
    (8.0, 4.0),
    (7.5, 8.0),
    (5.5, 8.0),
    (5.0, 4.0),
];
const CHECK: [Point; 10] = [
    (0.0, 5.5),
    (1.6, 4.0),
    (4.2, 6.0),
    (9.0, 0.0),
    (11.0, 0.0),
    (12.0, 1.2),
    (11.6, 2.6),
    (6.0, 10.4),
    (4.6, 11.0),
    (0.4, 7.6),
];
const WHITE_CROSS: [Point; 12] = [
    (2.6, 3.8),
    (3.8, 2.6),
    (5.5, 4.3),
    (7.2, 2.6),
    (8.4, 3.8),
    (6.7, 5.5),
    (8.4, 7.2),
    (7.2, 8.4),
    (5.5, 6.7),
    (3.8, 8.4),
    (2.6, 7.2),
    (4.3, 5.5),
];
const WHITE_MARK_BAR: [Point; 4] = [(4.5, 1.8), (6.5, 1.8), (6.1, 6.6), (4.9, 6.6)];
const WHITE_CHECK: [Point; 6] = [
    (1.9, 6.0),
    (3.0, 4.9),
    (4.7, 6.5),
    (8.2, 2.9),
    (9.3, 4.0),
    (4.8, 8.8),
];
const FLAG_POLE: [Point; 6] = [
    (0.3, 0.0),
    (1.5, 0.0),
    (3.0, 5.5),
    (5.2, 12.0),
    (4.1, 12.0),
    (1.9, 5.5),
];
const PENNANT: [Point; 8] = [
    (1.2, 0.0),
    (5.0, 0.0),
    (6.2, 2.0),
    (7.6, 3.2),
    (10.2, 4.2),
    (8.4, 6.0),
    (6.5, 6.0),
    (2.7, 5.2),
];
const STAR: [Point; 10] = [
    (6.3, 1.8),
    (7.7, 4.4),
    (11.8, 4.4),
    (9.2, 7.6),
    (10.4, 12.0),
    (6.3, 9.6),
    (2.2, 12.0),
    (3.4, 7.6),
    (0.8, 4.4),
    (4.9, 4.4),
];
const LEFT_HALF_OF_STAR: [Point; 6] = [
    (6.3, 1.8),
    (6.3, 9.6),
    (2.2, 12.0),
    (3.4, 7.6),
    (0.8, 4.4),
    (4.9, 4.4),
];
const TRIANGLE_DOWN: [Point; 3] = [(1.0, 5.0), (11.0, 5.0), (6.0, 11.0)];
const TRIANGLE_UP: [Point; 3] = [(6.0, 3.0), (11.0, 8.0), (1.0, 8.0)];

const DISC_CENTER: Point = (5.5, 5.5);
const DISC_RADIUS: f64 = 5.5;
const LIGHT_CENTER: Point = (6.5, 6.5);
const LIGHT_RADIUS: f64 = 4.5;

/// The bars of a rating come from a sprite of 15 x 14 pixels, which is as high
/// as the others and that much wider.
const RATING_PIXEL: f64 = SPRITE_SIZE / 14.0;
/// The width of that sprite in the pixels of the others.
const RATING_PIXELS: f64 = 15.0 * RATING_PIXEL;
const RATING_BAR_PITCH: f64 = 4.0 * RATING_PIXEL;
const RATING_BAR_WIDTH: f64 = 3.0 * RATING_PIXEL;
const RATING_BAR_STEP: f64 = 3.0 * RATING_PIXEL;

/// The boxes in the order in which they fill up.
const BOX_CORNERS: [Point; 4] = [(1.0, 6.6), (6.6, 6.6), (1.0, 1.0), (6.6, 1.0)];
const BOX_SIZE: f64 = 4.4;

const WHITE: Color = gray(0xFF);
const BLACK: Color = gray(0x00);
const RING: IconShading = shading(WHITE, WHITE, BLACK);
const LIGHT_CASE: IconShading = shading(gray(0x14), BLACK, gray(0x40));
const EMPTY_STAR: IconShading = shading(gray(0xF4), gray(0xCC), gray(0x9E));
const EMPTY_BAR: IconShading = shading(gray(0xD4), gray(0xD4), gray(0xA2));
const EMPTY_BOX: IconShading = shading(gray(0xED), gray(0xE6), gray(0xDE));

const fn gray(level: u8) -> Color {
    Color {
        r: level,
        g: level,
        b: level,
    }
}

const fn shading(fill_start: Color, fill_end: Color, outline: Color) -> IconShading {
    IconShading {
        fill_start,
        fill_end,
        outline,
    }
}

/// The paint of a shape.
#[derive(Clone, Copy)]
enum Paint {
    Shaded(IconShading),
    Flat(Color),
}

enum Shape {
    Polygon(Vec<Point>),
    Disc { center: Point, radius: f64 },
}

/// The shapes of an icon from the back to the front, or `None` for a glyph
/// that stays a character.
fn shapes(glyph: &str, band: Paint) -> Option<Vec<(Shape, Paint)>> {
    let polygon = |points: &[Point]| Shape::Polygon(points.to_vec());
    let disc = || Shape::Disc {
        center: DISC_CENTER,
        radius: DISC_RADIUS,
    };
    let upside_down = |points: &[Point]| {
        let points = points.iter().map(|(x, y)| (*x, SPRITE_SIZE - y));
        Shape::Polygon(points.collect())
    };
    let white = Paint::Flat(WHITE);
    Some(match glyph {
        ICON_ARROW_UP => vec![(polygon(&UP_ARROW), band)],
        ICON_ARROW_DOWN => vec![(upside_down(&UP_ARROW), band)],
        ICON_ARROW_RIGHT => {
            let points = UP_ARROW.iter().map(|(x, y)| (SPRITE_SIZE - y, *x));
            vec![(Shape::Polygon(points.collect()), band)]
        }
        ICON_ARROW_DOWN_RIGHT => vec![(polygon(&DOWN_RIGHT_ARROW), band)],
        ICON_ARROW_UP_RIGHT => vec![(upside_down(&DOWN_RIGHT_ARROW), band)],
        ICON_CIRCLE => vec![(disc(), band)],
        ICON_DIAMOND => vec![(polygon(&DIAMOND), band)],
        ICON_WARNING => vec![(polygon(&WARNING), band)],
        ICON_LIGHT => {
            let light = Shape::Disc {
                center: LIGHT_CENTER,
                radius: LIGHT_RADIUS,
            };
            let case: Shape = rectangle((1.0, 1.0), (11.0, 11.0));
            vec![(case, Paint::Shaded(LIGHT_CASE)), (light, band)]
        }
        ICON_CROSS => vec![(polygon(&CROSS), band)],
        ICON_MARK => vec![
            (polygon(&MARK_BAR), band),
            (rectangle((5.0, 8.3), (3.0, 2.7)), band),
        ],
        ICON_CHECK => vec![(polygon(&CHECK), band)],
        ICON_DISC_CROSS => vec![(disc(), band), (polygon(&WHITE_CROSS), white)],
        ICON_DISC_MARK => vec![
            (disc(), band),
            (polygon(&WHITE_MARK_BAR), white),
            (rectangle((4.7, 7.5), (1.6, 1.6)), white),
        ],
        ICON_DISC_CHECK => vec![(disc(), band), (polygon(&WHITE_CHECK), white)],
        ICON_FLAG => vec![
            (polygon(&PENNANT), band),
            (polygon(&FLAG_POLE), Paint::Flat(BLACK)),
        ],
        ICON_STAR => vec![(polygon(&STAR), band)],
        ICON_HALF_STAR => vec![
            (polygon(&STAR), Paint::Shaded(EMPTY_STAR)),
            (polygon(&LEFT_HALF_OF_STAR), band),
        ],
        ICON_TRIANGLE_DOWN => vec![(polygon(&TRIANGLE_DOWN), band)],
        ICON_TRIANGLE_UP => vec![(polygon(&TRIANGLE_UP), band)],
        ICON_DASH => vec![(rectangle((0.0, 5.0), (11.0, 3.0)), band)],
        _ => return counted_shapes(glyph, band),
    })
}

/// The icons that count: bars, boxes and quarters of a disc.
fn counted_shapes(glyph: &str, band: Paint) -> Option<Vec<(Shape, Paint)>> {
    let count_in = |glyphs: &[&str]| glyphs.iter().position(|other| *other == glyph);
    let paint = |is_filled: bool, empty: IconShading| {
        if is_filled {
            band
        } else {
            Paint::Shaded(empty)
        }
    };
    if let Some(filled) = count_in(&ICON_RATINGS) {
        let bar = |index: usize| {
            let height: f64 = SPRITE_SIZE - RATING_BAR_STEP * (3 - index) as f64;
            let corner: Point = (RATING_BAR_PITCH * index as f64, SPRITE_SIZE - height);
            let bar: Shape = rectangle(corner, (RATING_BAR_WIDTH, height));
            (bar, paint(index < filled, EMPTY_BAR))
        };
        return Some((0..4).map(bar).collect());
    }
    if let Some(filled) = count_in(&ICON_BOXES) {
        let boxes = BOX_CORNERS.iter().enumerate().map(|(index, corner)| {
            let square: Shape = rectangle(*corner, (BOX_SIZE, BOX_SIZE));
            (square, paint(index < filled, EMPTY_BOX))
        });
        return Some(boxes.collect());
    }
    let quarters: usize = count_in(&ICON_QUARTERS)?;
    let disc = |paint: Paint| {
        let shape = Shape::Disc {
            center: DISC_CENTER,
            radius: DISC_RADIUS,
        };
        (shape, paint)
    };
    Some(match quarters {
        0 => vec![disc(Paint::Shaded(RING))],
        4 => vec![disc(band)],
        _ => vec![
            disc(Paint::Shaded(RING)),
            (Shape::Polygon(sector(quarters)), band),
        ],
    })
}

fn rectangle((x, y): Point, (width, height): Point) -> Shape {
    let (right, bottom) = (x + width, y + height);
    Shape::Polygon(vec![(x, y), (right, y), (right, bottom), (x, bottom)])
}

/// So many quarters of a disc, clockwise from the top.
fn sector(quarters: usize) -> Vec<Point> {
    const STEPS_PER_QUARTER: usize = 8;
    let (x, y) = DISC_CENTER;
    let rim = (0..=quarters * STEPS_PER_QUARTER).map(|step| {
        let angle: f64 = TAU * step as f64 / (4 * STEPS_PER_QUARTER) as f64;
        (x + DISC_RADIUS * angle.sin(), y - DISC_RADIUS * angle.cos())
    });
    std::iter::once(DISC_CENTER).chain(rim).collect()
}

/// Where the cell of an icon keeps it.
pub(super) struct IconSeat {
    pub(super) cell_inset: Insets,
    /// Only for an icon that stands without a value.
    pub(super) alignment: Option<Alignment>,
    pub(super) cell_width: Option<f64>,
    pub(super) vertical_align: Option<CellVerticalAlign>,
    pub(super) row_height: Option<f64>,
    /// The size of the cell's font, before the sheet is scaled.
    pub(super) font_size: f64,
    pub(super) scale: f64,
}

/// How a cell aligns its icon, which only one that hides its value does.
pub(super) fn alignment_without_value(cell: &TableCell) -> Option<Alignment> {
    let [Block::Paragraph(paragraph)] = cell.content.as_slice() else {
        return None;
    };
    let hides_value: bool = paragraph.runs.iter().all(|run| run.text.is_empty());
    paragraph.style.alignment.filter(|_| hides_value)
}

/// The left edge of an icon in its cell, in points of the sheet.
///
/// An icon beside a value stands at the left whatever the cell states. One
/// without a value is centred by whole points, and ends a point farther from
/// the right edge than others start from the left one.
fn left_edge(glyph: &str, size: f64, seat: &IconSeat) -> f64 {
    let inset: f64 = (seat.font_size / 6.0).round();
    let width: f64 = if ICON_RATINGS.contains(&glyph) {
        (size * RATING_PIXELS / SPRITE_SIZE).round()
    } else {
        size
    };
    let cell_width: Option<f64> = seat.cell_width.map(|width| width / seat.scale);
    match (seat.alignment, cell_width) {
        (Some(Alignment::Center), Some(cell_width)) => ((cell_width - width) / 2.0).round(),
        (Some(Alignment::Right), Some(cell_width)) => cell_width - inset - 1.0 - width,
        _ => inset,
    }
}

/// Place an icon in its cell.
///
/// `#place` keeps it out of layout, so that a narrow cell does not wrap its
/// value (issue #367). Its place counts from the content of the cell, which the
/// inset of the cell has already pushed inward (issue #1087).
pub(super) fn write_icon(
    out: &mut String,
    glyph: &str,
    color: Option<Color>,
    shading: Option<IconShading>,
    seat: &IconSeat,
) {
    let size: f64 = icon_size_pt(seat.font_size);
    let left: f64 = left_edge(glyph, size, seat);
    // The icon stands where the line of the value does.
    let top: f64 = match (seat.row_height, seat.vertical_align) {
        (None, _) | (_, Some(CellVerticalAlign::Top)) => VERTICAL_INSET_PT,
        (Some(height), Some(CellVerticalAlign::Center)) => {
            ((height / seat.scale - size) / 2.0).floor()
        }
        (Some(height), _) => height / seat.scale - VERTICAL_INSET_PT - size,
    };
    let pixel: f64 = size * seat.scale / SPRITE_SIZE;
    let _ = write!(
        out,
        "#place(top + left, dx: {}pt, dy: {}pt, box(width: {side}pt, height: {side}pt)[",
        format_geometry(left * seat.scale - seat.cell_inset.left),
        format_geometry(top * seat.scale - seat.cell_inset.top),
        side = format_geometry(size * seat.scale),
    );
    let band: Paint = match shading {
        Some(shading) => Paint::Shaded(shading),
        None => Paint::Flat(color.unwrap_or(BLACK)),
    };
    match shapes(glyph, band) {
        Some(shapes) => {
            for (shape, paint) in &shapes {
                write_shape(out, shape, *paint, pixel);
            }
        }
        None => {
            let fill: String =
                color.map_or(String::new(), |color| format!("fill: {}, ", rgb(&color)));
            let _ = write!(
                out,
                "#place(left + horizon, text({fill}weight: \"bold\")[{glyph}])"
            );
        }
    }
    out.push_str("])");
}

/// Draw a shape. `pixel` is the size of a pixel of the sprite in points.
fn write_shape(out: &mut String, shape: &Shape, paint: Paint, pixel: f64) {
    let length = |pixels: f64| format_f64(pixels * pixel);
    let fill: String = match paint {
        Paint::Flat(color) => rgb(&color),
        Paint::Shaded(shading) => ramp(shape, &shading),
    };
    let outline: Option<String> = match paint {
        Paint::Flat(_) => None,
        Paint::Shaded(shading) => Some(format!(
            "{}pt + {}",
            length(OUTLINE_WIDTH),
            rgb(&shading.outline)
        )),
    };
    match shape {
        Shape::Polygon(points) => {
            let corners = |points: &[Point]| -> String {
                points
                    .iter()
                    .map(|(x, y)| format!("({}pt, {}pt)", length(*x), length(*y)))
                    .collect::<Vec<String>>()
                    .join(", ")
            };
            let _ = write!(
                out,
                "#place(top + left, polygon(fill: {fill}, stroke: none, {}))",
                corners(points)
            );
            if let Some(outline) = outline {
                // A stroke has no inset, so it runs along a path half its
                // width further in.
                let _ = write!(
                    out,
                    "#place(top + left, polygon(stroke: {outline}, {}))",
                    corners(&inset_polygon(points, OUTLINE_WIDTH / 2.0))
                );
            }
        }
        Shape::Disc { center, radius } => {
            let mut circle = |radius: f64, paint: &str| {
                let _ = write!(
                    out,
                    "#place(top + left, dx: {}pt, dy: {}pt, circle(radius: {}pt, {paint}))",
                    length(center.0 - radius),
                    length(center.1 - radius),
                    length(radius),
                );
            };
            circle(*radius, &format!("fill: {fill}, stroke: none"));
            if let Some(outline) = outline {
                let within: f64 = radius - OUTLINE_WIDTH / 2.0;
                circle(within, &format!("stroke: {outline}"));
            }
        }
    }
}

/// The part of the sprite's diagonal ramp that lies under a shape.
///
/// A gradient spans the box of its own shape, which can be smaller than the
/// sprite.
fn ramp(shape: &Shape, shading: &IconShading) -> String {
    let (start, end): (Point, Point) = match shape {
        Shape::Polygon(points) => {
            let bound = |of: fn(f64, f64) -> f64, none: f64| {
                points.iter().fold((none, none), |(x, y), point| {
                    (of(x, point.0), of(y, point.1))
                })
            };
            (bound(f64::min, f64::MAX), bound(f64::max, f64::MIN))
        }
        Shape::Disc { center, radius } => (
            (center.0 - radius, center.1 - radius),
            (center.0 + radius, center.1 + radius),
        ),
    };
    let color_at = |(x, y): Point| {
        let share: f64 = (x + y) / RAMP_LENGTH;
        let mix = |from: u8, to: u8| {
            (f64::from(from) + (f64::from(to) - f64::from(from)) * share).round() as u8
        };
        let (from, to) = (&shading.fill_start, &shading.fill_end);
        rgb(&Color {
            r: mix(from.r, to.r),
            g: mix(from.g, to.g),
            b: mix(from.b, to.b),
        })
    };
    format!(
        "gradient.linear(angle: 45deg, space: rgb, {}, {})",
        color_at(start),
        color_at(end)
    )
}

/// A closed polygon's vertices moved `distance` toward its interior, each
/// corner landing where its two neighbouring offset edges meet.
///
/// Offsetting the result back out by the same distance reproduces the input,
/// which is what makes a `2 * distance` stroke on it cover exactly the input's
/// outermost band and nothing beyond it. The interior's side of each edge is
/// read from the signed area rather than assumed, so the flipped and
/// transposed arrows inset inward too.
fn inset_polygon(points: &[(f64, f64)], distance: f64) -> Vec<(f64, f64)> {
    let count: usize = points.len();
    let twice_signed_area: f64 = (0..count)
        .map(|index| {
            let (x0, y0) = points[index];
            let (x1, y1) = points[(index + 1) % count];
            x0 * y1 - x1 * y0
        })
        .sum();
    let winding: f64 = if twice_signed_area > 0.0 { 1.0 } else { -1.0 };
    // The inward unit normal of the edge leaving vertex `index`.
    let normal = |index: usize| -> (f64, f64) {
        let (x0, y0) = points[index];
        let (x1, y1) = points[(index + 1) % count];
        let (dx, dy) = (x1 - x0, y1 - y0);
        let length: f64 = dx.hypot(dy);
        (-dy / length * winding, dx / length * winding)
    };
    (0..count)
        .map(|index| {
            let (x, y) = points[index];
            let (arriving_x, arriving_y) = normal((index + count - 1) % count);
            let (leaving_x, leaving_y) = normal(index);
            // Both offset edges are `distance` along their own normal, so
            // their meeting point lies on the normals' sum, scaled to keep
            // that distance. A straight-through vertex has the two normals
            // equal, which the same expression carries.
            let (sum_x, sum_y) = (arriving_x + leaving_x, arriving_y + leaving_y);
            let projection: f64 = sum_x * arriving_x + sum_y * arriving_y;
            if projection.abs() < 1e-9 {
                // An edge doubling straight back on itself has no interior to
                // move into; leave the vertex where it is.
                return (x, y);
            }
            let scale: f64 = distance / projection;
            (x + sum_x * scale, y + sum_y * scale)
        })
        .collect()
}

#[cfg(test)]
#[path = "typst_gen_icons_tests.rs"]
mod tests;
