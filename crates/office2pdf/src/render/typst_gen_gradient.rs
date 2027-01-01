//! The gradient fills of shapes and slide backgrounds.

use std::fmt::Write;

use super::fmt::{format_f64, rgb, rgb_with_alpha};
use super::shapes::opacity_byte;
use crate::ir::{Color, GradientFill, GradientStop};

/// How far the lighter of two values has won at each sixteenth of a two-colour gradient.
///
/// Read from the shading functions of PowerPoint 16.118 for Mac (black to white; the curve
/// predicts orange to purple, two theme colours, and red to blue to within 8 of 255 in linear
/// light, which is where those functions are written). Issue #3064.
const LIGHTER_SHARE: [f64; 17] = [
    0.0, 0.0849, 0.2069, 0.3178, 0.4170, 0.5101, 0.5924, 0.6652, 0.7341, 0.7931, 0.8447, 0.8904,
    0.9276, 0.9574, 0.9808, 0.9948, 1.0,
];

/// What a gradient runs over: the outline that it fills, or the box around that.
#[derive(Clone, Copy, PartialEq)]
pub(super) enum GradientSpread {
    Outline,
    Parent,
}

/// Write a Typst `gradient.linear(...)` expression.
///
/// `opacity` scales every stop alike, the way a shape's fill opacity masks its
/// whole resolved gradient (issue #2159).
pub(super) fn write_gradient_fill(out: &mut String, gradient: &GradientFill, opacity: Option<f64>) {
    write_spread_gradient_fill(out, gradient, opacity, GradientSpread::Outline);
}

pub(super) fn write_spread_gradient_fill(
    out: &mut String,
    gradient: &GradientFill,
    opacity: Option<f64>,
    spread: GradientSpread,
) {
    let paint = |stop: &GradientStop| -> String {
        // Apply the fill mask before quantizing the result to a PDF alpha byte.
        match (stop.opacity, opacity) {
            (None, None) => rgb(&stop.color),
            (alpha, mask) => rgb_with_alpha(
                &stop.color,
                opacity_byte(alpha.unwrap_or(1.0) * mask.unwrap_or(1.0)),
            ),
        }
    };
    // Typst requires at least 2 stops for gradient.linear().
    // Fall back to solid fill if fewer than 2 stops.
    if gradient.stops.len() < 2 {
        if let Some(stop) = gradient.stops.first() {
            out.push_str(&paint(stop));
        }
        return;
    }
    out.push_str("gradient.linear(");
    for (i, stop) in drawn_stops(&gradient.stops).iter().enumerate() {
        if i > 0 {
            out.push_str(", ");
        }
        let _ = write!(
            out,
            "({}, {}%)",
            paint(stop),
            format_f64(stop.position * 100.0)
        );
    }
    if gradient.angle.abs() > 0.001 {
        let _ = write!(out, ", angle: {}deg", format_f64(gradient.angle));
    }
    // typst 0.14 ignored the Oklab default in PDF and blended every gradient in
    // sRGB; typst 0.15 honours it, moving a red-to-green midpoint from
    // (127,128,0) to (208,168,0). Office blends the stops of a gradient with three
    // or more colours in sRGB, and `drawn_stops` leaves only short spans of the others.
    out.push_str(", space: rgb");
    if spread == GradientSpread::Parent {
        out.push_str(", relative: \"parent\"");
    }
    out.push(')');
}

/// The stops for Typst, which wants them in order, the first at 0% and the last at 100%.
///
/// Before its first stop and behind its last one a gradient keeps their colours.
///
/// Two colours, one at each end, are the one case that Office does not blend evenly.
fn drawn_stops(stops: &[GradientStop]) -> Vec<GradientStop> {
    let mut stops: Vec<GradientStop> = stops.to_vec();
    stops.sort_by(|a, b| {
        a.position
            .partial_cmp(&b.position)
            .unwrap_or(std::cmp::Ordering::Equal)
    });
    // A single-colour fade only varies opacity. Typst already interpolates
    // that linearly, so sampling the RGB curve would add redundant stops.
    if let [first, last] = stops.as_slice()
        && first.color != last.color
        && first.position <= 0.0
        && last.position >= 1.0
    {
        return blend_of_two(first, last);
    }
    if let Some(first) = stops.first().filter(|stop| stop.position > 0.0).cloned() {
        stops.insert(
            0,
            GradientStop {
                position: 0.0,
                ..first
            },
        );
    }
    if let Some(last) = stops.last().filter(|stop| stop.position < 1.0).cloned() {
        stops.push(GradientStop {
            position: 1.0,
            ..last
        });
    }
    stops
}

/// Each RGB channel follows the measured curve from dark to light. Opacity
/// runs linearly in the direction of the gradient, even for two colours (#3069).
fn blend_of_two(from: &GradientStop, to: &GradientStop) -> Vec<GradientStop> {
    let last: usize = LIGHTER_SHARE.len() - 1;
    let channel = |from: u8, to: u8, step: usize| -> u8 {
        let (dark, light, share) = if to >= from {
            (from, to, LIGHTER_SHARE[step])
        } else {
            (to, from, LIGHTER_SHARE[last - step])
        };
        (f64::from(dark) + f64::from(light - dark) * share).round() as u8
    };
    (0..=last)
        .map(|step| {
            let position = step as f64 / last as f64;
            let opacity = match (from.opacity, to.opacity) {
                (None, None) => None,
                (a, b) => Some((1.0 - position) * a.unwrap_or(1.0) + position * b.unwrap_or(1.0)),
            };
            GradientStop {
                position,
                color: Color::new(
                    channel(from.color.r, to.color.r, step),
                    channel(from.color.g, to.color.g, step),
                    channel(from.color.b, to.color.b, step),
                ),
                opacity,
            }
        })
        .collect()
}

#[cfg(test)]
#[path = "typst_gen_gradient_tests.rs"]
mod tests;
