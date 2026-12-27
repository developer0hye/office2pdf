//! Sparklines, drawn as Excel for Mac 16.118 prints them.
//!
//! Excel paints a sparkline into a bitmap of one pixel per point of the cell
//! before it fits the sheet to the paper, over the fill of the cell. All
//! sizes below were read from the bitmaps of its exports.

use std::fmt::Write;
use std::io::Cursor;

use super::{GenCtx, descriptions, format_f64, format_geometry};
use crate::ir::{Color, SparklineEdge, SparklineInfo, SparklineKind};

/// The room around the plot. The right side counts from the edge of the cell,
/// the lower side from that of the bitmap.
const PLOT_LEFT: f64 = 2.0;
const PLOT_RIGHT: f64 = 3.0;
const PLOT_TOP: f64 = 4.0;
const PLOT_BOTTOM: f64 = 4.0;

/// Columns stand apart, a seventh of their slot free on either side, where a
/// slot is wider than this. Excel closes the gap somewhere between 6.67 and
/// 6.75 pixels.
const NARROWEST_SLOT_WITH_GAP: f64 = 6.7;

/// How much of the scale lies beyond the value nearest to zero where all
/// columns have one sign, so that its column still shows.
const COLUMN_FOOT: f64 = 0.01;

/// Half the diagonal of a marker, in pixels, up to each line weight in points.
const MARKER_SIZES: [(f64, f64); 5] = [(1.0, 3.0), (1.5, 4.0), (2.25, 6.0), (3.0, 7.0), (4.5, 8.0)];
const LARGEST_MARKER: f64 = 10.0;

/// A marker is cut this far from the right and the lower edge of the bitmap.
const MARKER_MARGIN: u32 = 2;

/// How much smaller than half the line its round ends are.
const ROUND_END_TRIM: f64 = 0.125;

/// Samples along each side of a pixel. Excel's shades are quarters.
const SAMPLES: u32 = 4;

/// The part of a cell that a sparkline is painted into, before scaling.
#[derive(Debug, Clone, Copy)]
pub(super) struct SparklineFrame {
    /// The size of the cell in points.
    pub(super) cell: (f64, f64),
    /// Where the content of the cell starts.
    pub(super) content_origin: (f64, f64),
    pub(super) scale: f64,
}

/// Place the bitmap of a sparkline in its cell, a point in from the left and
/// the upper edge and up to the other two.
pub(super) fn write_sparkline(
    out: &mut String,
    sparkline: &SparklineInfo,
    frame: SparklineFrame,
    ctx: &mut GenCtx,
) {
    let SparklineFrame {
        cell: (width, height),
        content_origin: (left, top),
        scale,
    } = frame;
    let Some(data) = Canvas::of(sparkline, width, height).and_then(Canvas::into_png) else {
        return;
    };
    let path: String = ctx.add_generated_png(data);
    let _ = write!(
        out,
        "#place(top + left, dx: {}pt, dy: {}pt, image(\"{path}\", width: {}pt, height: {}pt, fit: \"stretch\"{}))",
        format_geometry(scale - left),
        format_geometry(scale - top),
        format_f64((width - 1.0) * scale),
        format_f64((height - 1.0) * scale),
        descriptions::sparkline_argument(ctx),
    );
}

/// The largest even number of pixels that fits.
fn even_floor(points: f64) -> u32 {
    (points / 2.0 + 1e-6).max(0.0) as u32 * 2
}

/// Where the values stand in the bitmap.
struct Plot {
    left: f64,
    bottom: f64,
    /// The width of the slot that each value has.
    slot: f64,
    /// The values at the lower and at the upper edge.
    low: f64,
    high: f64,
}

impl Plot {
    fn of(sparkline: &SparklineInfo, cell_width: f64, height: u32) -> Option<Self> {
        let values = || sparkline.values.iter().flatten().copied();
        let lowest: f64 = values().reduce(f64::min)?;
        let highest: f64 = values().reduce(f64::max)?;
        let edge = |edge: SparklineEdge, own: f64| match edge {
            SparklineEdge::OwnValues => own,
            SparklineEdge::Group(value) | SparklineEdge::Stated(value) => value,
        };
        let is_stated = |edge: SparklineEdge| matches!(edge, SparklineEdge::Stated(_));
        let mut low: f64 = edge(sparkline.lower_edge, lowest);
        let mut high: f64 = edge(sparkline.upper_edge, highest);
        if low >= high {
            if is_stated(sparkline.lower_edge) || is_stated(sparkline.upper_edge) {
                // No value lies between the edges.
                return None;
            }
            // Equal values are measured from zero.
            (low, high) = (lowest.min(0.0), highest.max(0.0));
            if low == high {
                (low, high) = (-1.0, 1.0);
            }
        }
        if sparkline.kind == SparklineKind::Column {
            let foot: f64 = COLUMN_FOOT * (high - low);
            if low > 0.0 && !is_stated(sparkline.lower_edge) {
                low -= foot;
            } else if high < 0.0 && !is_stated(sparkline.upper_edge) {
                high += foot;
            }
        }
        let width: f64 = cell_width - PLOT_LEFT - PLOT_RIGHT;
        let bottom: f64 = f64::from(height) - PLOT_BOTTOM;
        (width > 0.0 && bottom > PLOT_TOP).then_some(Self {
            left: PLOT_LEFT,
            bottom,
            slot: width / sparkline.values.len() as f64,
            low,
            high,
        })
    }

    fn y(&self, value: f64) -> f64 {
        PLOT_TOP + (self.bottom - PLOT_TOP) * (self.high - value) / (self.high - self.low)
    }

    /// The row of a value, inside the plot.
    fn row(&self, value: f64) -> u32 {
        self.y(value).clamp(PLOT_TOP, self.bottom).round() as u32
    }

    fn middle(&self) -> u32 {
        ((PLOT_TOP + self.bottom) / 2.0).round() as u32
    }

    /// The first pixel of a slot and the one behind it.
    fn columns(&self, index: usize) -> (u32, u32) {
        let gap: f64 = if self.slot > NARROWEST_SLOT_WITH_GAP {
            self.slot / 7.0
        } else {
            0.0
        };
        let start: f64 = self.left + self.slot * index as f64;
        (
            (start + gap).round() as u32,
            (start + self.slot - gap).round() as u32,
        )
    }

    fn center(&self, index: usize) -> f64 {
        self.left + self.slot * (index as f64 + 0.5)
    }

    fn right(&self, sparkline: &SparklineInfo) -> u32 {
        (self.left + self.slot * sparkline.values.len() as f64).round() as u32
    }
}

/// A bitmap that starts out clear, so that the fill of the cell shows.
struct Canvas {
    image: image::RgbaImage,
    is_blank: bool,
}

impl Canvas {
    /// The bitmap of a sparkline in a cell of this size in points, or `None`
    /// where nothing shows.
    fn of(sparkline: &SparklineInfo, cell_width: f64, cell_height: f64) -> Option<Self> {
        let (width, height) = (even_floor(cell_width), even_floor(cell_height));
        let plot = Plot::of(sparkline, cell_width, height)?;
        let mut canvas = Self {
            image: image::RgbaImage::new(width, height),
            is_blank: true,
        };
        match sparkline.kind {
            SparklineKind::Line => {
                canvas.draw_axis(sparkline, &plot);
                canvas.draw_line(sparkline, &plot);
                canvas.draw_markers(sparkline, &plot);
            }
            SparklineKind::Column | SparklineKind::WinLoss => {
                canvas.draw_columns(sparkline, &plot);
                canvas.draw_axis(sparkline, &plot);
            }
        }
        (!canvas.is_blank).then_some(canvas)
    }

    fn into_png(self) -> Option<Vec<u8>> {
        let mut bytes = Cursor::new(Vec::new());
        image::DynamicImage::ImageRgba8(self.image)
            .write_to(&mut bytes, image::ImageFormat::Png)
            .ok()?;
        Some(bytes.into_inner())
    }

    /// Lay a colour over a pixel, in quarters of its area.
    fn blend(&mut self, (x, y): (u32, u32), color: Color, quarters: u32) {
        let Some(pixel) = self.image.get_pixel_mut_checked(x, y) else {
            return;
        };
        if quarters == 0 {
            return;
        }
        self.is_blank = false;
        let cover: f64 = f64::from(quarters.min(4)) / 4.0;
        let below: f64 = f64::from(pixel.0[3]) / 255.0 * (1.0 - cover);
        let alpha: f64 = cover + below;
        let ink = [color.r, color.g, color.b];
        for (channel, ink) in pixel.0.iter_mut().zip(ink) {
            let mixed: f64 = f64::from(ink) * cover + f64::from(*channel) * below;
            *channel = (mixed / alpha).round() as u8;
        }
        pixel.0[3] = (alpha * 255.0).round() as u8;
    }

    fn fill(&mut self, columns: (u32, u32), rows: (u32, u32), color: Color) {
        for y in rows.0..rows.1 {
            for x in columns.0..columns.1 {
                self.blend((x, y), color, 4);
            }
        }
    }

    /// The axis lies two pixels thick on zero, if the scale reaches it.
    fn draw_axis(&mut self, sparkline: &SparklineInfo, plot: &Plot) {
        let Some(color) = sparkline.axis_color else {
            return;
        };
        let row: u32 = match sparkline.kind {
            SparklineKind::WinLoss => plot.middle(),
            _ if plot.low <= 0.0 && plot.high >= 0.0 => plot.row(0.0),
            _ => return,
        };
        let columns: (u32, u32) = (plot.left as u32, plot.right(sparkline));
        self.fill(columns, (row - 1, row + 1), color);
    }

    fn draw_columns(&mut self, sparkline: &SparklineInfo, plot: &Plot) {
        for (index, value) in sparkline.values.iter().enumerate() {
            let Some(value) = value.filter(|value| *value != 0.0) else {
                continue;
            };
            let color: Color = sparkline.point_color(index).unwrap_or(sparkline.color);
            let is_above: bool = value > 0.0;
            let (base, end) = if sparkline.kind == SparklineKind::WinLoss {
                let end: f64 = if is_above { PLOT_TOP } else { plot.bottom };
                (plot.middle(), end as u32)
            } else {
                // Where the scale stops short of zero, columns stand on its
                // edge, and a value beyond that edge has none.
                let is_outside: bool = if is_above {
                    value <= plot.low || plot.high <= 0.0
                } else {
                    value >= plot.high || plot.low >= 0.0
                };
                if is_outside {
                    continue;
                }
                (plot.row(0.0), plot.row(value))
            };
            let rows: (u32, u32) = if is_above {
                (end.min(base - 1), base)
            } else {
                (base, end.max(base + 1))
            };
            self.fill(plot.columns(index), rows, color);
        }
    }

    fn draw_line(&mut self, sparkline: &SparklineInfo, plot: &Plot) {
        // Excel paints two pixels for each point of the weight.
        let thickness: f64 = (2.0 * sparkline.line_weight_pt).round().max(1.0);
        // Lines of an odd thickness run through the middle of the pixels, of
        // which there is one less than there are places between them.
        let is_odd: bool = thickness % 2.0 == 1.0;
        let align = |x: f64, y: f64| {
            if is_odd {
                let rows: f64 = plot.bottom - PLOT_TOP;
                let y: f64 = PLOT_TOP + (y - PLOT_TOP) * (rows - 1.0) / rows;
                (x.floor() + 0.5, y.round() + 0.5)
            } else {
                (x.round(), y.round())
            }
        };
        let point = |(index, value): (usize, &Option<f64>)| {
            value.map(|value| align(plot.center(index), plot.y(value)))
        };
        let mut points: Vec<Option<(f64, f64)>> =
            sparkline.values.iter().enumerate().map(point).collect();
        if sparkline.joins_gaps {
            points.retain(Option::is_some);
        }
        let mut coverage = Coverage::new(self.image.dimensions());
        for pair in points.windows(2) {
            if let [Some(start), Some(end)] = *pair {
                coverage.add_stroke(start, end, thickness / 2.0);
            }
        }
        let rows: (u32, u32) = (PLOT_TOP as u32, plot.bottom as u32);
        for (x, y, quarters) in coverage.quarters() {
            if (rows.0..rows.1).contains(&y) {
                self.blend((x, y), sparkline.color, quarters);
            }
        }
    }

    fn draw_markers(&mut self, sparkline: &SparklineInfo, plot: &Plot) {
        let radius: f64 = MARKER_SIZES
            .iter()
            .find(|(weight, _)| sparkline.line_weight_pt <= *weight)
            .map_or(LARGEST_MARKER, |(_, radius)| *radius);
        let (width, height) = self.image.dimensions();
        let in_scale = |value: &f64| (plot.low..=plot.high).contains(value);
        for (index, value) in sparkline.values.iter().enumerate() {
            let (Some(value), Some(color)) = (value.filter(in_scale), sparkline.point_color(index))
            else {
                continue;
            };
            let mut coverage = Coverage::new((width, height));
            coverage.add_diamond((plot.center(index).round(), plot.y(value).round()), radius);
            for (x, y, quarters) in coverage.quarters() {
                if x + MARKER_MARGIN < width && y + MARKER_MARGIN < height {
                    self.blend((x, y), color, quarters);
                }
            }
        }
    }
}

/// Which samples of each pixel a shape covers, as one bit each.
struct Coverage {
    width: u32,
    height: u32,
    samples: Vec<u16>,
}

impl Coverage {
    fn new((width, height): (u32, u32)) -> Self {
        Self {
            width,
            height,
            samples: vec![0; width as usize * height as usize],
        }
    }

    /// A line with round ends, which also join it to the next one.
    fn add_stroke(&mut self, start: (f64, f64), end: (f64, f64), radius: f64) {
        let (dx, dy) = (end.0 - start.0, end.1 - start.1);
        let squared_length: f64 = dx * dx + dy * dy;
        self.add(start, end, radius, |x, y| {
            let along: f64 = ((x - start.0) * dx + (y - start.1) * dy) / squared_length;
            let on_line: f64 = along.clamp(0.0, 1.0);
            let reach: f64 = if along == on_line {
                radius
            } else {
                radius - ROUND_END_TRIM
            };
            (x - start.0 - on_line * dx).hypot(y - start.1 - on_line * dy) <= reach
        });
    }

    fn add_diamond(&mut self, center: (f64, f64), radius: f64) {
        self.add(center, center, radius, |x, y| {
            (x - center.0).abs() + (y - center.1).abs() < radius
        });
    }

    /// Add what `contains` says of the samples within `margin` of the box
    /// between two corners.
    fn add(
        &mut self,
        a: (f64, f64),
        b: (f64, f64),
        margin: f64,
        contains: impl Fn(f64, f64) -> bool,
    ) {
        let span = |a: f64, b: f64, limit: u32| {
            let from: f64 = (a.min(b) - margin).floor().max(0.0);
            let to: f64 = (a.max(b) + margin).ceil().clamp(0.0, f64::from(limit));
            from as u32..to as u32
        };
        for y in span(a.1, b.1, self.height) {
            for x in span(a.0, b.0, self.width) {
                let samples: &mut u16 = &mut self.samples[(y * self.width + x) as usize];
                for sample in 0..SAMPLES * SAMPLES {
                    let at = |pixel: u32, step: u32| {
                        f64::from(pixel) + (f64::from(step) + 0.5) / f64::from(SAMPLES)
                    };
                    if contains(at(x, sample % SAMPLES), at(y, sample / SAMPLES)) {
                        *samples |= 1 << sample;
                    }
                }
            }
        }
    }

    /// The pixels that are touched, each with the quarters of it covered.
    fn quarters(&self) -> impl Iterator<Item = (u32, u32, u32)> + '_ {
        self.samples
            .iter()
            .enumerate()
            .filter(|(_, samples)| **samples != 0)
            .map(|(index, samples)| {
                let index: u32 = index as u32;
                let quarters: u32 = (samples.count_ones() + 2) / 4;
                (index % self.width, index / self.width, quarters)
            })
    }
}

#[cfg(test)]
#[path = "typst_gen_sparklines_tests.rs"]
mod tests;
