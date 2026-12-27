//! Data bars: how long a bar is, where it starts, and how it is painted.
//!
//! Excel states a data bar twice. The `<dataBar>` of the main part holds what
//! Excel 2007 could draw, and an `<x14:dataBar>` in the extension of the
//! worksheet, joined to it by an id, adds what came with Excel 2010: solid
//! fills, outlines, an axis with negative bars on its other side, and bounds
//! that take the zero in. The rules below are what Excel for Mac 16.118 prints
//! for both.

use quick_xml::events::BytesStart;
use umya_spreadsheet::structs::drawing::Theme;

use super::rules::{CondFmtRule, RawColor, is_true};
use crate::ir::{Color, DataBarAxis, DataBarInfo};
use crate::parser::xml_util::get_attr_str;

/// The fill of a bar whose rule names no colour that can be resolved.
const DEFAULT_COLOR: Color = Color {
    r: 0x63,
    g: 0x8E,
    b: 0xC6,
};

/// The lengths of the shortest and the longest bar where a rule states none,
/// in percent of the cell.
const DEFAULT_LENGTHS: (f64, f64) = (10.0, 90.0);

/// What an `<x14:dataBar>` states.
#[derive(Debug, Clone, Default)]
pub(super) struct BarStyle {
    has_border: bool,
    is_solid: bool,
    is_right_to_left: bool,
    /// `middle` or `none`; anything else puts the axis where the bounds do.
    axis_position: String,
    has_one_fill: bool,
    has_two_borders: bool,
    fill: Option<RawColor>,
    border: Option<RawColor>,
    negative_fill: Option<RawColor>,
    negative_border: Option<RawColor>,
    axis: Option<RawColor>,
}

impl BarStyle {
    pub(super) fn read(element: &BytesStart<'_>) -> Self {
        let flag = |name: &[u8]| get_attr_str(element, name).map(|value| is_true(&value));
        Self {
            has_border: flag(b"border") == Some(true),
            is_solid: flag(b"gradient") == Some(false),
            is_right_to_left: get_attr_str(element, b"direction").as_deref() == Some("rightToLeft"),
            axis_position: get_attr_str(element, b"axisPosition").unwrap_or_default(),
            has_one_fill: flag(b"negativeBarColorSameAsPositive") == Some(true),
            has_two_borders: flag(b"negativeBarBorderColorSameAsPositive") == Some(false),
            ..Self::default()
        }
    }

    /// Take one of the colours of the bar.
    pub(super) fn read_color(&mut self, element: &BytesStart<'_>) {
        let slot: &mut Option<RawColor> = match element.local_name().as_ref() {
            b"fillColor" => &mut self.fill,
            b"borderColor" => &mut self.border,
            b"negativeFillColor" => &mut self.negative_fill,
            b"negativeBorderColor" => &mut self.negative_border,
            b"axisColor" => &mut self.axis,
            _ => return,
        };
        *slot = Some(RawColor::read(element));
    }
}

/// Join the bars of the extension to the rules of the main part.
///
/// The main part goes on to state the bounds and the lengths. From the
/// extension Excel takes that a bound is an automatic one and, where the main
/// part states no lengths, that the bars use the whole cell; it passes over
/// any other lengths there. A bar whose id no rule of the main part names is a
/// rule of its own.
pub(super) fn join_extension_bars(
    rules: Vec<CondFmtRule>,
    extension: Vec<CondFmtRule>,
) -> Vec<CondFmtRule> {
    let (bars, others): (Vec<_>, Vec<_>) =
        extension.into_iter().partition(|rule| rule.bar.is_some());
    let mut joined: Vec<CondFmtRule> = rules;
    let mut separate: Vec<CondFmtRule> = others;
    for bar in bars {
        let Some(rule) = joined
            .iter_mut()
            .find(|rule| rule.kind == "dataBar" && !bar.id.is_empty() && rule.id == bar.id)
        else {
            separate.push(bar);
            continue;
        };
        for (bound, extension) in rule.thresholds.iter_mut().zip(&bar.thresholds) {
            if matches!(extension.kind.as_str(), "autoMin" | "autoMax") {
                bound.kind.clone_from(&extension.kind);
            }
        }
        let lengths = (bar.min_length, bar.max_length);
        if (rule.min_length, rule.max_length) == (None, None) && lengths == (Some(0), Some(100)) {
            (rule.min_length, rule.max_length) = lengths;
        }
        rule.bar = bar.bar;
    }
    joined.extend(separate);
    joined
}

/// Where the bars of a rule start.
#[derive(Clone, Copy, PartialEq)]
enum Origin {
    /// At the edge the direction starts from, whatever the sign.
    Start,
    /// At zero, with the bars of either sign on their own side. Both share one
    /// scale.
    Zero,
    /// At zero in the middle, where either side has half of the cell for the
    /// value farthest from zero.
    Middle,
    /// At the far end, because every value is negative.
    End,
}

/// A data bar rule with everything worked out that all its cells share.
pub(super) struct BarPainter {
    low: f64,
    high: f64,
    shortest: f64,
    longest: f64,
    /// `None` for a rule without a part in the extension.
    origin: Option<Origin>,
    /// Where the bars of [`Origin::Zero`], [`Origin::Middle`] and
    /// [`Origin::End`] stand, unless that is the edge of the cell.
    axis: Option<DataBarAxis>,
    is_right_to_left: bool,
    is_gradient: bool,
    /// The fill and the outline of positive and of negative bars.
    positive: (Color, Option<Color>),
    /// `None` for negative bars that have no colour of their own to show.
    negative: Option<(Color, Option<Color>)>,
}

impl BarPainter {
    /// `bounds` are the values of the two thresholds.
    pub(super) fn of(rule: &CondFmtRule, bounds: &[f64], theme: Option<&Theme>) -> Option<Self> {
        let &[first, second, ..] = bounds else {
            return None;
        };
        let lengths = (
            rule.min_length.map_or(DEFAULT_LENGTHS.0, f64::from),
            rule.max_length.map_or(DEFAULT_LENGTHS.1, f64::from),
        );
        let color = |color: &Option<RawColor>| color.as_ref()?.resolve(theme);
        let main_fill: Option<Color> = rule.colors.first().and_then(|color| color.resolve(theme));
        let Some(bar) = &rule.bar else {
            let fill: (Color, Option<Color>) = (main_fill.unwrap_or(DEFAULT_COLOR), None);
            return Some(Self {
                low: first,
                high: second,
                shortest: lengths.0,
                longest: lengths.1,
                origin: None,
                axis: None,
                is_right_to_left: false,
                is_gradient: true,
                positive: fill,
                negative: Some(fill),
            });
        };

        let (low, high) = (first.min(second), first.max(second));
        let fill: Color = main_fill.or(color(&bar.fill)).unwrap_or(DEFAULT_COLOR);
        let outline = |stated: &Option<RawColor>| {
            bar.has_border
                .then(|| color(stated).or(color(&bar.border)).unwrap_or(fill))
        };
        let (origin, zero): (Origin, f64) = match bar.axis_position.as_str() {
            "none" => (Origin::Start, 0.0),
            "middle" => (Origin::Middle, 0.5),
            _ if low == 0.0 && high == 0.0 => (Origin::Middle, 0.5),
            _ if low >= 0.0 => (Origin::Start, 0.0),
            _ if high < 0.0 => (Origin::End, 1.0),
            _ => (Origin::Zero, -low / (high - low)),
        };
        // The bars of both sides keep the room that the longest of all leaves
        // free, one half of it at each edge of the cell.
        let position_pct: f64 =
            (100.0 - lengths.1 + lengths.0) / 2.0 + (lengths.1 - lengths.0) * zero;
        let axis = DataBarAxis {
            position_pct,
            color: color(&bar.axis),
        };
        // Where the scale takes the zero in, the shortest length is shared out
        // between the two sides, even if one of them has no room.
        let is_shared: bool =
            origin == Origin::Middle || (bar.axis_position != "none" && low <= 0.0 && high >= 0.0);
        let shortest: f64 = if is_shared {
            lengths.0 / 2.0
        } else {
            lengths.0
        };
        Some(Self {
            low,
            high,
            shortest,
            longest: shortest + lengths.1 - lengths.0,
            origin: Some(origin),
            axis: (origin != Origin::Start && position_pct < 100.0).then_some(axis),
            is_right_to_left: bar.is_right_to_left,
            is_gradient: !bar.is_solid,
            positive: (fill, outline(&bar.border)),
            negative: if bar.has_one_fill {
                Some(fill)
            } else {
                color(&bar.negative_fill)
            }
            .map(|fill| {
                let stated: &Option<RawColor> = if bar.has_two_borders {
                    &bar.negative_border
                } else {
                    &bar.border
                };
                (fill, outline(stated))
            }),
        })
    }

    /// The bar of a cell with this value, or `None` for a cell without bar
    /// and axis.
    pub(super) fn paint(&self, value: f64) -> Option<DataBarInfo> {
        let Some(origin) = self.origin else {
            let share: f64 = if self.low == self.high {
                0.5
            } else {
                ((value - self.low) / (self.high - self.low)).clamp(0.0, 1.0)
            };
            return Some(DataBarInfo::new(
                self.positive.0,
                self.shortest + (self.longest - self.shortest) * share,
            ));
        };

        let within: f64 = value.clamp(self.low, self.high);
        let (length, whole): (f64, f64) = match origin {
            Origin::Start => (within - self.low, self.high - self.low),
            Origin::End => (self.high - within, self.high - self.low),
            Origin::Zero => (within.abs(), self.high - self.low),
            Origin::Middle => (within.abs(), 2.0 * self.high.max(-self.low)),
        };
        let share: f64 = match origin {
            _ if whole != 0.0 => length / whole,
            // Bounds that fall together leave nothing between them to share
            // out: the bar is full beyond them and half on them.
            Origin::Middle if value == 0.0 => 0.0,
            Origin::Middle => 0.5,
            _ if value == self.low => 0.5,
            _ if (value > self.low) == (origin == Origin::Start) => 1.0,
            _ => 0.0,
        };
        let fill_pct: f64 = self.shortest + (self.longest - self.shortest) * share;
        let (fill_pct, (color, border_color)) = match self.negative {
            Some(negative) if value < 0.0 => (fill_pct, negative),
            None if value < 0.0 => (0.0, self.positive),
            _ => (fill_pct, self.positive),
        };
        if fill_pct == 0.0 && self.axis.is_none() {
            return None;
        }
        Some(DataBarInfo {
            is_gradient: self.is_gradient,
            border_color,
            is_right_to_left: self.is_right_to_left,
            is_reversed: origin == Origin::End || (value < 0.0 && origin != Origin::Start),
            axis: self.axis.clone(),
            ..DataBarInfo::new(color, fill_pct)
        })
    }
}
