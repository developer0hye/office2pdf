//! What the conditional formats of a worksheet paint.
//!
//! The rules come from [`rules`], [`matching`] decides which cells one
//! matches, and this module turns the matches into one override per cell.

use std::collections::{HashMap, HashSet};

use umya_spreadsheet::structs::drawing::Theme;

use crate::ir::{
    BorderSide, CellBorder, Color, DataBarInfo, IconShading, LineCap, LineJoin, TextStyle,
};
use crate::parser::xlsx::xlsx_style::{
    blend_color, border_style_to_line_style, border_style_to_width, pattern_ink_coverage,
};
use crate::parser::xlsx::{CellPos, CellRange};
use crate::parser::xlsx_formula::{self, EvalContext, Value};

#[path = "cond_fmt_match.rs"]
mod matching;
#[path = "cond_fmt_rules.rs"]
mod rules;

use matching::{SheetCells, Test};
use rules::{CondFmtRule, DifferentialFormat, PatternFill, RawColor, Threshold};
pub(crate) use rules::{SheetCondFmts, read_cond_fmts};

/// What the conditional formats give one cell. `None` leaves the cell's own.
#[derive(Clone, Default)]
pub(crate) struct CondFmtOverride {
    /// The fill, or `Some(None)` for a rule that takes the cell's away.
    pub background: Option<Option<Color>>,
    pub font_color: Option<Color>,
    pub bold: Option<bool>,
    pub italic: Option<bool>,
    pub underline: Option<bool>,
    pub strikethrough: Option<bool>,
    pub font_name: Option<String>,
    pub font_size: Option<f64>,
    pub number_format: Option<String>,
    pub border: StatedBorder,
    pub data_bar: Option<DataBarInfo>,
    pub icon_text: Option<String>,
    pub icon_color: Option<Color>,
    pub icon_shading: Option<IconShading>,
}

/// The sides of a border that a rule states, `Some(None)` being one without a
/// line.
#[derive(Clone, Default)]
pub(crate) struct StatedBorder {
    pub top: Option<Option<BorderSide>>,
    pub bottom: Option<Option<BorderSide>>,
    pub left: Option<Option<BorderSide>>,
    pub right: Option<Option<BorderSide>>,
}

impl StatedBorder {
    fn fill_in(&mut self, later: Self) {
        self.top = self.top.take().or(later.top);
        self.bottom = self.bottom.take().or(later.bottom);
        self.left = self.left.take().or(later.left);
        self.right = self.right.take().or(later.right);
    }
}

impl CondFmtOverride {
    /// Take every property that no earlier rule has stated from a rule that
    /// comes after them.
    fn fill_in(&mut self, later: Self) {
        self.background = self.background.or(later.background);
        self.font_color = self.font_color.or(later.font_color);
        self.bold = self.bold.or(later.bold);
        self.italic = self.italic.or(later.italic);
        self.underline = self.underline.or(later.underline);
        self.strikethrough = self.strikethrough.or(later.strikethrough);
        self.font_name = self.font_name.take().or(later.font_name);
        self.font_size = self.font_size.or(later.font_size);
        self.number_format = self.number_format.take().or(later.number_format);
        self.border.fill_in(later.border);
        self.data_bar = self.data_bar.take().or(later.data_bar);
        // The three parts of an icon come from one rule.
        if self.icon_text.is_none() {
            self.icon_text = later.icon_text;
            self.icon_color = later.icon_color;
            self.icon_shading = later.icon_shading;
        }
    }

    /// Whether this shows in a cell without a value.
    pub(crate) fn shows_in_a_blank_cell(&self) -> bool {
        let StatedBorder {
            top,
            bottom,
            left,
            right,
        } = &self.border;
        self.background.flatten().is_some()
            || self.data_bar.is_some()
            || self.icon_text.is_some()
            || [top, bottom, left, right]
                .into_iter()
                .any(|side| matches!(side, Some(Some(_))))
    }

    /// Lay the font of the rules over the one of the cell.
    pub(crate) fn restyle_text(&self, style: &mut TextStyle) {
        style.color = self.font_color.or(style.color);
        style.bold = self.bold.or(style.bold);
        style.italic = self.italic.or(style.italic);
        style.underline = self.underline.or(style.underline);
        style.strikethrough = self.strikethrough.or(style.strikethrough);
        style.font_size = self.font_size.or(style.font_size);
        if self.font_name.is_some() {
            style.font_family.clone_from(&self.font_name);
        }
    }
}

/// The cell as the rules' number format shows it, or `None` when they state
/// none. Everything that reads the format of a cell reads it from the result:
/// the text, the ink a section names, and the width a number needs.
pub(crate) fn with_number_format(
    cell: &umya_spreadsheet::Cell,
    rules: &CondFmtOverride,
) -> Option<umya_spreadsheet::Cell> {
    let code: &String = rules.number_format.as_ref()?;
    let mut cell = cell.clone();
    cell.get_style_mut()
        .get_number_format_mut()
        .set_format_code(code);
    Some(cell)
}

/// Lay the sides that rules state over the border of a cell, or of a merged
/// range when `cells` is one. Excel writes the border of a range onto its
/// members, so each side is that of the first member along its edge that has
/// a rule for it.
pub(crate) fn border_with_rules(
    own: Option<CellBorder>,
    overrides: &HashMap<CellPos, CondFmtOverride>,
    cells: CellRange,
) -> Option<CellBorder> {
    if overrides.is_empty() {
        return own;
    }
    let columns = || cells.start_col..=cells.end_col;
    let rows = || cells.start_row..=cells.end_row;
    let top = columns().map(|col| (col, cells.start_row));
    let bottom = columns().map(|col| (col, cells.end_row));
    let left = rows().map(|row| (cells.start_col, row));
    let right = rows().map(|row| (cells.end_col, row));
    let own: CellBorder = own.unwrap_or_default();
    let border = CellBorder {
        top: stated_side(overrides, top, |border| &border.top).unwrap_or(own.top),
        bottom: stated_side(overrides, bottom, |border| &border.bottom).unwrap_or(own.bottom),
        left: stated_side(overrides, left, |border| &border.left).unwrap_or(own.left),
        right: stated_side(overrides, right, |border| &border.right).unwrap_or(own.right),
    };
    let has_line: bool = [&border.top, &border.bottom, &border.left, &border.right]
        .into_iter()
        .any(Option::is_some);
    has_line.then_some(border)
}

/// What rules state for one side of the cells along an edge.
fn stated_side(
    overrides: &HashMap<CellPos, CondFmtOverride>,
    mut edge: impl Iterator<Item = CellPos>,
    side: fn(&StatedBorder) -> &Option<Option<BorderSide>>,
) -> Option<Option<BorderSide>> {
    edge.find_map(|cell| side(&overrides.get(&cell)?.border).clone())
}

/// Take away the neighbours' lines along every side that a rule states.
///
/// Two cells share the line between them, and either may carry it. Excel
/// prints the side of the rule alone, so the neighbour must not print its own
/// beside it or keep one that the rule erases. Where rules state both, the
/// line of the cell on the right or below is the one that shows.
fn claim_shared_sides(overrides: &mut HashMap<CellPos, CondFmtOverride>, printed: CellRange) {
    type Side = fn(&mut StatedBorder) -> &mut Option<Option<BorderSide>>;
    // The neighbour, its side, and the line that shows there in any case.
    let mut claimed: Vec<(CellPos, Side, Option<BorderSide>)> = Vec::new();
    for (&(col, row), paint) in overrides.iter() {
        let border: &StatedBorder = &paint.border;
        if let Some(line) = &border.top
            && row > printed.start_row
        {
            claimed.push(((col, row - 1), |border| &mut border.bottom, line.clone()));
        }
        if let Some(line) = &border.left
            && col > printed.start_col
        {
            claimed.push(((col - 1, row), |border| &mut border.right, line.clone()));
        }
        if border.bottom.is_some() && row < printed.end_row {
            claimed.push(((col, row + 1), |border| &mut border.top, None));
        }
        if border.right.is_some() && col < printed.end_col {
            claimed.push(((col + 1, row), |border| &mut border.left, None));
        }
    }
    for (cell, side, line) in claimed {
        let stated = side(&mut overrides.entry(cell).or_default().border);
        // The same line on both cells stays on both, for a page may end
        // between them.
        if stated.is_none() || (line.is_some() && *stated != Some(line)) {
            *stated = Some(None);
        }
    }
}

/// Work out what the rules of a sheet give each printed cell.
///
/// Every rule of the sheet takes part in one order, whichever block it stands
/// in: Excel reads a rule after all those with a lower `priority`, and a cell
/// keeps the first statement of each property — the fill of one rule and the
/// font of the next (issue #852). A match of a rule with `stopIfTrue` ends the
/// walk for the cell.
///
/// Rules never widen what is printed. They may cover whole columns, and Excel
/// prints the same pages with them as without.
pub(crate) fn build_cond_fmt_overrides(
    sheet: &umya_spreadsheet::Worksheet,
    cond_fmts: Option<&SheetCondFmts<'_>>,
    defined_names: &HashMap<String, String>,
    theme: Option<&Theme>,
    printed: CellRange,
) -> HashMap<CellPos, CondFmtOverride> {
    let mut overrides: HashMap<CellPos, CondFmtOverride> = HashMap::new();
    let Some(cond_fmts) = cond_fmts else {
        return overrides;
    };
    let cells = SheetCells::new(cond_fmts.book, sheet);
    let mut stopped: HashSet<CellPos> = HashSet::new();

    for rule in &cond_fmts.rules {
        // The formulas are written for the top-left corner of all ranges
        // together, which need not be a cell of any of them.
        let corner = rule.ranges.iter().map(|range| range.start_col).min();
        let Some(base) = corner.zip(rule.ranges.iter().map(|range| range.start_row).min()) else {
            continue;
        };
        let context = |cell: CellPos| EvalContext {
            cell,
            base,
            names: defined_names,
            cells: &cells,
        };
        let Some(painter) = Painter::of(rule, &cells, &context(base), theme) else {
            tracing::debug!(
                sheet = sheet.get_name(),
                kind = rule.kind,
                priority = rule.priority,
                "conditional format paints nothing"
            );
            continue;
        };
        for range in &rule.ranges {
            for row in range.start_row.max(printed.start_row)..=range.end_row.min(printed.end_row) {
                for col in
                    range.start_col.max(printed.start_col)..=range.end_col.min(printed.end_col)
                {
                    let cell: CellPos = (col, row);
                    if stopped.contains(&cell) {
                        continue;
                    }
                    let value: Value = cells.value_at(col, row);
                    let Some(paint) = painter.paint(&value, &context(cell)) else {
                        continue;
                    };
                    overrides.entry(cell).or_default().fill_in(paint);
                    if rule.stop_if_true {
                        stopped.insert(cell);
                    }
                }
            }
        }
    }
    claim_shared_sides(&mut overrides, printed);

    overrides
}

/// A rule with everything worked out that does not depend on the single cell.
enum Painter<'r> {
    /// One format for every cell the test matches.
    Format {
        test: Test<'r>,
        format: Box<CondFmtOverride>,
    },
    /// A colour for every number, between those of the anchors around it.
    ColorScale {
        anchors: Vec<f64>,
        colors: Vec<Color>,
    },
    DataBar {
        color: Color,
        /// The values at the shortest and at the longest bar.
        axis: (f64, f64),
        /// The lengths of those two bars, in percent of the cell.
        lengths: (f64, f64),
    },
    IconSet {
        thresholds: Vec<f64>,
        icons: Vec<IconBand>,
    },
}

impl<'r> Painter<'r> {
    fn of(
        rule: &'r CondFmtRule,
        cells: &SheetCells<'_>,
        ctx: &EvalContext<'_>,
        theme: Option<&Theme>,
    ) -> Option<Self> {
        if !matches!(rule.kind.as_str(), "colorScale" | "dataBar" | "iconSet") {
            return Some(Self::Format {
                test: Test::of(rule, cells)?,
                format: Box::new(resolve_format(&rule.format, theme)),
            });
        }

        let mut numbers: Vec<f64> = cells.values_of_rule(rule)?.numbers();
        numbers.sort_by(f64::total_cmp);
        let thresholds: Vec<f64> = rule
            .thresholds
            .iter()
            .map(|threshold| resolve_threshold(threshold, &numbers, ctx))
            .collect::<Option<_>>()?;
        match rule.kind.as_str() {
            "colorScale" => {
                let colors: Vec<Color> = rule
                    .colors
                    .iter()
                    .map(|color| color.resolve(theme))
                    .collect::<Option<_>>()?;
                // The anchors count in ascending order, however the rule
                // states them, while the colours keep the order of the rule.
                let mut anchors: Vec<f64> = thresholds;
                anchors.sort_by(f64::total_cmp);
                (anchors.len() >= 2 && anchors.len() == colors.len())
                    .then_some(Self::ColorScale { anchors, colors })
            }
            "dataBar" => Some(Self::DataBar {
                color: rule
                    .colors
                    .first()
                    .and_then(|color| color.resolve(theme))
                    .unwrap_or(Color::new(0x63, 0x8E, 0xC6)),
                axis: (*thresholds.first()?, *thresholds.get(1)?),
                // The shortest bar still shows, and the longest leaves room.
                lengths: (
                    f64::from(rule.min_length.unwrap_or(10)),
                    f64::from(rule.max_length.unwrap_or(90)),
                ),
            }),
            _ => Some(Self::IconSet {
                icons: icon_set_glyphs(&rule.icon_set, thresholds.len()),
                thresholds,
            }),
        }
    }

    /// What the rule gives a cell with this value, or `None` when it does not
    /// match. A scale, a bar and an icon are for numbers only.
    fn paint(&self, value: &Value, ctx: &EvalContext<'_>) -> Option<CondFmtOverride> {
        if let Self::Format { test, format } = self {
            return test.matches(value, ctx).then(|| format.as_ref().clone());
        }
        let Value::Number(number) = *value else {
            return None;
        };
        match self {
            Self::Format { .. } => None,
            Self::ColorScale { anchors, colors } => Some(CondFmtOverride {
                background: Some(Some(color_on_scale(number, anchors, colors))),
                ..CondFmtOverride::default()
            }),
            Self::DataBar {
                color,
                axis: (low, high),
                lengths: (shortest, longest),
            } => {
                let fraction: f64 = if (high - low).abs() < f64::EPSILON {
                    0.5
                } else {
                    ((number - low) / (high - low)).clamp(0.0, 1.0)
                };
                Some(CondFmtOverride {
                    data_bar: Some(DataBarInfo {
                        color: *color,
                        fill_pct: shortest + (longest - shortest) * fraction,
                    }),
                    ..CondFmtOverride::default()
                })
            }
            Self::IconSet { thresholds, icons } => {
                let band: usize = evaluate_icon_index(number, thresholds, icons.len());
                let (glyph, color, shading) = icons.get(band)?;
                Some(CondFmtOverride {
                    icon_text: Some((*glyph).to_string()),
                    icon_color: *color,
                    icon_shading: *shading,
                    ..CondFmtOverride::default()
                })
            }
        }
    }
}

/// The value a `<cfvo>` stands for among the sorted `numbers` of its range,
/// or `None` when it cannot be worked out.
///
/// `num` is a value itself, `percent` a share of the way from the smallest
/// number to the largest, and `percentile` a rank among them (issues #406,
/// #653). Each may be stated as a formula that reads other cells.
fn resolve_threshold(threshold: &Threshold, numbers: &[f64], ctx: &EvalContext<'_>) -> Option<f64> {
    let (smallest, largest): (f64, f64) = (*numbers.first()?, *numbers.last()?);
    let stated = || match xlsx_formula::evaluate(&threshold.value, ctx)? {
        Value::Number(number) => Some(number),
        _ => None,
    };
    match threshold.kind.as_str() {
        "min" => Some(smallest),
        "max" => Some(largest),
        "num" | "formula" => stated(),
        "percent" => Some(smallest + (largest - smallest) * stated()? / 100.0),
        "percentile" => Some(percentile(numbers, stated()?)),
        _ => None,
    }
}

/// The colour of `value` on a scale whose colours sit on ascending `anchors`.
///
/// Where anchors fall together, a value on them takes the last colour if the
/// last anchor is one of them, and else the first colour. A range of equal
/// numbers prints in the last colour that way.
fn color_on_scale(value: f64, anchors: &[f64], colors: &[Color]) -> Color {
    let last: usize = anchors.len() - 1;
    if value >= anchors[last] {
        return colors[last];
    }
    if value <= anchors[0] {
        return colors[0];
    }
    let end: usize = anchors
        .iter()
        .position(|anchor| value < *anchor)
        .unwrap_or(last);
    interpolate_color(
        colors[end - 1],
        colors[end],
        (value - anchors[end - 1]) / (anchors[end] - anchors[end - 1]),
    )
}

/// Interpolate between two colors based on a ratio (0.0 = color_a, 1.0 = color_b).
fn interpolate_color(color_a: Color, color_b: Color, ratio: f64) -> Color {
    let ratio = ratio.clamp(0.0, 1.0);
    let r = (color_a.r as f64 + (color_b.r as f64 - color_a.r as f64) * ratio).round() as u8;
    let g = (color_a.g as f64 + (color_b.g as f64 - color_a.g as f64) * ratio).round() as u8;
    let b = (color_a.b as f64 + (color_b.b as f64 - color_a.b as f64) * ratio).round() as u8;
    Color::new(r, g, b)
}

fn resolve_format(format: &DifferentialFormat, theme: Option<&Theme>) -> CondFmtOverride {
    let ink = |color: &RawColor| {
        color
            .is_automatic
            .then(Color::black)
            .or_else(|| color.resolve(theme))
    };
    let mut border = StatedBorder::default();
    for (name, side) in &format.sides {
        let stated: &mut Option<Option<BorderSide>> = match name.as_slice() {
            b"top" => &mut border.top,
            b"bottom" => &mut border.bottom,
            b"left" => &mut border.left,
            b"right" => &mut border.right,
            // The lines between the cells of a range do not print.
            _ => continue,
        };
        *stated = Some(side.style.as_deref().and_then(|style| {
            Some(BorderSide {
                width: border_style_to_width(style)?,
                color: side.color.as_ref().and_then(ink).unwrap_or(Color::black()),
                style: border_style_to_line_style(style),
                join: LineJoin::Round,
                cap: LineCap::Flat,
            })
        }));
    }
    CondFmtOverride {
        background: format
            .fill
            .as_ref()
            .and_then(|fill| dxf_fill_color(fill, theme)),
        font_color: format.font_color.as_ref().and_then(ink),
        bold: format.bold,
        italic: format.italic,
        underline: format.underline,
        strikethrough: format.strikethrough,
        font_name: format.font_name.clone(),
        font_size: format.font_size,
        number_format: format.number_format.clone(),
        border,
        ..CondFmtOverride::default()
    }
}

/// What a differential format's `<fill>` paints: a colour, or `Some(None)`
/// for a fill that takes the cell's own away.
///
/// A dxf inverts the cell convention: its *solid* fill states the colour in
/// `bgColor`, which is why the cond-format path reads the background where
/// `extract_cell_background` reads the foreground. A solid fill with a
/// `fgColor` alone changes nothing. A hatch keeps the cell meaning —
/// `fgColor` is the ink over a `bgColor` ground — so the two composite the
/// same way (issue #926).
fn dxf_fill_color(fill: &PatternFill, theme: Option<&Theme>) -> Option<Option<Color>> {
    let background: Option<Color> = fill
        .background
        .as_ref()
        .and_then(|color| color.resolve(theme));
    // A dxf that states no `patternType` at all is a solid fill of its
    // `bgColor` — Excel writes a conditional format's plain fill that way.
    let coverage: f64 = match fill.pattern.as_deref() {
        Some("none") => return Some(None),
        None | Some("solid") => 1.0,
        Some(pattern) => pattern
            .parse()
            .map_or(1.0, |pattern| pattern_ink_coverage(&pattern)),
    };
    if coverage >= 1.0 {
        let is_erased: bool = fill
            .background
            .as_ref()
            .is_some_and(|color| color.is_automatic);
        return if is_erased {
            Some(None)
        } else {
            background.map(Some)
        };
    }
    let foreground: Option<Color> = fill
        .foreground
        .as_ref()
        .and_then(|color| color.resolve(theme));
    match (foreground, background) {
        // `bgColor auto="1"` resolves to nothing and means the sheet's own
        // white, which is what a hatch over an unfilled cell sits on.
        (Some(ink), ground) => Some(Some(blend_color(
            ground.unwrap_or(Color::white()),
            ink,
            coverage,
        ))),
        (None, ground) => ground.map(Some),
    }
}

/// Excel's icon band colors (sampled from Excel's own PDF output).
const ICON_RED: Color = Color {
    r: 214,
    g: 85,
    b: 50,
};
const ICON_YELLOW: Color = Color {
    r: 234,
    g: 191,
    b: 87,
};
/// Sampled from Excel's own export of the audited workbook: the traffic-light
/// green reads `#62C17A`, not the desaturated teal recorded before (#536).
const ICON_GREEN: Color = Color {
    r: 98,
    g: 193,
    b: 122,
};
/// The arrow sets' own fills, which are not the traffic lights'.
///
/// Excel draws each arrow as a sprite filled with a ramp under a dark outline,
/// so one flat colour can only stand in for that ramp. Measured from the Excel
/// export of `10_kpi_tracker_en`: extract the sprites, drop the near-white
/// background, then keep only ink pixels whose four neighbours are also ink —
/// that peels the outline ring, which a plain dominant-colour sample returns
/// instead of the fill. The mean of what remains is the colour whose flat area
/// matches the gradient's (issue #651).
///
/// | band | interior mean |
/// | --- | --- |
/// | down | `#E77979` |
/// | right | `#F9D06A` |
/// | up | `#59B06D` |
///
/// Since #1134 the `3Arrows` bands carry the ramp itself in the shading below,
/// and these stay beside it as the stand-in the renderer falls back to for a
/// glyph it cannot draw as a ramped shape. Scoped to `3Arrows`, the only set
/// measured. `4Arrows` and `5Arrows` keep the shared palette until there is an
/// export to measure them on.
const ARROW_ICON_RED: Color = Color {
    r: 231,
    g: 121,
    b: 121,
};
const ARROW_ICON_YELLOW: Color = Color {
    r: 249,
    g: 208,
    b: 106,
};
const ARROW_ICON_GREEN: Color = Color {
    r: 89,
    g: 176,
    b: 109,
};

/// The same three sprites read as what they are — a ramp under an outline —
/// rather than averaged into one colour.
///
/// Every interior pixel of a sprite is a function of `x + y`: the up arrow's
/// `#75C68B` recurs at (4,3) and (3,4), its `#70C487` at (5,3) and (4,4), and
/// so on down all three bitmaps. The ramp therefore runs along the box's
/// diagonal, and since the sprite's pixel is square to within 0.03% that
/// diagonal is 45 degrees. A least-squares fit per channel over the interior
/// pixels — those whose four neighbours are ink and none of them the outline,
/// so no antialiased rim pixel drags it dark — holds to under 0.75 of a level
/// on every band, which is what makes two stops the whole model.
///
/// The stops below are that fit evaluated at the ends of our own icon box.
/// A sprite pixel's centre sits at `t = (x + y + 1) / 23` along the box
/// diagonal, so `t = 0` is `x + y = -1` and `t = 1` is `x + y = 22`; the ink
/// itself only spans `x + y` of 5 to 16, well inside the fitted range, so the
/// ends are a parameterisation and not a claim about unpainted corners.
///
/// | band | outline | interior at the ends |
/// | --- | --- | --- |
/// | down | `#90271B` | `#FCD1D2` → `#F0393C` |
/// | right | `#D87103` | `#FEFCF3` → `#FEC500` |
/// | up | `#255E1B` | `#9FD8AE` → `#28A54A` |
///
/// The outline is flat across each sprite and is nothing like a darkening of
/// the interior: `darken(30%)` of the amber band gave `#AE924A`, an olive,
/// where Excel draws `#D87103` (issue #1134). Scoped to `3Arrows` with the
/// fills above, for the same reason they are.
const ARROW_ICON_RED_SHADING: IconShading = IconShading {
    fill_start: Color {
        r: 252,
        g: 209,
        b: 210,
    },
    fill_end: Color {
        r: 240,
        g: 57,
        b: 60,
    },
    outline: Color {
        r: 144,
        g: 39,
        b: 27,
    },
};
const ARROW_ICON_YELLOW_SHADING: IconShading = IconShading {
    fill_start: Color {
        r: 254,
        g: 252,
        b: 243,
    },
    fill_end: Color {
        r: 254,
        g: 197,
        b: 0,
    },
    outline: Color {
        r: 216,
        g: 113,
        b: 3,
    },
};
const ARROW_ICON_GREEN_SHADING: IconShading = IconShading {
    fill_start: Color {
        r: 159,
        g: 216,
        b: 174,
    },
    fill_end: Color {
        r: 40,
        g: 165,
        b: 74,
    },
    outline: Color {
        r: 37,
        g: 94,
        b: 27,
    },
};

const ICON_GRAY: Color = Color {
    r: 128,
    g: 128,
    b: 128,
};
const ICON_BLACK: Color = Color { r: 0, g: 0, b: 0 };

// The arrow and circle bands are recorded as these shared codepoints so the
// renderer can recognize them and draw Excel's own shapes — filled arrows
// (issue #377), filled discs (issue #536) — instead of a character. The sets
// that stay characters, flags and symbols and stars, use solid glyphs that
// keep text presentation and take the icon fill color, which the heavy "black
// arrow" codepoints do not: those resolve to color emoji.
use crate::ir::{
    ICON_ARROW_DOWN as ARROW_DOWN, ICON_ARROW_DOWN_RIGHT as ARROW_DOWN_RIGHT,
    ICON_ARROW_RIGHT as ARROW_RIGHT, ICON_ARROW_UP as ARROW_UP,
    ICON_ARROW_UP_RIGHT as ARROW_UP_RIGHT, ICON_CIRCLE as CIRCLE,
};

/// One band of an icon set: the glyph the parser records, the flat colour it
/// carries, and Excel's sprite paint for the bands read off a native export.
type IconBand = (&'static str, Option<Color>, Option<IconShading>);

/// A band the renderer fills with one flat colour.
fn flat_band(glyph: &'static str, color: Color) -> IconBand {
    (glyph, Some(color), None)
}

/// A band whose sprite was measured. The flat colour stays beside the shading
/// as the stand-in any path that cannot ramp falls back to.
fn shaded_band(glyph: &'static str, color: Color, shading: IconShading) -> IconBand {
    (glyph, Some(color), Some(shading))
}

/// A band of an unknown set type, which carries no colour of its own.
fn uncolored_band(glyph: &'static str) -> IconBand {
    (glyph, None, None)
}

/// Map an OOXML iconSet type to per-band [`IconBand`]s, low band first.
/// An absent attribute means the spec default 3TrafficLights1. Unknown set
/// types fall back to colored arrows of the requested band count.
fn icon_set_glyphs(set_type: &str, band_count: usize) -> Vec<IconBand> {
    let effective_type: &str = if set_type.is_empty() {
        "3TrafficLights1"
    } else {
        set_type
    };
    match effective_type {
        "3TrafficLights1" | "3TrafficLights2" | "3Signs" => vec![
            flat_band(CIRCLE, ICON_RED),
            flat_band(CIRCLE, ICON_YELLOW),
            flat_band(CIRCLE, ICON_GREEN),
        ],
        "4TrafficLights" => vec![
            flat_band(CIRCLE, ICON_BLACK),
            flat_band(CIRCLE, ICON_RED),
            flat_band(CIRCLE, ICON_YELLOW),
            flat_band(CIRCLE, ICON_GREEN),
        ],
        "3Symbols" | "3Symbols2" => vec![
            flat_band("✗", ICON_RED),
            flat_band("!", ICON_YELLOW),
            flat_band("✓", ICON_GREEN),
        ],
        "3Flags" => vec![
            flat_band("⚑", ICON_RED),
            flat_band("⚑", ICON_YELLOW),
            flat_band("⚑", ICON_GREEN),
        ],
        "3Arrows" => vec![
            shaded_band(ARROW_DOWN, ARROW_ICON_RED, ARROW_ICON_RED_SHADING),
            shaded_band(ARROW_RIGHT, ARROW_ICON_YELLOW, ARROW_ICON_YELLOW_SHADING),
            shaded_band(ARROW_UP, ARROW_ICON_GREEN, ARROW_ICON_GREEN_SHADING),
        ],
        "3ArrowsGray" => vec![
            flat_band(ARROW_DOWN, ICON_GRAY),
            flat_band(ARROW_RIGHT, ICON_GRAY),
            flat_band(ARROW_UP, ICON_GRAY),
        ],
        "4Arrows" => vec![
            flat_band(ARROW_DOWN, ICON_RED),
            flat_band(ARROW_DOWN_RIGHT, ICON_YELLOW),
            flat_band(ARROW_UP_RIGHT, ICON_YELLOW),
            flat_band(ARROW_UP, ICON_GREEN),
        ],
        "4ArrowsGray" => vec![
            flat_band(ARROW_DOWN, ICON_GRAY),
            flat_band(ARROW_DOWN_RIGHT, ICON_GRAY),
            flat_band(ARROW_UP_RIGHT, ICON_GRAY),
            flat_band(ARROW_UP, ICON_GRAY),
        ],
        "5Arrows" => vec![
            flat_band(ARROW_DOWN, ICON_RED),
            flat_band(ARROW_DOWN_RIGHT, ICON_YELLOW),
            flat_band(ARROW_RIGHT, ICON_YELLOW),
            flat_band(ARROW_UP_RIGHT, ICON_YELLOW),
            flat_band(ARROW_UP, ICON_GREEN),
        ],
        "5ArrowsGray" => vec![
            flat_band(ARROW_DOWN, ICON_GRAY),
            flat_band(ARROW_DOWN_RIGHT, ICON_GRAY),
            flat_band(ARROW_RIGHT, ICON_GRAY),
            flat_band(ARROW_UP_RIGHT, ICON_GRAY),
            flat_band(ARROW_UP, ICON_GRAY),
        ],
        _ => {
            if band_count >= 5 {
                vec![
                    uncolored_band(ARROW_DOWN),
                    uncolored_band(ARROW_DOWN_RIGHT),
                    uncolored_band(ARROW_RIGHT),
                    uncolored_band(ARROW_UP_RIGHT),
                    uncolored_band(ARROW_UP),
                ]
            } else {
                vec![
                    uncolored_band(ARROW_DOWN),
                    uncolored_band(ARROW_RIGHT),
                    uncolored_band(ARROW_UP),
                ]
            }
        }
    }
}

/// The `pct`-th percentile (0-100) of `values` using linear interpolation
/// between closest ranks — Excel's `PERCENTILE.INC` convention.
fn percentile(values: &[f64], pct: f64) -> f64 {
    let mut sorted: Vec<f64> = values.to_vec();
    sorted.sort_by(f64::total_cmp);
    if sorted.is_empty() {
        return 0.0;
    }
    if sorted.len() == 1 {
        return sorted[0];
    }
    let rank: f64 = (pct / 100.0) * (sorted.len() as f64 - 1.0);
    let lower: usize = rank.floor() as usize;
    let upper: usize = rank.ceil() as usize;
    let weight: f64 = rank - lower as f64;
    sorted[lower] * (1.0 - weight) + sorted[upper] * weight
}

fn evaluate_icon_index(val: f64, thresholds: &[f64], num_icons: usize) -> usize {
    if num_icons == 0 {
        return 0;
    }
    // Iterate thresholds from highest to lowest
    for i in (1..thresholds.len()).rev() {
        if val >= thresholds[i] {
            return (i).min(num_icons - 1);
        }
    }
    0
}

#[cfg(test)]
#[path = "cond_fmt_tests.rs"]
mod tests;
