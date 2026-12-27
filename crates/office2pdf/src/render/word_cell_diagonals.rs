//! The diagonal rules of Word table cells, painted between the corners that only the
//! finished layout knows.
//!
//! Typst fills a rectangle for each part of a cell: one, whatever the height of its row and
//! the cells it covers, and one more on every page on which its row goes on. Codegen gives a
//! cell with diagonals a private fill of its own and describes the cell in a `metadata`
//! element. Here the fill becomes that of the document again, and the diagonals go over the
//! text of the cell, where Word draws them (issue #2167).
//!
//! `typst-pdf` writes the fill of a cell into the tags of the table as well, so the private
//! one has the colour of the cell, or white, and only its alpha tells the cells apart.

use std::collections::{HashMap, HashSet};
#[cfg(not(target_arch = "wasm32"))]
use std::time::Instant;

use typst::foundations::{FromValue, Resolve, StyleChain, Value};
use typst::introspection::{MetadataElem, Tag};
use typst::layout::{Abs, Frame, FrameItem, Point, Size};
use typst::syntax::Span;
use typst::visualize::{Color, FixedStroke, Geometry, Paint, Shape, Stroke};
use typst_layout::Page;
#[cfg(target_arch = "wasm32")]
use web_time::Instant;

pub(super) const MARKER: &str = "office2pdf-word-cell-diagonals";

/// One line between two corners of a cell.
struct Line {
    is_rising: bool,
    stroke: FixedStroke,
}

impl Line {
    fn read(value: &Value) -> Option<Self> {
        let Value::Array(fields) = value else {
            return None;
        };
        let [Value::Bool(is_rising), stroke] = fields.as_slice() else {
            return None;
        };
        Some(Self {
            is_rising: *is_rising,
            stroke: Stroke::from_value(stroke.clone())
                .ok()?
                .resolve(StyleChain::default())
                .unwrap_or_default(),
        })
    }

    /// The line in the rectangle between these two corners.
    fn paint(&self, upper_left: Point, lower_right: Point) -> (Point, FrameItem) {
        let (start, end) = if self.is_rising {
            (
                Point::new(lower_right.x, upper_left.y),
                Point::new(upper_left.x, lower_right.y),
            )
        } else {
            (upper_left, lower_right)
        };
        let line: Geometry = Geometry::Line(end - start);
        (
            start,
            FrameItem::Shape(line.stroked(self.stroke.clone()), Span::detached()),
        )
    }
}

fn absolute(length: &Value) -> Option<Abs> {
    match length {
        Value::Length(length) => Some(length.abs),
        _ => None,
    }
}

struct MarkedCell {
    fill: Option<Paint>,
    /// The rules and margins between the filled rectangle and the corners.
    left: Abs,
    top: Abs,
    bottom: Abs,
    /// Whether only the first part of the cell has the diagonals.
    is_first_part_only: bool,
    lines: Vec<Line>,
}

impl MarkedCell {
    fn read(fields: &[Value]) -> Option<(Color, Self)> {
        let [
            Value::Color(marker),
            fill,
            left,
            top,
            bottom,
            Value::Bool(is_first_part_only),
            Value::Array(lines),
        ] = fields
        else {
            return None;
        };
        Some((
            marker.clone(),
            Self {
                fill: match fill {
                    Value::Color(color) => Some(Paint::Solid(color.clone())),
                    _ => None,
                },
                left: absolute(left)?,
                top: absolute(top)?,
                bottom: absolute(bottom)?,
                is_first_part_only: *is_first_part_only,
                lines: lines.iter().filter_map(Line::read).collect(),
            },
        ))
    }

    /// The upper left and the lower right corner in a part of the cell, unless it has no room.
    fn corners(&self, position: Point, size: Size) -> Option<(Point, Point)> {
        let upper_left = position + Point::new(self.left, self.top);
        let lower_right = position + Point::new(size.x, size.y - self.bottom);
        (lower_right.x > upper_left.x && lower_right.y > upper_left.y)
            .then_some((upper_left, lower_right))
    }
}

pub(super) fn paint_cell_diagonals(pages: &mut [Page]) {
    let started = Instant::now();
    let mut cells: HashMap<Color, MarkedCell> = HashMap::new();
    for page in pages.iter() {
        collect(&page.frame, &mut cells);
    }
    if cells.is_empty() {
        return;
    }
    let mut begun: HashSet<Color> = HashSet::new();
    for page in pages.iter_mut() {
        paint_frame(&mut page.frame, &cells, &mut begun);
    }
    tracing::debug!(
        cells = cells.len(),
        elapsed_ms = started.elapsed().as_millis(),
        "painted the diagonals of Word table cells"
    );
}

fn collect(frame: &Frame, cells: &mut HashMap<Color, MarkedCell>) {
    for (_, item) in frame.items() {
        match item {
            FrameItem::Group(group) => collect(&group.frame, cells),
            FrameItem::Tag(Tag::Start(content, _)) => {
                if let Some(metadata) = content.to_packed::<MetadataElem>()
                    && let Value::Array(values) = &metadata.value
                    && let [Value::Str(name), Value::Array(entries)] = values.as_slice()
                    && name.as_str() == MARKER
                {
                    cells.extend(entries.iter().filter_map(|entry| match entry {
                        Value::Array(fields) => MarkedCell::read(fields.as_slice()),
                        _ => None,
                    }));
                }
            }
            _ => {}
        }
    }
}

/// The marked cell of which `shape` fills a part.
fn marked_cell<'a>(
    shape: &'a Shape,
    cells: &'a HashMap<Color, MarkedCell>,
) -> Option<(&'a Color, &'a MarkedCell, Size)> {
    match (&shape.geometry, &shape.fill) {
        (Geometry::Rect(size), Some(Paint::Solid(color))) => cells
            .get_key_value(color)
            .map(|(color, cell)| (color, cell, *size)),
        _ => None,
    }
}

/// Returns whether the frame has changed.
fn paint_frame(
    frame: &mut Frame,
    cells: &HashMap<Color, MarkedCell>,
    begun: &mut HashSet<Color>,
) -> bool {
    // Unrelated frames stay shared instead of being cloned.
    let mut groups = HashMap::new();
    let mut has_marked_cell = false;
    for (index, (_, item)) in frame.items().enumerate() {
        match item {
            FrameItem::Group(group) => {
                let mut changed = group.clone();
                if paint_frame(&mut changed.frame, cells, begun) {
                    groups.insert(index, changed);
                }
            }
            FrameItem::Shape(shape, _) => {
                has_marked_cell |= marked_cell(shape, cells).is_some();
            }
            _ => {}
        }
    }
    if !has_marked_cell && groups.is_empty() {
        return false;
    }
    let mut items: Vec<(Point, FrameItem)> = Vec::with_capacity(frame.layer());
    let mut diagonals: Vec<(Point, FrameItem)> = Vec::new();
    for (index, (position, item)) in frame.items().enumerate() {
        if let Some(group) = groups.remove(&index) {
            items.push((*position, FrameItem::Group(group)));
            continue;
        }
        let FrameItem::Shape(shape, span) = item else {
            items.push((*position, item.clone()));
            continue;
        };
        let Some((marker, cell, size)) = marked_cell(shape, cells) else {
            items.push((*position, item.clone()));
            continue;
        };
        if let Some(fill) = &cell.fill {
            let fill: Shape = shape.geometry.clone().filled(fill.clone());
            items.push((*position, FrameItem::Shape(fill, *span)));
        }
        if let Some((upper_left, lower_right)) = cell.corners(*position, size)
            && (begun.insert(marker.clone()) || !cell.is_first_part_only)
        {
            let lines = cell.lines.iter();
            diagonals.extend(lines.map(|line| line.paint(upper_left, lower_right)));
        }
    }
    // The cells of the table follow its fills in this frame.
    items.extend(diagonals);
    frame.clear();
    frame.push_multiple(items);
    true
}
