//! WMF pictures (MS-WMF) as SVG.
//!
//! Typst draws no metafiles, so the records are played into an SVG document. The
//! layouts follow MS-WMF, and what they paint was checked against PDF exports of
//! probe files by PowerPoint and Word for Mac 16.118:
//!
//! - the extent of the window fills the picture box, whatever the bounding box
//!   of a placeable header says; that box gives the natural size, which sets
//!   the shape of text, the width of hairlines and the size of patterns, and
//!   it is the window only where the file sets none;
//! - an axis that runs the other way turns the drawing, not its text;
//! - a pen is as wide as its width on the x axis, with flat ends and round
//!   joins, and its dashes are multiples of that width.
//!
//! A record that is not known or does not make sense is skipped. Records whose
//! sizes do not add up end the drawing, which keeps what came before.

use std::cell::Cell;
use std::cmp::Reverse;
use std::collections::{BinaryHeap, HashMap};
use std::f64::consts::TAU;
use std::fmt::Write;
use std::rc::Rc;

#[path = "wmf_bitmap.rs"]
mod bitmap;
#[path = "wmf_text.rs"]
mod text;

use bitmap::{Bitmap, Layer, Part, RasterOperation};

const PLACEABLE_KEY: u32 = 0x9AC6_CDD7;
const PLACEABLE_HEADER_SIZE: usize = 22;
const HEADER_SIZE: usize = 18;
/// The part of a record before its parameters: a size in words and a type.
const RECORD_HEADER_SIZE: usize = 6;

const META_EOF: u16 = 0x0000;
const META_SAVE_DC: u16 = 0x001E;
const META_SET_BK_MODE: u16 = 0x0102;
const META_SET_MAP_MODE: u16 = 0x0103;
const META_SET_ROP2: u16 = 0x0104;
const META_SET_POLY_FILL_MODE: u16 = 0x0106;
const META_SET_TEXT_CHAR_EXTRA: u16 = 0x0108;
const META_RESTORE_DC: u16 = 0x0127;
const META_SELECT_CLIP_REGION: u16 = 0x012C;
const META_SELECT_OBJECT: u16 = 0x012D;
const META_SET_TEXT_ALIGN: u16 = 0x012E;
const META_DIB_CREATE_PATTERN_BRUSH: u16 = 0x0142;
const META_DELETE_OBJECT: u16 = 0x01F0;
const META_CREATE_PALETTE: u16 = 0x00F7;
const META_CREATE_PATTERN_BRUSH: u16 = 0x01F9;
const META_SET_BK_COLOR: u16 = 0x0201;
const META_SET_TEXT_COLOR: u16 = 0x0209;
const META_SET_WINDOW_ORG: u16 = 0x020B;
const META_SET_WINDOW_EXT: u16 = 0x020C;
const META_SET_VIEWPORT_ORG: u16 = 0x020D;
const META_SET_VIEWPORT_EXT: u16 = 0x020E;
const META_OFFSET_WINDOW_ORG: u16 = 0x020F;
const META_OFFSET_VIEWPORT_ORG: u16 = 0x0211;
const META_LINE_TO: u16 = 0x0213;
const META_MOVE_TO: u16 = 0x0214;
const META_OFFSET_CLIP_REGION: u16 = 0x0220;
const META_CREATE_PEN_INDIRECT: u16 = 0x02FA;
const META_CREATE_FONT_INDIRECT: u16 = 0x02FB;
const META_CREATE_BRUSH_INDIRECT: u16 = 0x02FC;
const META_POLYGON: u16 = 0x0324;
const META_POLYLINE: u16 = 0x0325;
const META_SCALE_WINDOW_EXT: u16 = 0x0410;
const META_SCALE_VIEWPORT_EXT: u16 = 0x0412;
const META_EXCLUDE_CLIP_RECT: u16 = 0x0415;
const META_INTERSECT_CLIP_RECT: u16 = 0x0416;
const META_ELLIPSE: u16 = 0x0418;
const META_RECTANGLE: u16 = 0x041B;
const META_SET_PIXEL: u16 = 0x041F;
const META_TEXT_OUT: u16 = 0x0521;
const META_POLY_POLYGON: u16 = 0x0538;
const META_ROUND_RECT: u16 = 0x061C;
const META_PAT_BLT: u16 = 0x061D;
const META_CREATE_REGION: u16 = 0x06FF;
const META_ARC: u16 = 0x0817;
const META_PIE: u16 = 0x081A;
const META_CHORD: u16 = 0x0830;
const META_BIT_BLT: u16 = 0x0922;
const META_DIB_BIT_BLT: u16 = 0x0940;
const META_EXT_TEXT_OUT: u16 = 0x0A32;
const META_STRETCH_BLT: u16 = 0x0B23;
const META_DIB_STRETCH_BLT: u16 = 0x0B41;
const META_SET_DIB_TO_DEV: u16 = 0x0D33;
const META_STRETCH_DIB: u16 = 0x0F43;

const BS_SOLID: u16 = 0;
const BS_NULL: u16 = 1;
const BS_HATCHED: u16 = 2;
const PS_STYLE_MASK: u16 = 0x000F;
const PS_NULL: u16 = 5;
const PS_INSIDE_FRAME: u16 = 6;
const TRANSPARENT: u16 = 1;
const ALTERNATE: u16 = 1;
const DIB_RGB_COLORS: u16 = 0;
const R2_BLACK: u16 = 1;
const R2_NOP: u16 = 11;
const R2_WHITE: u16 = 16;

const MM_TEXT: u16 = 1;
const MM_LOMETRIC: u16 = 2;
const MM_HIMETRIC: u16 = 3;
const MM_LOENGLISH: u16 = 4;
const MM_HIENGLISH: u16 = 5;
const MM_TWIPS: u16 = 6;
const MM_ANISOTROPIC: u16 = 8;

/// Device pixels to the inch, which GDI gives a screen.
const PIXELS_PER_INCH: f64 = 96.0;
/// The thinnest pen of a placeable picture at its natural size, 0.14pt in the
/// exports; that of another picture is one device pixel.
const HAIRLINE_PIXELS: f64 = 0.14 * PIXELS_PER_INCH / 72.0;
/// The side of a hatch, in device pixels.
const HATCH_PIXELS: f64 = 8.0;
/// A window with fewer units has the drawing in device pixels instead, so that
/// rounding does not move it.
const SMALLEST_WINDOW: f64 = 64.0;

/// What a file can make the converter keep, whatever its records say.
const MAX_PIXELS: usize = 1 << 26;
/// What a picture may write: each byte of SVG costs one, and each element
/// [`ELEMENT_COST`] besides, because `usvg` refuses a document of a million nodes.
const MAX_MARKUP: usize = 1 << 26;
const ELEMENT_COST: usize = 1 << 7;
const MAX_SAVED_STATES: usize = 1 << 10;
const MAX_CLIP_HOLES: usize = 1 << 6;
/// Records name an object by 16 bits.
const MAX_OBJECTS: usize = 1 << 16;

/// The part of the limit `most` for a file of `size` bytes. A document can show one
/// small file many times, so a small file gets little of it.
fn allowance(size: usize, most: usize) -> usize {
    size.saturating_mul(1 << 8).clamp(most >> 4, most)
}

type Point = (f64, f64);

/// `[left, top, right, bottom]`, with left before right and top before bottom.
type Rect = [f64; 4];

/// `0xRRGGBB`.
#[derive(Clone, Copy, Debug, PartialEq, Eq, Hash)]
struct Color(u32);

impl Color {
    const BLACK: Self = Self(0);
    const WHITE: Self = Self(0x00FF_FFFF);

    /// TODO(palette indices): a color with a palette index is read as RGB. No
    /// file in the corpora has one.
    fn from_colorref(colorref: u32) -> Self {
        let [red, green, blue, _] = colorref.to_le_bytes();
        Self(u32::from_be_bytes([0, red, green, blue]))
    }

    fn hex(self) -> String {
        format!("#{:06x}", self.0)
    }
}

#[derive(Clone, Copy)]
struct Pen {
    style: u16,
    width: f64,
    color: Color,
}

#[derive(Clone)]
enum Brush {
    Solid(Color),
    Null,
    Hatched {
        style: u16,
        color: Color,
    },
    /// A bitmap to tile, with a number of its own above zero.
    Pattern {
        id: usize,
        bitmap: Rc<Bitmap>,
    },
}

impl Brush {
    /// One color for a raster operation, which has no other way to use a brush.
    fn color(&self) -> Color {
        match self {
            Self::Solid(color) | Self::Hatched { color, .. } => *color,
            Self::Null | Self::Pattern { .. } => Color::WHITE,
        }
    }
}

#[derive(Clone)]
enum Object {
    Pen(Pen),
    Brush(Brush),
    Font(Rc<text::Font>),
    /// An object that nothing here draws with. It has a slot like any other.
    Other,
}

/// The objects of a picture. A new one takes the first free slot.
#[derive(Default)]
struct ObjectTable {
    slots: Vec<Option<Object>>,
    free: BinaryHeap<Reverse<usize>>,
}

impl ObjectTable {
    fn insert(&mut self, object: Object) {
        if let Some(Reverse(slot)) = self.free.pop() {
            self.slots[slot] = Some(object);
        } else if self.slots.len() < MAX_OBJECTS {
            self.slots.push(Some(object));
        }
    }

    fn get(&self, index: usize) -> Option<Object> {
        self.slots.get(index)?.clone()
    }

    /// An object in use stays in use: a state has its own copy.
    fn remove(&mut self, index: usize) {
        if self.slots.get_mut(index).and_then(Option::take).is_some() {
            self.free.push(Reverse(index));
        }
    }
}

/// How the logical units of the records become device pixels.
#[derive(Clone, Copy)]
struct Mapping {
    mode: u16,
    /// `None` until a record sets it.
    window_origin: Option<Point>,
    window_extent: Option<Point>,
    viewport_origin: Point,
    viewport_extent: Option<Point>,
}

impl Mapping {
    /// The origin and the extent of the window. MS-WMF gives the `bounding_box` of
    /// a placeable picture in logical units, so it is the window of a picture that
    /// sets none.
    fn window(&self, bounding_box: Option<Rect>) -> (Point, Option<Point>) {
        let origin: Point = match (self.window_origin, self.window_extent, bounding_box) {
            (None, None, Some(rect)) => (rect[0], rect[1]),
            (origin, _, _) => origin.unwrap_or_default(),
        };
        let extent: Option<Point> = self
            .window_extent
            .or(bounding_box.map(|rect| (rect[2] - rect[0], rect[3] - rect[1])));
        (origin, extent)
    }

    /// Device pixels per logical unit, below zero on an axis that runs the other
    /// way. `natural_size` is the viewport of a picture that sets none.
    fn scale(&self, window_extent: Option<Point>, natural_size: Option<Point>) -> Point {
        let units_per_inch: f64 = match self.mode {
            MM_TEXT => return (1.0, 1.0),
            MM_LOMETRIC => 254.0,
            MM_HIMETRIC => 2540.0,
            MM_LOENGLISH => 100.0,
            MM_HIENGLISH => 1000.0,
            MM_TWIPS => 1440.0,
            _ => {
                return match (window_extent, self.viewport_extent.or(natural_size)) {
                    (Some(window), Some(viewport)) => {
                        (viewport.0 / window.0, viewport.1 / window.1)
                    }
                    _ => (1.0, 1.0),
                };
            }
        };
        let scale: f64 = PIXELS_PER_INCH / units_per_inch;
        (scale, -scale)
    }
}

/// Where a picture shows, in the units of the SVG document.
struct Clip {
    /// `None` for the whole picture.
    rect: Option<Rect>,
    holes: Vec<Rect>,
    /// The number of its `<clipPath>`, once something needed it.
    id: Cell<Option<usize>>,
}

impl Clip {
    fn new(rect: Option<Rect>, holes: Vec<Rect>) -> Rc<Self> {
        Rc::new(Self {
            rect,
            holes,
            id: Cell::new(None),
        })
    }

    fn intersection(clip: Option<&Rc<Self>>, rect: Rect) -> Rc<Self> {
        let Some(clip) = clip else {
            return Self::new(Some(rect), Vec::new());
        };
        let common: Rect = clip.rect.map_or(rect, |old| {
            [
                old[0].max(rect[0]),
                old[1].max(rect[1]),
                old[2].min(rect[2]),
                old[3].min(rect[3]),
            ]
        });
        Self::new(Some(common), clip.holes.clone())
    }

    fn hides_everything(&self) -> bool {
        self.rect
            .is_some_and(|[left, top, right, bottom]| left >= right || top >= bottom)
    }
}

/// What `META_SAVEDC` keeps.
#[derive(Clone)]
struct State {
    mapping: Mapping,
    pen: Pen,
    brush: Brush,
    font: Option<Rc<text::Font>>,
    text_color: Color,
    background: Color,
    is_background_opaque: bool,
    text_align: u16,
    char_extra: f64,
    is_even_odd: bool,
    rop2: u16,
    /// The current position, in logical units.
    position: Point,
    clip: Option<Rc<Clip>>,
}

/// Raster operations over one rectangle that wait for the next one.
struct PendingLayer {
    layer: Layer,
    rect: Rect,
    clip: Option<Rc<Clip>>,
}

/// The source and destination of a bitmap record.
struct Blit {
    operation: RasterOperation,
    /// `(x, y, width, height)` in the bitmap, from its top left corner.
    source: [i32; 4],
    /// Two opposite corners in the units of the SVG document. The bitmap turns
    /// where the second one comes first.
    from: Point,
    to: Point,
}

struct Player {
    objects: ObjectTable,
    state: State,
    saved: Vec<State>,
    /// The size of a placeable picture in device pixels, or else that of the
    /// viewport or the window at the first use of a coordinate.
    natural_size: Option<Point>,
    /// That of a placeable header.
    bounding_box: Option<Rect>,
    /// SVG units per device pixel, which the first use of a coordinate settles.
    units_per_pixel: Option<f64>,
    /// What was painted, for a picture without any size of its own.
    bounds: Option<Rect>,
    body: String,
    open_clip: Option<usize>,
    clip_count: usize,
    pattern_brush_count: usize,
    /// The patterns in the document, by the number of a pattern brush or else
    /// zero, the style of a hatch and the colors.
    pattern_ids: HashMap<(usize, u16, Color, Option<Color>), usize>,
    pending: Option<PendingLayer>,
    pixels_left: usize,
    markup_left: usize,
    metrics: text::Metrics,
    skipped_records: usize,
}

pub(super) fn convert_wmf_to_svg(data: &[u8]) -> Option<Vec<u8>> {
    convert(data, text::SYSTEM_METRICS)
}

fn convert(data: &[u8], metrics: text::Metrics) -> Option<Vec<u8>> {
    let placeable: Option<&[u8]> = if read_u32(data, 0)? == PLACEABLE_KEY {
        Some(data.get(..PLACEABLE_HEADER_SIZE)?)
    } else {
        None
    };
    let header: &[u8] = data.get(placeable.map_or(0, <[u8]>::len)..)?;
    let is_wmf: bool = matches!(read_u16(header, 0)?, 1 | 2)
        && usize::from(read_u16(header, 2)?) * 2 == HEADER_SIZE
        && matches!(read_u16(header, 4)?, 0x0100 | 0x0300);
    if !is_wmf {
        return None;
    }
    let mut player = Player::new(placeable, metrics);
    player.pixels_left = allowance(data.len(), MAX_PIXELS);
    player.markup_left = allowance(data.len(), MAX_MARKUP);
    player.play(header.get(HEADER_SIZE..)?);
    player.finish()
}

impl Player {
    fn new(placeable: Option<&[u8]>, metrics: text::Metrics) -> Self {
        let bounding_box: Option<Rect> = placeable.and_then(|header| {
            let rect: Rect = normalized(
                (read_f64(header, 6)?, read_f64(header, 8)?),
                (read_f64(header, 10)?, read_f64(header, 12)?),
            );
            (rect[0] < rect[2] && rect[1] < rect[3]).then_some(rect)
        });
        let natural_size: Option<Point> = bounding_box.zip(placeable).map(|(rect, header)| {
            let units_per_inch: f64 = match read_u16(header, 14) {
                None | Some(0) => PIXELS_PER_INCH,
                Some(units) => f64::from(units),
            };
            let scale: f64 = PIXELS_PER_INCH / units_per_inch;
            ((rect[2] - rect[0]) * scale, (rect[3] - rect[1]) * scale)
        });
        Self {
            objects: ObjectTable::default(),
            state: State {
                mapping: Mapping {
                    mode: MM_ANISOTROPIC,
                    window_origin: None,
                    window_extent: None,
                    viewport_origin: (0.0, 0.0),
                    viewport_extent: None,
                },
                pen: Pen {
                    style: 0,
                    width: 0.0,
                    color: Color::BLACK,
                },
                brush: Brush::Solid(Color::WHITE),
                font: None,
                text_color: Color::BLACK,
                background: Color::WHITE,
                is_background_opaque: true,
                text_align: 0,
                char_extra: 0.0,
                is_even_odd: true,
                rop2: 13,
                position: (0.0, 0.0),
                clip: None,
            },
            saved: Vec::new(),
            natural_size,
            bounding_box,
            units_per_pixel: None,
            bounds: None,
            body: String::new(),
            open_clip: None,
            clip_count: 0,
            pattern_brush_count: 0,
            pattern_ids: HashMap::new(),
            pending: None,
            pixels_left: MAX_PIXELS,
            markup_left: MAX_MARKUP,
            metrics,
            skipped_records: 0,
        }
    }

    fn play(&mut self, mut records: &[u8]) {
        while let Some(size) = read_u32(records, 0) {
            let size: Option<usize> = usize::try_from(size)
                .ok()
                .and_then(|words| words.checked_mul(2))
                .filter(|size| *size >= RECORD_HEADER_SIZE);
            let Some((record, rest)) = size.and_then(|size| records.split_at_checked(size)) else {
                tracing::debug!(
                    bytes_left = records.len(),
                    "WMF record with a wrong size ends the picture"
                );
                return;
            };
            records = rest;
            let record_type: u16 = u16::from_le_bytes([record[4], record[5]]);
            if record_type == META_EOF {
                return;
            }
            if self.markup_left == 0 {
                tracing::warn!(
                    bytes_left = records.len(),
                    "WMF picture is cut short: it draws more than a file of its size may"
                );
                return;
            }
            if self
                .play_record(record_type, &record[RECORD_HEADER_SIZE..])
                .is_none()
            {
                self.skipped_records += 1;
            }
        }
    }

    /// `None` for a record that was skipped.
    fn play_record(&mut self, record_type: u16, body: &[u8]) -> Option<()> {
        match record_type {
            META_SAVE_DC => {
                if self.saved.len() >= MAX_SAVED_STATES {
                    return None;
                }
                self.saved.push(self.state.clone());
            }
            META_RESTORE_DC => self.restore(read_i16(body, 0)?)?,
            META_SET_BK_MODE => {
                self.state.is_background_opaque = read_u16(body, 0)? != TRANSPARENT;
            }
            META_SET_ROP2 => self.state.rop2 = read_u16(body, 0)?,
            META_SET_POLY_FILL_MODE => {
                self.state.is_even_odd = read_u16(body, 0)? == ALTERNATE;
            }
            META_SET_BK_COLOR => {
                self.state.background = Color::from_colorref(read_u32(body, 0)?);
            }
            META_SET_TEXT_COLOR => {
                self.state.text_color = Color::from_colorref(read_u32(body, 0)?);
            }
            META_SET_TEXT_ALIGN => self.state.text_align = read_u16(body, 0)?,
            META_SET_TEXT_CHAR_EXTRA => self.state.char_extra = read_f64(body, 0)?,

            META_SET_MAP_MODE
            | META_SET_WINDOW_ORG..=META_OFFSET_WINDOW_ORG
            | META_OFFSET_VIEWPORT_ORG
            | META_SCALE_WINDOW_EXT
            | META_SCALE_VIEWPORT_EXT => self.set_mapping(record_type, body)?,

            META_SELECT_CLIP_REGION => {
                // TODO(regions): a region other than none clips too. The files in
                // the corpora only select none, which ends all clipping.
                self.state.clip = None;
            }
            META_INTERSECT_CLIP_RECT => {
                let rect: Rect = self.rect(body)?;
                self.state.clip = Some(Clip::intersection(self.state.clip.as_ref(), rect));
            }
            META_EXCLUDE_CLIP_RECT => {
                let hole: Rect = self.rect(body)?;
                let (rect, mut holes) = match &self.state.clip {
                    Some(clip) => (clip.rect, clip.holes.clone()),
                    None => (None, Vec::new()),
                };
                if holes.len() >= MAX_CLIP_HOLES {
                    return None;
                }
                holes.push(hole);
                self.state.clip = Some(Clip::new(rect, holes));
            }
            META_OFFSET_CLIP_REGION => {
                let (scale_x, scale_y) = self.scale();
                let offset: Point = (read_f64(body, 2)? * scale_x, read_f64(body, 0)? * scale_y);
                if let Some(clip) = &self.state.clip {
                    let moved = |[left, top, right, bottom]: Rect| -> Rect {
                        [
                            left + offset.0,
                            top + offset.1,
                            right + offset.0,
                            bottom + offset.1,
                        ]
                    };
                    self.state.clip = Some(Clip::new(
                        clip.rect.map(moved),
                        clip.holes.iter().copied().map(moved).collect(),
                    ));
                }
            }

            META_CREATE_PEN_INDIRECT
            | META_CREATE_BRUSH_INDIRECT
            | META_CREATE_FONT_INDIRECT
            | META_DIB_CREATE_PATTERN_BRUSH
            | META_CREATE_PATTERN_BRUSH
            | META_CREATE_PALETTE
            | META_CREATE_REGION => {
                // An object that cannot be read has its slot all the same, or the
                // numbers of all later ones would be wrong.
                let object: Option<Object> = self.read_object(record_type, body);
                let is_read: bool = object.is_some();
                self.objects.insert(object.unwrap_or(Object::Other));
                return is_read.then_some(());
            }
            META_SELECT_OBJECT => match self.objects.get(usize::from(read_u16(body, 0)?))? {
                Object::Pen(pen) => self.state.pen = pen,
                Object::Brush(brush) => self.state.brush = brush,
                Object::Font(font) => self.state.font = Some(font),
                Object::Other => return None,
            },
            META_DELETE_OBJECT => self.objects.remove(usize::from(read_u16(body, 0)?)),

            META_MOVE_TO => self.state.position = read_yx(body, 0)?,
            META_LINE_TO => {
                let to: Point = read_yx(body, 0)?;
                let points: [Point; 2] = [self.state.position, to].map(|point| self.point(point));
                self.paint_shape(&polygon(&points, false), points, false);
                self.state.position = to;
            }
            META_POLYLINE => {
                let points: Vec<Point> = self.points(body, 2, usize::from(read_u16(body, 0)?))?;
                self.paint_shape(&polygon(&points, false), points.iter().copied(), false);
            }
            META_POLYGON => {
                let points: Vec<Point> = self.points(body, 2, usize::from(read_u16(body, 0)?))?;
                self.paint_shape(&polygon(&points, true), points.iter().copied(), true);
            }
            META_POLY_POLYGON => self.paint_poly_polygon(body)?,
            META_RECTANGLE => {
                let rect: Rect = self.outline(body)?;
                let corners: [Point; 4] = corners(rect);
                self.paint_shape(&polygon(&corners, true), corners, true);
            }
            META_ELLIPSE => {
                let rect: Rect = self.outline(body)?;
                let (radius_x, radius_y) = radii(rect);
                self.paint_round_rect(rect, radius_x, radius_y);
            }
            META_ROUND_RECT => {
                let (scale_x, scale_y) = self.scale();
                let diameter: Point = (read_f64(body, 2)? * scale_x, read_f64(body, 0)? * scale_y);
                let rect: Rect = self.outline(body.get(4..)?)?;
                let (radius_x, radius_y) = radii(rect);
                self.paint_round_rect(
                    rect,
                    (diameter.0.abs() / 2.0).min(radius_x),
                    (diameter.1.abs() / 2.0).min(radius_y),
                );
            }
            META_ARC | META_PIE | META_CHORD => self.paint_arc(record_type, body)?,
            META_SET_PIXEL => {
                let (x, y) = self.point(read_yx(body, 4)?);
                let color: Color = Color::from_colorref(read_u32(body, 0)?);
                let side: f64 = self.units_per_pixel();
                self.fill_rect([x, y, x + side, y + side], &color.hex());
            }

            META_PAT_BLT => {
                let operation = RasterOperation::from_code(read_u32(body, 0)?);
                let (height, width) = (read_f64(body, 4)?, read_f64(body, 6)?);
                self.paint_pattern(operation, read_yx(body, 8)?, width, height)?;
            }
            META_DIB_BIT_BLT | META_BIT_BLT => self.paint_bit_blt(record_type, body)?,
            META_DIB_STRETCH_BLT | META_STRETCH_BLT => self.paint_stretch_blt(record_type, body)?,
            META_STRETCH_DIB => self.paint_stretch_dib(body)?,
            META_SET_DIB_TO_DEV => self.paint_dib_to_device(body)?,

            META_TEXT_OUT => {
                let run = text::Run::read_text_out(body)?;
                self.paint_text(&run)?;
            }
            META_EXT_TEXT_OUT => {
                let run = text::Run::read_ext_text_out(body)?;
                self.paint_text(&run)?;
            }
            _ => return None,
        }
        Some(())
    }

    /// A level above zero counts from the first saved state, one below zero from
    /// the last.
    fn restore(&mut self, level: i16) -> Option<()> {
        let index: usize = if level > 0 {
            usize::from(level.unsigned_abs()) - 1
        } else {
            self.saved
                .len()
                .checked_sub(usize::from(level.unsigned_abs()).max(1))?
        };
        self.state = self.saved.get(index)?.clone();
        self.saved.truncate(index);
        Some(())
    }

    fn set_mapping(&mut self, record_type: u16, body: &[u8]) -> Option<()> {
        let mapping: &mut Mapping = &mut self.state.mapping;
        match record_type {
            META_SET_MAP_MODE => mapping.mode = read_u16(body, 0)?,
            META_SET_WINDOW_ORG => mapping.window_origin = Some(read_yx(body, 0)?),
            META_SET_WINDOW_EXT => mapping.window_extent = Some(read_extent(body)?),
            META_SET_VIEWPORT_ORG => mapping.viewport_origin = read_yx(body, 0)?,
            META_SET_VIEWPORT_EXT => mapping.viewport_extent = Some(read_extent(body)?),
            META_OFFSET_WINDOW_ORG => {
                add(
                    mapping.window_origin.get_or_insert_default(),
                    read_yx(body, 0)?,
                );
            }
            META_OFFSET_VIEWPORT_ORG => add(&mut mapping.viewport_origin, read_yx(body, 0)?),
            _ => {
                // The denominator and the numerator of y, then those of x.
                let factor = |offset: usize| -> Option<f64> {
                    let factor: f64 = read_f64(body, offset + 2)? / read_f64(body, offset)?;
                    (factor.is_finite() && factor != 0.0).then_some(factor)
                };
                let (y, x) = (factor(0)?, factor(4)?);
                let extent: &mut Option<Point> = if record_type == META_SCALE_WINDOW_EXT {
                    &mut mapping.window_extent
                } else {
                    &mut mapping.viewport_extent
                };
                let scaled: Point = extent.map(|extent| (extent.0 * x, extent.1 * y))?;
                // Extents have 16 bits in GDI, and a file can scale without end.
                if ![scaled.0, scaled.1]
                    .iter()
                    .all(|extent| (1e-3..1e6).contains(&extent.abs()))
                {
                    return None;
                }
                *extent = Some(scaled);
            }
        }
        Some(())
    }

    fn read_object(&mut self, record_type: u16, body: &[u8]) -> Option<Object> {
        match record_type {
            META_CREATE_PEN_INDIRECT => Some(Object::Pen(Pen {
                style: read_u16(body, 0)? & PS_STYLE_MASK,
                width: read_f64(body, 2)?.abs(),
                color: Color::from_colorref(read_u32(body, 6)?),
            })),
            META_CREATE_BRUSH_INDIRECT => {
                let color: Color = Color::from_colorref(read_u32(body, 2)?);
                Some(Object::Brush(match read_u16(body, 0)? {
                    BS_SOLID => Brush::Solid(color),
                    BS_NULL => Brush::Null,
                    BS_HATCHED => Brush::Hatched {
                        style: read_u16(body, 6)?,
                        color,
                    },
                    _ => return None,
                }))
            }
            META_CREATE_FONT_INDIRECT => Some(Object::Font(Rc::new(text::Font::read(body)?))),
            META_DIB_CREATE_PATTERN_BRUSH => {
                let bitmap: Bitmap = Bitmap::read(body.get(4..)?, &mut self.pixels_left)?;
                self.pattern_brush_count += 1;
                Some(Object::Brush(Brush::Pattern {
                    id: self.pattern_brush_count,
                    bitmap: Rc::new(bitmap),
                }))
            }
            _ => None,
        }
    }

    /// Settle the size of the picture on the first use of a coordinate.
    fn units_per_pixel(&mut self) -> f64 {
        if let Some(units) = self.units_per_pixel {
            return units;
        }
        let (_, extent) = self.state.mapping.window(self.bounding_box);
        let window: Option<Point> = extent.map(|(x, y)| (x.abs(), y.abs()));
        let viewport: Option<Point> = self
            .state
            .mapping
            .viewport_extent
            .map(|(x, y)| (x.abs(), y.abs()));
        let natural_size: Option<Point> = self.natural_size.or(viewport).or(window);
        let units: f64 = match (window, natural_size) {
            (Some(window), Some(size)) if window.0 >= SMALLEST_WINDOW => window.0 / size.0,
            _ => 1.0,
        };
        self.natural_size = natural_size;
        self.units_per_pixel = Some(units);
        units
    }

    /// SVG units per logical unit, below zero on an axis that runs the other way.
    fn scale(&mut self) -> Point {
        let units: f64 = self.units_per_pixel();
        let mapping: &Mapping = &self.state.mapping;
        let (_, extent) = mapping.window(self.bounding_box);
        let (x, y) = mapping.scale(extent, self.natural_size);
        (x * units, y * units)
    }

    fn point(&mut self, (x, y): Point) -> Point {
        let units: f64 = self.units_per_pixel();
        let (scale_x, scale_y) = self.scale();
        let mapping: &Mapping = &self.state.mapping;
        let (origin, _) = mapping.window(self.bounding_box);
        (
            (x - origin.0) * scale_x + mapping.viewport_origin.0 * units,
            (y - origin.1) * scale_y + mapping.viewport_origin.1 * units,
        )
    }

    /// The rectangle of a record that has its bottom, right, top and left there.
    fn rect(&mut self, body: &[u8]) -> Option<Rect> {
        let to: Point = self.point(read_yx(body, 0)?);
        let from: Point = self.point(read_yx(body, 4)?);
        Some(normalized(from, to))
    }

    fn points(&mut self, body: &[u8], offset: usize, count: usize) -> Option<Vec<Point>> {
        let bytes: &[u8] = body.get(offset..offset.checked_add(count.checked_mul(4)?)?)?;
        if count < 2 {
            return None;
        }
        let (pairs, _) = bytes.as_chunks::<4>();
        pairs
            .iter()
            .map(|pair| Some(self.point((read_f64(pair, 0)?, read_f64(pair, 2)?))))
            .collect()
    }

    /// The width of the pen in SVG units, or `None` for no pen.
    fn pen_width(&mut self) -> Option<f64> {
        let pen: Pen = self.state.pen;
        if pen.style == PS_NULL {
            return None;
        }
        let hairline: f64 = if self.bounding_box.is_some() {
            HAIRLINE_PIXELS
        } else {
            1.0
        };
        let hairline: f64 = hairline * self.units_per_pixel();
        Some((pen.width * self.scale().0.abs()).max(hairline))
    }

    /// The rectangle of a shape, smaller where the pen stays inside of it.
    fn outline(&mut self, body: &[u8]) -> Option<Rect> {
        let rect: Rect = self.rect(body)?;
        if self.state.pen.style != PS_INSIDE_FRAME {
            return Some(rect);
        }
        let inset: f64 = self.pen_width()? / 2.0;
        let (radius_x, radius_y) = radii(rect);
        let (x, y) = (radius_x.min(inset), radius_y.min(inset));
        Some([rect[0] + x, rect[1] + y, rect[2] - x, rect[3] - y])
    }

    fn paint_poly_polygon(&mut self, body: &[u8]) -> Option<()> {
        let mut offset: usize = 2 + usize::from(read_u16(body, 0)?) * 2;
        let counts: &[u8] = body.get(2..offset)?;
        let mut data = String::new();
        let mut all_points: Vec<Point> = Vec::new();
        for count in counts.as_chunks::<2>().0 {
            let count: usize = usize::from(u16::from_le_bytes(*count));
            let Some(points) = self.points(body, offset, count) else {
                // The next polygon starts after this one, however short it is.
                offset += count * 4;
                continue;
            };
            offset += count * 4;
            data.push_str(&polygon(&points, true));
            all_points.extend(points);
        }
        if all_points.is_empty() {
            return None;
        }
        self.paint_shape(&data, all_points, true);
        Some(())
    }

    fn paint_round_rect(&mut self, rect: Rect, radius_x: f64, radius_y: f64) {
        let [left, top, right, bottom] = rect;
        if radius_x <= 0.0 || radius_y <= 0.0 {
            let corners: [Point; 4] = corners(rect);
            self.paint_shape(&polygon(&corners, true), corners, true);
            return;
        }
        let mut data = String::new();
        let _ = write!(data, "M{} {}", number(left + radius_x), number(top));
        for (line_to, arc_to) in [
            ((right - radius_x, top), (right, top + radius_y)),
            ((right, bottom - radius_y), (right - radius_x, bottom)),
            ((left + radius_x, bottom), (left, bottom - radius_y)),
            ((left, top + radius_y), (left + radius_x, top)),
        ] {
            let _ = write!(
                data,
                "L{} {}A{} {} 0 0 1 {} {}",
                number(line_to.0),
                number(line_to.1),
                number(radius_x),
                number(radius_y),
                number(arc_to.0),
                number(arc_to.1)
            );
        }
        data.push('Z');
        self.paint_shape(&data, corners(rect), true);
    }

    /// An arc runs against the clock from the ray through its first point to the
    /// ray through its second one.
    fn paint_arc(&mut self, record_type: u16, body: &[u8]) -> Option<()> {
        let end: Point = self.point(read_yx(body, 0)?);
        let start: Point = self.point(read_yx(body, 4)?);
        let rect: Rect = self.outline(body.get(8..)?)?;
        let (radius_x, radius_y) = radii(rect);
        if radius_x <= 0.0 || radius_y <= 0.0 {
            return None;
        }
        let center: Point = (rect[0] + radius_x, rect[1] + radius_y);
        let angle =
            |(x, y): Point| -> f64 { ((y - center.1) / radius_y).atan2((x - center.0) / radius_x) };
        let from: f64 = angle(start);
        let mut turn: f64 = (from - angle(end)).rem_euclid(TAU);
        if turn < 1e-6 {
            turn = TAU;
        }
        let mut data = String::new();
        // One arc command cannot make a full turn.
        for step in 0..=2 {
            let angle: f64 = from - turn * f64::from(step) / 2.0;
            let (x, y) = (
                number(center.0 + radius_x * angle.cos()),
                number(center.1 + radius_y * angle.sin()),
            );
            let _ = if step == 0 {
                write!(data, "M{x} {y}")
            } else {
                write!(
                    data,
                    "A{} {} 0 0 0 {x} {y}",
                    number(radius_x),
                    number(radius_y)
                )
            };
        }
        let is_closed: bool = record_type != META_ARC;
        if record_type == META_PIE {
            let _ = write!(data, "L{} {}", number(center.0), number(center.1));
        }
        if is_closed {
            data.push('Z');
        }
        self.paint_shape(&data, corners(rect), is_closed);
        Some(())
    }

    /// Paint a path with the pen, and with the brush if it `has_inside`.
    fn paint_shape(
        &mut self,
        data: &str,
        points: impl IntoIterator<Item = Point>,
        has_inside: bool,
    ) {
        // Raster operations that need the color below have none here: like the
        // others they paint the color of the pen or brush.
        let only_color: Option<Color> = match self.state.rop2 {
            R2_NOP => return,
            R2_BLACK => Some(Color::BLACK),
            R2_WHITE => Some(Color::WHITE),
            _ => None,
        };
        let mut paint = String::new();
        let fill: Option<String> = if has_inside { self.fill() } else { None };
        match (fill, only_color) {
            (None, _) => paint.push_str(" fill=\"none\""),
            (Some(_), Some(color)) => {
                let _ = write!(paint, " fill=\"{}\"", color.hex());
            }
            (Some(fill), None) => {
                let _ = write!(paint, " fill=\"{fill}\"");
            }
        }
        if has_inside && self.state.is_even_odd {
            paint.push_str(" fill-rule=\"evenodd\"");
        }
        if let Some(width) = self.pen_width() {
            let pen: Pen = self.state.pen;
            let _ = write!(
                paint,
                " stroke=\"{}\" stroke-width=\"{}\" stroke-linejoin=\"round\"",
                only_color.unwrap_or(pen.color).hex(),
                number(width)
            );
            let dashes: &[f64] = match pen.style {
                1 => &[3.0, 1.0],
                2 => &[1.0, 1.0],
                3 => &[3.0, 1.0, 1.0, 1.0],
                4 => &[3.0, 1.0, 1.0, 1.0, 1.0, 1.0],
                _ => &[],
            };
            if !dashes.is_empty() {
                let dashes: Vec<String> = dashes.iter().map(|dash| number(dash * width)).collect();
                let _ = write!(paint, " stroke-dasharray=\"{}\"", dashes.join(" "));
            }
        }
        self.include(points);
        self.emit(&format!("<path d=\"{data}\"{paint}/>\n"));
    }

    fn fill_rect(&mut self, rect: Rect, fill: &str) {
        self.include(corners(rect));
        self.emit(&format!(
            "<rect {} fill=\"{fill}\"/>\n",
            rect_attributes(rect)
        ));
    }

    /// The `fill` of the brush, whose pattern goes into the document first.
    fn fill(&mut self) -> Option<String> {
        let units: f64 = self.units_per_pixel();
        let brush: Brush = self.state.brush.clone();
        let background: Option<Color> = self
            .state
            .is_background_opaque
            .then_some(self.state.background);
        let key = match &brush {
            Brush::Null => return None,
            Brush::Solid(color) => return Some(color.hex()),
            Brush::Hatched { style, color } => (0, *style, *color, background),
            Brush::Pattern { id, bitmap } if bitmap.is_stencil() => {
                (*id, 0, self.state.text_color, Some(self.state.background))
            }
            Brush::Pattern { id, .. } => (*id, 0, Color::BLACK, None),
        };
        if let Brush::Pattern { bitmap, .. } = &brush {
            // The PDF writer draws the tile again for every shape that it fills, and
            // each color of the text makes another picture of a stencil.
            self.pixels_left = self.pixels_left.checked_sub(bitmap.width * bitmap.height)?;
        }
        if let Some(id) = self.pattern_ids.get(&key) {
            return Some(format!("url(#wmf-pattern-{id})"));
        }

        let id: usize = self.pattern_ids.len();
        let (width, height, tile) = match &brush {
            Brush::Pattern { bitmap, .. } => {
                let (width, height) = (bitmap.width as f64 * units, bitmap.height as f64 * units);
                let png: Vec<u8> =
                    bitmap.to_png(self.state.text_color.0, self.state.background.0)?;
                (width, height, image([0.0, 0.0, width, height], &png))
            }
            _ => {
                let side: f64 = HATCH_PIXELS * units;
                let (style, color) = (key.1, key.2);
                (side, side, hatch(style, color, background, side))
            }
        };
        let pattern: String = format!(
            "<pattern id=\"wmf-pattern-{id}\" patternUnits=\"userSpaceOnUse\" \
             width=\"{}\" height=\"{}\">{tile}</pattern>\n",
            number(width),
            number(height)
        );
        // A definition: a clip that hides this shape must not lose it for later ones.
        self.add(&pattern);
        self.pattern_ids.insert(key, id);
        Some(format!("url(#wmf-pattern-{id})"))
    }

    /// Fill a rectangle with the brush, as a raster operation without a bitmap.
    fn paint_pattern(
        &mut self,
        operation: RasterOperation,
        from: Point,
        width: f64,
        height: f64,
    ) -> Option<()> {
        if !operation.ignores_source() {
            return None;
        }
        let rect: Rect = normalized(
            self.point(from),
            self.point((from.0 + width, from.1 + height)),
        );
        let fill: String = if operation.is_pattern_copy() {
            // A null brush paints nothing, and the record is done with that.
            let Some(fill) = self.fill() else {
                return Some(());
            };
            fill
        } else {
            match operation.masks(self.state.brush.color().0, 0) {
                (0x00FF_FFFF, 0) => return Some(()),
                // Over white, the usual paper, where the color below matters.
                (keep, flip) => Color(keep ^ flip).hex(),
            }
        };
        self.fill_rect(rect, &fill);
        Some(())
    }

    /// `META_DIBBITBLT` and `META_BITBLT`, which paint a pixel per logical unit.
    fn paint_bit_blt(&mut self, record_type: u16, body: &[u8]) -> Option<()> {
        let operation = RasterOperation::from_code(read_u32(body, 0)?);
        if has_no_bitmap(record_type, body) {
            // A reserved field stands before the size.
            let (height, width) = (read_f64(body, 10)?, read_f64(body, 12)?);
            return self.paint_pattern(operation, read_yx(body, 14)?, width, height);
        }
        let (width, height) = (read_i16(body, 10)?, read_i16(body, 8)?);
        let to: Point = read_yx(body, 12)?;
        let blit = Blit {
            operation,
            source: [
                i32::from(read_i16(body, 6)?),
                i32::from(read_i16(body, 4)?),
                i32::from(width),
                i32::from(height),
            ],
            from: self.point(to),
            to: self.point((to.0 + f64::from(width), to.1 + f64::from(height))),
        };
        self.paint_text_colored_bitmap(record_type == META_DIB_BIT_BLT, body.get(16..)?, &blit)
    }

    /// `META_DIBSTRETCHBLT` and `META_STRETCHBLT`.
    fn paint_stretch_blt(&mut self, record_type: u16, body: &[u8]) -> Option<()> {
        let operation = RasterOperation::from_code(read_u32(body, 0)?);
        if has_no_bitmap(record_type, body) {
            let (height, width) = (read_f64(body, 14)?, read_f64(body, 16)?);
            return self.paint_pattern(operation, read_yx(body, 18)?, width, height);
        }
        let blit: Blit = self.stretched(operation, body, 4)?;
        self.paint_text_colored_bitmap(record_type == META_DIB_STRETCH_BLT, body.get(20..)?, &blit)
    }

    /// The geometry of a record that has the size and place of the source and
    /// then those of the destination at `offset`.
    fn stretched(
        &mut self,
        operation: RasterOperation,
        body: &[u8],
        offset: usize,
    ) -> Option<Blit> {
        let value = |index: usize| read_i16(body, offset + index * 2).map(i32::from);
        let to: Point = read_yx(body, offset + 12)?;
        let (height, width) = (read_f64(body, offset + 8)?, read_f64(body, offset + 10)?);
        Some(Blit {
            operation,
            source: [value(3)?, value(2)?, value(1)?, value(0)?],
            from: self.point(to),
            to: self.point((to.0 + width, to.1 + height)),
        })
    }

    /// `META_STRETCHDIB`, where the source counts from the first row in the file.
    fn paint_stretch_dib(&mut self, body: &[u8]) -> Option<()> {
        let operation = RasterOperation::from_code(read_u32(body, 0)?);
        if read_u16(body, 4)? != DIB_RGB_COLORS {
            return None;
        }
        let mut blit: Blit = self.stretched(operation, body, 6)?;
        let dib: &[u8] = body.get(22..)?;
        let bitmap: Bitmap = Bitmap::read(dib, &mut self.pixels_left)?;
        blit.source[1] = row_from_top(dib, &bitmap, blit.source[1], blit.source[3]);
        self.paint_bitmap(&bitmap, &blit)
    }

    /// `META_SETDIBTODEV`, which paints a bitmap pixel per device pixel.
    fn paint_dib_to_device(&mut self, body: &[u8]) -> Option<()> {
        let value = |index: usize| read_i16(body, index * 2).map(i32::from);
        // TODO(bands): a bitmap in several records has its first row elsewhere.
        if value(0)? != i32::from(DIB_RGB_COLORS) || value(2)? != 0 {
            return None;
        }
        let (width, height) = (value(6)?, value(5)?);
        let from: Point = self.point(read_yx(body, 14)?);
        let units: f64 = self.units_per_pixel();
        let dib: &[u8] = body.get(18..)?;
        let bitmap: Bitmap = Bitmap::read(dib, &mut self.pixels_left)?;
        let row: i32 = row_from_top(dib, &bitmap, value(3)?, height);
        self.paint_bitmap(
            &bitmap,
            &Blit {
                operation: RasterOperation::from_code(0x00CC_0020),
                source: [value(4)?, row, width, height],
                from,
                to: (
                    from.0 + f64::from(width) * units,
                    from.1 + f64::from(height) * units,
                ),
            },
        )
    }

    /// A bitmap of a record that goes through a device context. There a stencil
    /// has the colors of the text.
    fn paint_text_colored_bitmap(&mut self, is_dib: bool, data: &[u8], blit: &Blit) -> Option<()> {
        if !is_dib {
            // TODO(Bitmap16): META_BITBLT and META_STRETCHBLT hold the pixels of
            // the device that wrote them. No file in the corpora has them.
            return None;
        }
        let bitmap: Bitmap = Bitmap::read(data, &mut self.pixels_left)?
            .in_text_colors(self.state.text_color.0, self.state.background.0);
        self.paint_bitmap(&bitmap, blit)
    }

    fn paint_bitmap(&mut self, bitmap: &Bitmap, blit: &Blit) -> Option<()> {
        let [x, y, width, height] = blit.source;
        let (columns, turns_x) = covered(x, width, bitmap.width)?;
        let (rows, turns_y) = covered(y, height, bitmap.height)?;
        // Only the part that has pixels is painted, at its place.
        let along = |start: f64, end: f64, share: f64| start + (end - start) * share;
        let from: Point = (
            along(blit.from.0, blit.to.0, columns.from),
            along(blit.from.1, blit.to.1, rows.from),
        );
        let to: Point = (
            along(blit.from.0, blit.to.0, columns.to),
            along(blit.from.1, blit.to.1, rows.to),
        );
        let rect: Rect = normalized(from, to);
        if rect[0] >= rect[2] || rect[1] >= rect[3] {
            return None;
        }
        let layer = Layer::new(
            bitmap,
            Part {
                x: columns.start,
                y: rows.start,
                width: columns.length,
                height: rows.length,
            },
            (
                turns_x != (blit.to.0 < blit.from.0),
                turns_y != (blit.to.1 < blit.from.1),
            ),
            blit.operation,
            self.state.brush.color().0,
        );
        self.include(corners(rect));

        if let Some(pending) = &mut self.pending
            && pending.rect == rect
            && (pending.layer.width, pending.layer.height) == (layer.width, layer.height)
            && is_same_clip(pending.clip.as_ref(), self.state.clip.as_ref())
        {
            pending.layer.add(&layer);
            return Some(());
        }
        self.paint_pending();
        self.pending = Some(PendingLayer {
            layer,
            rect,
            clip: self.state.clip.clone(),
        });
        Some(())
    }

    fn paint_pending(&mut self) {
        let Some(PendingLayer { layer, rect, clip }) = self.pending.take() else {
            return;
        };
        if let Some(png) = layer.to_png() {
            let markup: String = image(rect, &png) + "\n";
            self.write(&markup, clip.as_ref());
        }
    }

    /// Add markup that is clipped by the state.
    fn emit(&mut self, markup: &str) {
        self.paint_pending();
        let clip: Option<Rc<Clip>> = self.state.clip.clone();
        self.write(markup, clip.as_ref());
    }

    fn write(&mut self, markup: &str, clip: Option<&Rc<Clip>>) {
        if self.markup_left == 0 || clip.is_some_and(|clip| clip.hides_everything()) {
            return;
        }
        let id: Option<usize> = clip.map(|clip| self.clip_id(clip));
        if self.open_clip != id {
            if self.open_clip.is_some() {
                self.add("</g>\n");
            }
            if let Some((id, clip)) = id.zip(clip) {
                self.add(&format!("<g clip-path=\"url(#wmf-clip-{id})\">\n"));
                // The PDF gets the whole chain of clips again for every group.
                self.charge((1 + clip.holes.len()) * ELEMENT_COST);
            }
            self.open_clip = id;
        }
        self.add(markup);
    }

    fn add(&mut self, markup: &str) {
        // An element with text is two nodes and has two tags.
        let nodes: usize = markup.bytes().filter(|&byte| byte == b'<').count();
        self.charge(markup.len() + nodes * ELEMENT_COST);
        self.body.push_str(markup);
    }

    fn charge(&mut self, cost: usize) {
        self.markup_left = self.markup_left.saturating_sub(cost);
    }

    /// The `<clipPath>` of `clip`. A path cannot leave out several rectangles
    /// that overlap, so each one has an element that clips the one before.
    fn clip_id(&mut self, clip: &Clip) -> usize {
        if let Some(id) = clip.id.get() {
            return id;
        }
        let everything: Rect = [-1e6, -1e6, 1e6, 1e6];
        let outside: String = polygon(&corners(everything), true);
        let mut base: Option<usize> = None;
        let rect: String = polygon(&corners(clip.rect.unwrap_or(everything)), true);
        let holes = clip
            .holes
            .iter()
            .map(|&hole| outside.clone() + &polygon(&corners(hole), true));
        for data in std::iter::once(rect).chain(holes) {
            let id: usize = self.clip_count;
            self.clip_count += 1;
            let inner: String = base.map_or(String::new(), |id| {
                format!(" clip-path=\"url(#wmf-clip-{id})\"")
            });
            self.add(&format!(
                "<clipPath id=\"wmf-clip-{id}\"{inner}>\
                 <path d=\"{data}\" clip-rule=\"evenodd\"/></clipPath>\n"
            ));
            base = Some(id);
        }
        let id: usize = base.unwrap_or_default();
        clip.id.set(Some(id));
        id
    }

    fn include(&mut self, points: impl IntoIterator<Item = Point>) {
        for (x, y) in points {
            let [left, top, right, bottom] = self.bounds.unwrap_or([x, y, x, y]);
            self.bounds = Some([left.min(x), top.min(y), right.max(x), bottom.max(y)]);
        }
    }

    fn finish(mut self) -> Option<Vec<u8>> {
        self.paint_pending();
        if self.open_clip.is_some() {
            self.body.push_str("</g>\n");
        }
        tracing::debug!(
            is_placeable = self.bounding_box.is_some(),
            has_drawing = self.bounds.is_some(),
            skipped_records = self.skipped_records,
            "WMF converted to SVG"
        );
        let bounds: Rect = self.bounds.filter(|_| !self.body.is_empty())?;
        let units: f64 = self.units_per_pixel();
        let [left, top, right, bottom] = match self.natural_size {
            Some((width, height)) => [0.0, 0.0, width * units, height * units],
            None => bounds,
        };
        // A lone line has no height or width.
        let side = |length: f64| number(if length > 0.0 { length } else { 1.0 });
        let (width, height) = (side(right - left), side(bottom - top));
        Some(
            format!(
                "<svg xmlns=\"http://www.w3.org/2000/svg\" viewBox=\"{} {} {width} {height}\">\n{}</svg>\n",
                number(left),
                number(top),
                self.body
            )
            .into_bytes(),
        )
    }
}

/// Pixels of a bitmap along one axis, and what share of the record they are.
struct Covered {
    start: usize,
    length: usize,
    from: f64,
    to: f64,
}

/// The pixels that a source of `length` at `start` has in a bitmap of `size`,
/// and whether it runs backwards.
fn covered(start: i32, length: i32, size: usize) -> Option<(Covered, bool)> {
    let is_backwards: bool = length < 0;
    let first: i32 = if is_backwards { start + length } else { start };
    let last: i32 = first + length.abs();
    let size: i32 = i32::try_from(size).ok()?;
    let (low, high) = (first.max(0), last.min(size));
    if low >= high {
        return None;
    }
    let share = |position: i32| f64::from(position - first) / f64::from(length.abs());
    let (from, to) = if is_backwards {
        (1.0 - share(high), 1.0 - share(low))
    } else {
        (share(low), share(high))
    };
    Some((
        Covered {
            start: low as usize,
            length: (high - low) as usize,
            from,
            to,
        },
        is_backwards,
    ))
}

/// The first row from the top of a source that counts rows as the file has them,
/// which is from the bottom unless the height in the header is below zero.
fn row_from_top(dib: &[u8], bitmap: &Bitmap, row: i32, rows: i32) -> i32 {
    let is_top_down: bool =
        read_u32(dib, 0).is_some_and(|size| size >= 40) && read_i32(dib, 8).is_some_and(|h| h < 0);
    if is_top_down {
        row
    } else {
        i32::try_from(bitmap.height).unwrap_or(i32::MAX) - row - rows
    }
}

/// Whether a bitmap record has no bitmap: MS-WMF tells by the size, which is then
/// the least that the type allows.
fn has_no_bitmap(record_type: u16, body: &[u8]) -> bool {
    body.len() == usize::from(record_type >> 8) * 2
}

fn is_same_clip(a: Option<&Rc<Clip>>, b: Option<&Rc<Clip>>) -> bool {
    match (a, b) {
        (None, None) => true,
        (Some(a), Some(b)) => Rc::ptr_eq(a, b) || (a.rect == b.rect && a.holes == b.holes),
        _ => false,
    }
}

/// The lines of a hatch in a square with this `side`.
fn hatch(style: u16, color: Color, background: Option<Color>, side: f64) -> String {
    let mut markup = String::new();
    if let Some(background) = background {
        let _ = write!(
            markup,
            "<rect {} fill=\"{}\"/>",
            rect_attributes([0.0, 0.0, side, side]),
            background.hex()
        );
    }
    let (middle, end) = (number(side / 2.0), number(side));
    let horizontal: String = format!("M0 {middle}H{end}");
    let vertical: String = format!("M{middle} 0V{end}");
    // The corners belong to the lines of the squares beside this one.
    let (step, past) = (number(side / 8.0), number(side * 9.0 / 8.0));
    let (before, last) = (number(-side / 8.0), number(side * 7.0 / 8.0));
    let falling: String =
        format!("M0 0L{end} {end}M{before} {last}L{step} {past}M{last} {before}L{past} {step}");
    let rising: String =
        format!("M0 {end}L{end} 0M{before} {step}L{step} {before}M{last} {past}L{past} {last}");
    let lines: String = match style {
        0 => horizontal,
        1 => vertical,
        2 => falling,
        3 => rising,
        4 => horizontal + &vertical,
        _ => falling + &rising,
    };
    let _ = write!(
        markup,
        "<path d=\"{lines}\" fill=\"none\" stroke=\"{}\" stroke-width=\"{step}\"/>",
        color.hex()
    );
    markup
}

fn image(rect: Rect, png: &[u8]) -> String {
    format!(
        "<image {} preserveAspectRatio=\"none\" href=\"{}\"/>",
        rect_attributes(rect),
        bitmap::data_url(png)
    )
}

fn rect_attributes([left, top, right, bottom]: Rect) -> String {
    format!(
        "x=\"{}\" y=\"{}\" width=\"{}\" height=\"{}\"",
        number(left),
        number(top),
        number(right - left),
        number(bottom - top)
    )
}

fn polygon(points: &[Point], is_closed: bool) -> String {
    let mut data = String::new();
    for (index, (x, y)) in points.iter().enumerate() {
        let command: char = if index == 0 { 'M' } else { 'L' };
        let _ = write!(data, "{command}{} {}", number(*x), number(*y));
    }
    if is_closed {
        data.push('Z');
    }
    data
}

fn corners([left, top, right, bottom]: Rect) -> [Point; 4] {
    [(left, top), (right, top), (right, bottom), (left, bottom)]
}

fn radii([left, top, right, bottom]: Rect) -> Point {
    ((right - left) / 2.0, (bottom - top) / 2.0)
}

fn normalized(a: Point, b: Point) -> Rect {
    [a.0.min(b.0), a.1.min(b.1), a.0.max(b.0), a.1.max(b.1)]
}

fn add(point: &mut Point, offset: Point) {
    point.0 += offset.0;
    point.1 += offset.1;
}

fn number(value: f64) -> String {
    super::emf::format_number(value)
}

/// Two numbers with y first, as nearly all records have them.
fn read_yx(data: &[u8], offset: usize) -> Option<Point> {
    Some((read_f64(data, offset + 2)?, read_f64(data, offset)?))
}

/// An extent, which can be below zero but not zero.
fn read_extent(body: &[u8]) -> Option<Point> {
    read_yx(body, 0).filter(|extent| extent.0 != 0.0 && extent.1 != 0.0)
}

/// A coordinate or size, which is a 16-bit number with a sign.
fn read_f64(data: &[u8], offset: usize) -> Option<f64> {
    read_i16(data, offset).map(f64::from)
}

fn read_u16(data: &[u8], offset: usize) -> Option<u16> {
    let bytes: &[u8] = data.get(offset..offset.checked_add(2)?)?;
    Some(u16::from_le_bytes(bytes.try_into().ok()?))
}

fn read_i16(data: &[u8], offset: usize) -> Option<i16> {
    read_u16(data, offset).map(u16::cast_signed)
}

fn read_u32(data: &[u8], offset: usize) -> Option<u32> {
    let bytes: &[u8] = data.get(offset..offset.checked_add(4)?)?;
    Some(u32::from_le_bytes(bytes.try_into().ok()?))
}

fn read_i32(data: &[u8], offset: usize) -> Option<i32> {
    read_u32(data, offset).map(u32::cast_signed)
}

#[cfg(test)]
#[path = "wmf_tests.rs"]
mod tests;
