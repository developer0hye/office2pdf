//! What the records of a WMF paint. The expected places come from PDF exports of
//! probe files by PowerPoint and Word for Mac 16.118 (issue #2981).

use std::collections::HashMap;

use quick_xml::Reader;
use quick_xml::events::Event;

use super::*;
use crate::parser::xml_util::OOXML_XML_VERSION;

const SRCCOPY: u32 = 0x00CC_0020;
const SRCPAINT: u32 = 0x00EE_0086;
const SRCAND: u32 = 0x0088_00C6;
const SRCINVERT: u32 = 0x0066_0046;
const PATCOPY: u32 = 0x00F0_0021;
const BLACKNESS: u32 = 0x0000_0042;
const RED: u32 = 0x0000_00FF;
const GREEN: u32 = 0x0000_FF00;
const BLUE: u32 = 0x00FF_0000;

/// A face whose line has 0.9em above the baseline and 0.2em below it, and whose
/// characters are half an em wide, so that no test needs an installed font.
const TEST_METRICS: text::Metrics = text::Metrics {
    line: |_| Some((0.9, 0.2)),
    advances: |_, _, text| Some(vec![0.5; text.chars().count()]),
    has_symbol: |_, _| true,
};

#[derive(Clone, Default)]
struct Wmf {
    placeable: Option<([i16; 4], u16)>,
    records: Vec<u8>,
}

impl Wmf {
    /// Without a placeable header, in a window of `width` by `height`.
    fn new(width: i16, height: i16) -> Self {
        Self::default().words(META_SET_WINDOW_EXT, &[height, width])
    }

    /// 1000 units wide and high, at 1000 units to the inch.
    fn inch() -> Self {
        Self {
            placeable: Some(([0, 0, 1000, 1000], 1000)),
            ..Self::new(1000, 1000)
        }
    }

    fn record(mut self, record_type: u16, body: &[u8]) -> Self {
        let words: u32 = 3 + body.len().div_ceil(2) as u32;
        self.records.extend(words.to_le_bytes());
        self.records.extend(record_type.to_le_bytes());
        self.records.extend(body);
        if !body.len().is_multiple_of(2) {
            self.records.push(0);
        }
        self
    }

    fn words(self, record_type: u16, words: &[i16]) -> Self {
        self.record(record_type, &bytes(words))
    }

    fn color(self, record_type: u16, color: u32) -> Self {
        self.record(record_type, &color.to_le_bytes())
    }

    fn select(self, slot: i16) -> Self {
        self.words(META_SELECT_OBJECT, &[slot])
    }

    fn pen(self, style: u16, width: i16, color: u32) -> Self {
        let mut body: Vec<u8> = bytes(&[style as i16, width, 0]);
        body.extend(color.to_le_bytes());
        self.record(META_CREATE_PEN_INDIRECT, &body)
    }

    fn brush(self, style: u16, color: u32, hatch: i16) -> Self {
        let mut body: Vec<u8> = bytes(&[style as i16]);
        body.extend(color.to_le_bytes());
        body.extend(bytes(&[hatch]));
        self.record(META_CREATE_BRUSH_INDIRECT, &body)
    }

    /// A pen of no color and a brush of `color`, in the first two slots.
    fn solid(self, color: u32) -> Self {
        self.pen(PS_NULL, 0, 0)
            .select(0)
            .brush(BS_SOLID, color, 0)
            .select(1)
    }

    fn rectangle(self, left: i16, top: i16, right: i16, bottom: i16) -> Self {
        self.words(META_RECTANGLE, &[bottom, right, top, left])
    }

    fn font(self, height: i16, escapement: i16, charset: u8, face: &[u8]) -> Self {
        let mut body: Vec<u8> = bytes(&[height, 0, escapement, escapement, 400]);
        body.extend([0, 0, 0, charset, 0, 0, 0, 0]);
        body.extend(face);
        body.push(0);
        self.record(META_CREATE_FONT_INDIRECT, &body)
    }

    fn text(self, x: i16, y: i16, text: &[u8]) -> Self {
        self.ext_text(x, y, text, 0, None, &[])
    }

    fn ext_text(
        self,
        x: i16,
        y: i16,
        text: &[u8],
        options: i16,
        rect: Option<[i16; 4]>,
        advances: &[i16],
    ) -> Self {
        let mut body: Vec<u8> = bytes(&[y, x, text.len() as i16, options]);
        body.extend(bytes(rect.as_ref().map_or(&[][..], |rect| rect)));
        body.extend(text);
        if !text.len().is_multiple_of(2) {
            body.push(0);
        }
        body.extend(bytes(advances));
        self.record(META_EXT_TEXT_OUT, &body)
    }

    /// `META_DIBSTRETCHBLT` of a whole `dib` of `size` pixels to `[x, y, w, h]`.
    fn stretch(self, operation: u32, to: [i16; 4], size: (i16, i16), dib: &[u8]) -> Self {
        let mut body: Vec<u8> = operation.to_le_bytes().to_vec();
        body.extend(bytes(&[size.1, size.0, 0, 0, to[3], to[2], to[1], to[0]]));
        body.extend(dib);
        self.record(META_DIB_STRETCH_BLT, &body)
    }

    fn data(&self) -> Vec<u8> {
        let mut data: Vec<u8> = Vec::new();
        if let Some((bounds, units_per_inch)) = self.placeable {
            data.extend(PLACEABLE_KEY.to_le_bytes());
            data.extend(bytes(&[0]));
            data.extend(bytes(&bounds));
            data.extend(units_per_inch.to_le_bytes());
            data.extend([0; 6]);
        }
        data.extend(bytes(&[1, 9, 0x0300, 0, 0, 0, 0, 0, 0]));
        data.extend(&self.records);
        data.extend(bytes(&[3, 0, 0]));
        data
    }

    fn svg(&self) -> String {
        svg(&self.data()).expect("the picture should show something")
    }

    fn elements(&self) -> Vec<Element> {
        elements(&self.svg())
    }

    /// The only element that `name` stands for.
    fn only(&self, name: &str) -> Element {
        let mut found: Vec<Element> = self.elements();
        found.retain(|element| element.name == name);
        assert_eq!(found.len(), 1, "<{name}> in {}", self.svg());
        found.remove(0)
    }
}

fn bytes(words: &[i16]) -> Vec<u8> {
    words.iter().flat_map(|word| word.to_le_bytes()).collect()
}

fn svg(data: &[u8]) -> Option<String> {
    convert(data, TEST_METRICS).map(|svg| String::from_utf8(svg).expect("SVG is text"))
}

struct Element {
    name: String,
    attributes: HashMap<String, String>,
    text: String,
}

impl Element {
    fn get(&self, name: &str) -> &str {
        self.attributes.get(name).map_or("", String::as_str)
    }

    fn number(&self, name: &str) -> f64 {
        self.get(name).parse().expect("a number")
    }

    /// `[x, y, width, height]`.
    fn place(&self) -> [f64; 4] {
        ["x", "y", "width", "height"].map(|name| self.number(name))
    }
}

/// Every element in document order; the text of a `<tspan>` is its own.
fn elements(svg: &str) -> Vec<Element> {
    let mut reader = Reader::from_str(svg);
    let mut found: Vec<Element> = Vec::new();
    loop {
        match reader.read_event().expect("the SVG should be well-formed") {
            Event::Start(element) | Event::Empty(element) => found.push(Element {
                name: String::from_utf8_lossy(element.name().as_ref()).into_owned(),
                attributes: element
                    .attributes()
                    .map(|attribute| {
                        let attribute = attribute.expect("a valid attribute");
                        (
                            String::from_utf8_lossy(attribute.key.as_ref()).into_owned(),
                            attribute
                                .normalized_value(OOXML_XML_VERSION)
                                .expect("a valid value")
                                .into_owned(),
                        )
                    })
                    .collect(),
                text: String::new(),
            }),
            Event::Text(text) => {
                // Between elements stand line ends.
                let text = text.decode().expect("text");
                if text.contains('\n') {
                    continue;
                }
                if let Some(element) = found.last_mut() {
                    element.text.push_str(&text);
                }
            }
            Event::Eof => return found,
            _ => {}
        }
    }
}

/// The width of a bitmap and its pixels as `[red, green, blue, alpha]`, from the
/// address of an `<image>`.
fn pixels(image: &Element) -> (u32, Vec<[u8; 4]>) {
    let base64: &str = image
        .get("href")
        .strip_prefix("data:image/png;base64,")
        .expect("a PNG");
    let mut png: Vec<u8> = Vec::new();
    let (mut bits, mut count): (u32, u32) = (0, 0);
    for character in base64.trim_end_matches('=').bytes() {
        let value: u8 = match character {
            b'A'..=b'Z' => character - b'A',
            b'a'..=b'z' => character - b'a' + 26,
            b'0'..=b'9' => character - b'0' + 52,
            b'+' => 62,
            _ => 63,
        };
        bits = bits << 6 | u32::from(value);
        count += 6;
        if count >= 8 {
            count -= 8;
            png.push((bits >> count) as u8);
        }
    }
    let image = image::load_from_memory(&png)
        .expect("a valid PNG")
        .to_rgba8();
    (image.width(), image.pixels().map(|pixel| pixel.0).collect())
}

const R: [u8; 4] = [255, 0, 0, 255];
const G: [u8; 4] = [0, 255, 0, 255];
const B: [u8; 4] = [0, 0, 255, 255];
const W: [u8; 4] = [255; 4];
const K: [u8; 4] = [0, 0, 0, 255];
const CLEAR: [u8; 4] = [0; 4];

/// A DIB with a header of 40 bytes. `bits` has the rows as the file has them.
fn dib(size: (i32, i32), bit_count: u16, compression: u32, extra: &[u32], bits: &[u8]) -> Vec<u8> {
    let mut dib: Vec<u8> = 40u32.to_le_bytes().to_vec();
    dib.extend(size.0.to_le_bytes());
    dib.extend(size.1.to_le_bytes());
    dib.extend(1u16.to_le_bytes());
    dib.extend(bit_count.to_le_bytes());
    dib.extend(compression.to_le_bytes());
    dib.extend([0; 12]);
    let colors: u32 = if bit_count <= 8 {
        extra.len() as u32
    } else {
        0
    };
    dib.extend(colors.to_le_bytes());
    dib.extend([0; 4]);
    dib.extend(extra.iter().flat_map(|value| value.to_le_bytes()));
    dib.extend(bits);
    dib
}

/// Palette entries, which have blue in the lowest byte.
const PALETTE: [u32; 4] = [0x00FF_0000, 0x0000_FF00, 0x0000_00FF, 0x00FF_FFFF];
const BLACK_AND_WHITE: [u32; 2] = [0, 0x00FF_FFFF];

/// Red and green over blue and white, with the lower row first in the file.
fn four_colors() -> Vec<u8> {
    dib(
        (2, 2),
        24,
        BI_RGB,
        &[],
        &[
            255, 0, 0, 255, 255, 255, 0, 0, // blue, white
            0, 0, 255, 0, 255, 0, 0, 0, // red, green
        ],
    )
}

const BI_RGB: u32 = 0;

#[test]
fn converts_placeable_wmf_polygon_to_svg() {
    let wmf = Wmf {
        placeable: Some(([-10, -20, 90, 80], 1440)),
        ..Wmf::new(100, -100)
    }
    .words(META_SET_WINDOW_ORG, &[80, -10])
    .solid(0x0033_2211)
    .words(META_POLYGON, &[3, 0, 0, 30, 0, 15, 40]);

    assert_eq!(wmf.only("svg").get("viewBox"), "0 0 100 100");
    let polygon = wmf.only("path");
    assert_eq!(polygon.get("d"), "M10 80L40 80L25 40Z");
    assert_eq!(polygon.get("fill"), "#112233");
    assert_eq!(polygon.get("stroke"), "");
}

#[test]
fn rejects_non_wmf_data() {
    assert!(convert_wmf_to_svg(b"not a metafile").is_none());
    assert!(convert_wmf_to_svg(&[]).is_none());
    assert!(convert_wmf_to_svg(&PLACEABLE_KEY.to_le_bytes()).is_none());
}

#[test]
fn a_picture_that_paints_nothing_is_no_picture() {
    assert!(svg(&Wmf::inch().data()).is_none());
}

#[test]
fn the_window_fills_the_picture_whatever_the_bounding_box_says() {
    let draw = |placeable: Option<([i16; 4], u16)>| {
        Wmf {
            placeable,
            ..Wmf::new(200, 100)
        }
        .words(META_SET_WINDOW_ORG, &[50, 100])
        .solid(RED)
        .rectangle(100, 50, 200, 100)
    };

    // The same window with no box, one of its shape elsewhere, and one twice as
    // high, which gives the picture its natural shape.
    for (placeable, view_box, path) in [
        (None, "0 0 200 100", "M0 0L100 0L100 50L0 50Z"),
        (
            Some(([7, 7, 27, 17], 72)),
            "0 0 200 100",
            "M0 0L100 0L100 50L0 50Z",
        ),
        (
            Some(([0, 0, 300, 300], 72)),
            "0 0 200 200",
            "M0 0L100 0L100 100L0 100Z",
        ),
    ] {
        let wmf = draw(placeable);
        assert_eq!(wmf.only("svg").get("viewBox"), view_box);
        assert_eq!(wmf.only("path").get("d"), path);
    }
}

#[test]
fn the_bounding_box_is_the_window_of_a_picture_that_sets_none() {
    let draw = |records: Wmf| {
        Wmf {
            placeable: Some(([100, 200, 300, 300], 200)),
            ..records
        }
        .solid(RED)
        .rectangle(150, 250, 200, 300)
        .only("path")
        .get("d")
        .to_string()
    };

    assert_eq!(draw(Wmf::default()), "M50 50L100 50L100 100L50 100Z");
    // The origin is at zero for a window that has only a size.
    assert_eq!(
        draw(Wmf::new(200, 100)),
        "M150 250L200 250L200 300L150 300Z"
    );
}

#[test]
fn a_later_window_fills_the_same_picture() {
    let wmf = Wmf::inch()
        .solid(RED)
        .rectangle(0, 0, 500, 500)
        .record(META_SAVE_DC, &[])
        .words(META_SET_WINDOW_EXT, &[10, 10])
        .rectangle(0, 0, 5, 5)
        .words(META_RESTORE_DC, &[-1])
        .rectangle(0, 0, 500, 500);

    let paths: Vec<String> = wmf
        .elements()
        .iter()
        .filter(|element| element.name == "path")
        .map(|element| element.get("d").to_string())
        .collect();
    assert_eq!(paths, ["M0 0L500 0L500 500L0 500Z"; 3]);
}

#[test]
fn offsets_and_scales_move_the_window() {
    let wmf = Wmf::inch()
        .words(META_OFFSET_WINDOW_ORG, &[20, 10])
        // Half of the height and twice the width.
        .words(META_SCALE_WINDOW_EXT, &[2, 1, 1, 2])
        .solid(RED)
        .rectangle(10, 20, 110, 120);

    // The first window that is drawn in has 2000 by 500 units.
    assert_eq!(wmf.only("svg").get("viewBox"), "0 0 2000 2000");
    assert_eq!(wmf.only("path").get("d"), "M0 0L100 0L100 400L0 400Z");
}

#[test]
fn a_viewport_counts_in_device_pixels() {
    // One inch has 96 of them.
    let wmf = Wmf::inch()
        .words(META_SET_VIEWPORT_EXT, &[48, 48])
        .words(META_SET_VIEWPORT_ORG, &[24, 48])
        .solid(RED)
        .rectangle(0, 0, 1000, 1000);
    assert_eq!(
        wmf.only("path").get("d"),
        "M500 250L1000 250L1000 750L500 750Z"
    );

    let text_mode = Wmf::inch()
        .words(META_SET_MAP_MODE, &[MM_TEXT as i16])
        .solid(RED)
        .rectangle(0, 0, 48, 96);
    assert_eq!(
        text_mode.only("path").get("d"),
        "M0 0L500 0L500 1000L0 1000Z"
    );
}

#[test]
fn a_viewport_is_the_size_of_a_picture_without_a_header() {
    for viewport in [[100, 100], [-100, 100], [4000, 4000]] {
        let wmf = Wmf::new(1000, 1000)
            .words(META_SET_VIEWPORT_EXT, &viewport)
            .words(META_SET_VIEWPORT_ORG, &[(-viewport[0]).max(0), 0])
            .solid(RED)
            .rectangle(0, 0, 1000, 1000);
        assert_eq!(wmf.only("svg").get("viewBox"), "0 0 1000 1000");
        assert_eq!(wmf.only("path").get("d"), "M0 0L1000 0L1000 1000L0 1000Z");
    }
}

#[test]
fn a_picture_without_any_size_is_as_large_as_its_drawing() {
    let wmf = Wmf::default().solid(RED).rectangle(10, 20, 40, 60);

    assert_eq!(wmf.only("svg").get("viewBox"), "10 20 30 40");
}

#[test]
fn draws_the_shapes_that_gdi_has() {
    let shapes: [(u16, &[i16], &str); 9] = [
        (
            META_RECTANGLE,
            &[40, 30, 20, 10],
            "M10 20L30 20L30 40L10 40Z",
        ),
        (
            META_ELLIPSE,
            &[40, 30, 20, 10],
            "M20 20L20 20A10 10 0 0 1 30 30L30 30A10 10 0 0 1 20 40L20 40A10 10 0 0 1 10 30\
             L10 30A10 10 0 0 1 20 20Z",
        ),
        (
            META_ROUND_RECT,
            &[4, 8, 40, 30, 20, 10],
            "M14 20L26 20A4 2 0 0 1 30 22L30 38A4 2 0 0 1 26 40L14 40A4 2 0 0 1 10 38\
             L10 22A4 2 0 0 1 14 20Z",
        ),
        // From the right to the top, against the clock.
        (
            META_ARC,
            &[0, 20, 30, 90, 40, 30, 20, 10],
            "M30 30A10 10 0 0 0 27.071 22.929A10 10 0 0 0 20 20",
        ),
        (
            META_PIE,
            &[0, 20, 30, 90, 40, 30, 20, 10],
            "M30 30A10 10 0 0 0 27.071 22.929A10 10 0 0 0 20 20L20 30Z",
        ),
        // From the top to the right, which is three quarters.
        (
            META_CHORD,
            &[30, 90, 0, 20, 40, 30, 20, 10],
            "M20 20A10 10 0 0 0 12.929 37.071A10 10 0 0 0 30 30Z",
        ),
        // The same ray twice is a full turn.
        (
            META_ARC,
            &[30, 90, 30, 90, 40, 30, 20, 10],
            "M30 30A10 10 0 0 0 10 30A10 10 0 0 0 30 30",
        ),
        (META_POLYLINE, &[3, 1, 2, 3, 4, 5, 6], "M1 2L3 4L5 6"),
        (
            META_POLY_POLYGON,
            &[2, 3, 2, 0, 0, 9, 0, 9, 9, 2, 3, 4, 5],
            "M0 0L9 0L9 9ZM2 3L4 5Z",
        ),
    ];
    for (record_type, body, path) in shapes {
        let shape = Wmf::new(100, 100).words(record_type, body).only("path");
        assert_eq!(shape.get("d"), path);
        let is_open: bool = matches!(record_type, META_ARC | META_POLYLINE);
        // GDI starts with a white brush and a black pen.
        assert_eq!(shape.get("fill"), if is_open { "none" } else { "#ffffff" });
        assert_eq!(shape.get("stroke"), "#000000");
        assert_eq!(shape.get("stroke-width"), "1");
    }
}

#[test]
fn a_polygon_that_is_cut_short_leaves_out_only_itself() {
    let wmf = Wmf::new(100, 100)
        .words(META_POLYGON, &[30_000, 1, 1, 2, 2])
        .words(META_POLY_POLYGON, &[-1, 3])
        .words(META_POLY_POLYGON, &[2, 1, 2, 7, 7, 1, 2, 3, 4]);

    // A polygon of one point has no shape, and the one after it stays.
    assert_eq!(wmf.only("path").get("d"), "M1 2L3 4Z");
}

#[test]
fn a_line_starts_where_the_last_one_ended() {
    let wmf = Wmf::new(100, 100)
        .words(META_MOVE_TO, &[2, 1])
        .words(META_LINE_TO, &[4, 3])
        .words(META_LINE_TO, &[6, 5]);

    let lines: Vec<String> = wmf
        .elements()
        .iter()
        .filter(|element| element.name == "path")
        .map(|element| element.get("d").to_string())
        .collect();
    assert_eq!(lines, ["M1 2L3 4", "M3 4L5 6"]);
}

#[test]
fn pens_have_their_width_and_dashes() {
    let line = |base: Wmf, style: u16, width: i16| {
        base.pen(style, width, BLUE)
            .select(0)
            .words(META_LINE_TO, &[0, 900])
            .only("path")
    };
    for (style, dashes) in [
        (0, ""),
        (1, "30 10"),
        (2, "10 10"),
        (3, "30 10 10 10"),
        (4, "30 10 10 10 10 10"),
        (PS_NULL, ""),
    ] {
        let line = line(Wmf::inch(), style, 10);
        assert_eq!(line.get("stroke-dasharray"), dashes);
        let has_pen: bool = style != PS_NULL;
        assert_eq!(line.get("stroke"), if has_pen { "#0000ff" } else { "" });
        assert_eq!(line.get("stroke-width"), if has_pen { "10" } else { "" });
    }

    // 0.14pt of an inch with 1000 units, or a pixel of a picture with only those.
    for width in [0, 1] {
        assert_eq!(line(Wmf::inch(), 0, width).get("stroke-width"), "1.944");
        assert_eq!(
            line(Wmf::new(1000, 1000), 0, width).get("stroke-width"),
            "1"
        );
    }
}

#[test]
fn a_pen_inside_the_frame_makes_the_shape_smaller() {
    let wmf = Wmf::inch()
        .pen(PS_INSIDE_FRAME, 20, BLUE)
        .select(0)
        .rectangle(100, 100, 300, 300);

    assert_eq!(
        wmf.only("path").get("d"),
        "M110 110L290 110L290 290L110 290Z"
    );
}

#[test]
fn a_polygon_that_crosses_itself_fills_by_its_mode() {
    let fill = |mode: Option<i16>| {
        let wmf = mode.map_or(Wmf::new(9, 9), |mode| {
            Wmf::new(9, 9).words(META_SET_POLY_FILL_MODE, &[mode])
        });
        wmf.words(META_POLYGON, &[3, 0, 0, 9, 0, 9, 9])
            .only("path")
            .get("fill-rule")
            .to_string()
    };

    assert_eq!(fill(None), "evenodd");
    assert_eq!(fill(Some(1)), "evenodd");
    assert_eq!(fill(Some(2)), "");
}

#[test]
fn brushes_can_be_empty_or_have_a_pattern() {
    let empty = Wmf::inch()
        .brush(BS_NULL, 0, 0)
        .select(0)
        .rectangle(0, 0, 9, 9);
    assert_eq!(empty.only("path").get("fill"), "none");

    let hatched = Wmf::inch()
        .color(META_SET_BK_COLOR, GREEN)
        .brush(BS_HATCHED, RED, 0)
        .select(0)
        .pen(PS_NULL, 0, 0)
        .select(1)
        .words(META_PAT_BLT, &[0x21, 0xF0, 100, 200, 10, 20]);
    let rectangle = hatched
        .elements()
        .into_iter()
        .rfind(|element| element.name == "rect")
        .expect("the filled rectangle");
    assert_eq!(rectangle.place(), [20.0, 10.0, 200.0, 100.0]);
    assert_eq!(rectangle.get("fill"), "url(#wmf-pattern-0)");
    // Eight pixels of 1/96 inch.
    assert_eq!(hatched.only("pattern").get("width"), "83.333");
    let lines = hatched.only("path");
    assert_eq!(lines.get("d"), "M0 41.667H83.333");
    assert_eq!(lines.get("stroke"), "#ff0000");
    assert!(hatched.svg().contains("height=\"83.333\" fill=\"#00ff00\""));

    // The background shows only where it is opaque.
    let transparent = Wmf::inch()
        .words(META_SET_BK_MODE, &[TRANSPARENT as i16])
        .brush(BS_HATCHED, RED, 5)
        .select(0)
        .rectangle(0, 0, 9, 9)
        .rectangle(0, 0, 9, 9);
    assert!(!transparent.svg().contains("<rect"));
    transparent.only("pattern");
}

#[test]
fn a_pattern_brush_tiles_its_bitmap_in_the_colors_of_the_text() {
    let mut body: Vec<u8> = bytes(&[3, 0]);
    body.extend(dib(
        (2, 1),
        1,
        BI_RGB,
        &BLACK_AND_WHITE,
        &[0b0100_0000, 0, 0, 0],
    ));
    let wmf = Wmf::new(96, 96)
        .color(META_SET_TEXT_COLOR, RED)
        .color(META_SET_BK_COLOR, GREEN)
        .record(META_DIB_CREATE_PATTERN_BRUSH, &body)
        .select(0)
        .rectangle(0, 0, 90, 90);

    let pattern = wmf.only("pattern");
    assert_eq!((pattern.get("width"), pattern.get("height")), ("2", "1"));
    assert_eq!(pixels(&wmf.only("image")), (2, vec![R, G]));
}

#[test]
fn pattern_blits_follow_their_operation() {
    let fill = |operation: u32| {
        let mut body: Vec<u8> = operation.to_le_bytes().to_vec();
        body.extend(bytes(&[-10, -20, 50, 60]));
        let rectangle = Wmf::inch()
            .solid(RED)
            .record(META_PAT_BLT, &body)
            .only("rect");
        assert_eq!(rectangle.place(), [40.0, 40.0, 20.0, 10.0]);
        rectangle.get("fill").to_string()
    };

    assert_eq!(fill(PATCOPY), "#ff0000");
    assert_eq!(fill(BLACKNESS), "#000000");
    assert_eq!(fill(0x00FF_0062), "#ffffff");
}

#[test]
fn a_new_object_takes_the_first_free_slot() {
    let wmf = Wmf::new(100, 100)
        .solid(RED)
        .brush(BS_SOLID, GREEN, 0)
        .words(META_DELETE_OBJECT, &[1])
        // A deleted object stays in use until another one is selected.
        .rectangle(0, 0, 1, 1)
        .select(1)
        .select(77)
        .rectangle(0, 0, 2, 2)
        .brush(BS_SOLID, BLUE, 0)
        .select(1)
        .rectangle(0, 0, 3, 3)
        .select(2)
        .rectangle(0, 0, 4, 4);

    let fills: Vec<String> = wmf
        .elements()
        .iter()
        .filter(|element| element.name == "path")
        .map(|element| element.get("fill").to_string())
        .collect();
    assert_eq!(fills, ["#ff0000", "#ff0000", "#0000ff", "#00ff00"]);
}

#[test]
fn an_object_that_is_not_read_has_a_slot() {
    let wmf = Wmf::new(100, 100)
        .words(META_CREATE_PALETTE, &[0x300, 0])
        .words(META_CREATE_REGION, &[])
        .words(META_CREATE_PATTERN_BRUSH, &[1])
        .record(META_DIB_CREATE_PATTERN_BRUSH, &[3, 0])
        .brush(BS_SOLID, GREEN, 0)
        .select(4)
        .select(0)
        .rectangle(0, 0, 1, 1);

    assert_eq!(wmf.only("path").get("fill"), "#00ff00");
}

#[test]
fn a_restored_state_has_its_pen_and_brush_again() {
    let wmf = Wmf::new(100, 100)
        .solid(RED)
        .record(META_SAVE_DC, &[])
        .brush(BS_SOLID, GREEN, 0)
        .select(2)
        .record(META_SAVE_DC, &[])
        .brush(BS_SOLID, BLUE, 0)
        .select(3)
        .rectangle(0, 0, 1, 1)
        // The level before the last, then one that does not exist.
        .words(META_RESTORE_DC, &[-2])
        .words(META_RESTORE_DC, &[-9])
        .rectangle(0, 0, 2, 2)
        .record(META_SAVE_DC, &[])
        .select(3)
        .record(META_SAVE_DC, &[])
        .words(META_RESTORE_DC, &[1])
        .rectangle(0, 0, 3, 3);

    let fills: Vec<String> = wmf
        .elements()
        .iter()
        .filter(|element| element.name == "path")
        .map(|element| element.get("fill").to_string())
        .collect();
    assert_eq!(fills, ["#0000ff", "#ff0000", "#ff0000"]);
}

#[test]
fn mixing_modes_that_need_no_color_below_are_followed() {
    let fill = |mode: u16| {
        Wmf::new(100, 100)
            .solid(RED)
            .words(META_SET_ROP2, &[mode as i16])
            .rectangle(0, 0, 1, 1)
            .words(META_SET_ROP2, &[13])
            .brush(BS_NULL, 0, 0)
            .select(2)
            .rectangle(0, 0, 1, 1)
            .elements()
            .iter()
            .find(|element| element.name == "path")
            .map(|element| element.get("fill").to_string())
    };

    assert_eq!(fill(13).as_deref(), Some("#ff0000"));
    assert_eq!(fill(R2_BLACK).as_deref(), Some("#000000"));
    assert_eq!(fill(R2_WHITE).as_deref(), Some("#ffffff"));
    assert_eq!(fill(R2_NOP).as_deref(), Some("none"));
}

#[test]
fn a_clip_holds_until_it_is_restored_or_ended() {
    let wmf = Wmf::new(100, 100)
        .solid(RED)
        .record(META_SAVE_DC, &[])
        .words(META_INTERSECT_CLIP_RECT, &[80, 80, 20, 20])
        .words(META_INTERSECT_CLIP_RECT, &[90, 90, 40, 10])
        .words(META_OFFSET_CLIP_REGION, &[1, 2])
        .rectangle(0, 0, 100, 100)
        .words(META_EXCLUDE_CLIP_RECT, &[60, 60, 50, 50])
        .rectangle(0, 0, 100, 100)
        .words(META_SELECT_CLIP_REGION, &[0])
        .rectangle(0, 0, 100, 100)
        .words(META_INTERSECT_CLIP_RECT, &[1, 1, 0, 0])
        .words(META_RESTORE_DC, &[-1])
        .rectangle(0, 0, 100, 100);

    let all = "M0 0L100 0L100 100L0 100Z";
    let outside = "M-1000000 -1000000L1000000 -1000000L1000000 1000000L-1000000 1000000Z";
    let clip = "M22 41L82 41L82 81L22 81Z";
    let hole = format!("{outside}M50 50L60 50L60 60L50 60Z");
    let expected: [(&str, &str, &str); 11] = [
        ("clipPath", "id", "wmf-clip-0"),
        ("path", "d", clip),
        ("g", "clip-path", "url(#wmf-clip-0)"),
        ("path", "d", all),
        ("clipPath", "id", "wmf-clip-1"),
        ("path", "d", clip),
        ("clipPath", "clip-path", "url(#wmf-clip-1)"),
        ("path", "d", &hole),
        ("g", "clip-path", "url(#wmf-clip-2)"),
        ("path", "d", all),
        ("path", "d", all),
    ];
    let elements = wmf.elements();
    for (element, (name, attribute, value)) in elements[1..].iter().zip(expected) {
        assert_eq!(
            (element.name.as_str(), element.get(attribute)),
            (name, value)
        );
    }
    assert_eq!(elements.len(), 1 + expected.len() + 1);
    // The last two are outside of any group.
    let svg = wmf.svg();
    assert_eq!(svg.matches("<g ").count(), svg.matches("</g>").count());
    assert!(!svg[svg.rfind("</g>").expect("a group")..].contains("clip"));
}

#[test]
fn a_clip_without_area_hides_everything() {
    let wmf = Wmf::new(100, 100)
        .words(META_INTERSECT_CLIP_RECT, &[10, 10, 0, 0])
        .words(META_INTERSECT_CLIP_RECT, &[90, 90, 50, 50])
        .rectangle(0, 0, 100, 100);

    assert!(svg(&wmf.data()).is_none());
}

#[test]
fn a_bitmap_record_shows_its_picture() {
    // The picture of a scanned page: one record in a file without a placeable
    // header, as in the public document that issue #2981 names.
    let wmf = Wmf::new(761, 83).stretch(SRCCOPY, [0, 0, 761, 83], (2, 2), &four_colors());

    let image = wmf.only("image");
    assert_eq!(wmf.only("svg").get("viewBox"), "0 0 761 83");
    assert_eq!(image.place(), [0.0, 0.0, 761.0, 83.0]);
    assert_eq!(image.get("preserveAspectRatio"), "none");
    assert_eq!(pixels(&image), (2, vec![R, G, B, W]));
}

#[test]
fn reads_every_depth_of_a_bitmap() {
    let one_row = |bit_count, compression, extra: &[u32], bits: &[u8]| {
        dib((4, 1), bit_count, compression, extra, bits)
    };
    let rgb555: Vec<u8> = [0x7C00u16, 0x03E0, 0x001F, 0x7FFF]
        .iter()
        .flat_map(|pixel| pixel.to_le_bytes())
        .collect();
    let rgb565: Vec<u8> = [0xF800u16, 0x07E0, 0x001F, 0xFFFF]
        .iter()
        .flat_map(|pixel| pixel.to_le_bytes())
        .collect();
    let rgb888: [u8; 16] = [0, 0, 255, 9, 0, 255, 0, 9, 255, 0, 0, 9, 255, 255, 255, 9];
    // A header of 12 bytes has colors of three bytes.
    let mut core: Vec<u8> = 12u32.to_le_bytes().to_vec();
    core.extend(bytes(&[4, 1, 1, 4]));
    for color in PALETTE.iter().chain([&0; 12]) {
        core.extend(&color.to_le_bytes()[..3]);
    }
    core.extend([0x01, 0x23, 0, 0]);

    for bitmap in [
        one_row(4, BI_RGB, &PALETTE, &[0x01, 0x23, 0, 0]),
        one_row(8, BI_RGB, &PALETTE, &[0, 1, 2, 3]),
        one_row(16, BI_RGB, &[], &rgb555),
        one_row(16, 3, &[0xF800, 0x07E0, 0x001F], &rgb565),
        one_row(32, BI_RGB, &[], &rgb888),
        one_row(32, 3, &[0x00FF_0000, 0xFF00, 0xFF], &rgb888),
        // A run, a literal with its padding, a line end and the end.
        one_row(8, 1, &PALETTE, &[1, 0, 0, 3, 1, 2, 3, 0, 0, 0, 0, 1]),
        one_row(4, 2, &PALETTE, &[1, 0x00, 0, 3, 0x12, 0x30, 0, 1]),
        core,
    ] {
        let image = Wmf::new(9, 9)
            .stretch(SRCCOPY, [0, 0, 9, 9], (4, 1), &bitmap)
            .only("image");
        assert_eq!(pixels(&image), (4, vec![R, G, B, W]), "{bitmap:02x?}");
    }

    let one_bit = dib((4, 1), 1, BI_RGB, &PALETTE[..2], &[0b0110_0000, 0, 0, 0]);
    let image = Wmf::new(9, 9)
        .stretch(SRCCOPY, [0, 0, 9, 9], (4, 1), &one_bit)
        .only("image");
    assert_eq!(pixels(&image), (4, vec![R, G, G, R]));
}

#[test]
fn rows_can_start_at_the_top() {
    let mut top_down: Vec<u8> = four_colors();
    top_down[8..12].copy_from_slice(&(-2i32).to_le_bytes());
    let image = Wmf::new(9, 9)
        .stretch(SRCCOPY, [0, 0, 9, 9], (2, 2), &top_down)
        .only("image");

    assert_eq!(pixels(&image), (2, vec![B, W, R, G]));
}

#[test]
fn run_lengths_can_leave_pixels_out() {
    // One pixel, a step of one to the right and one up, and one more pixel.
    let bitmap = dib(
        (3, 2),
        8,
        1,
        &PALETTE,
        &[1, 0, 0, 2, 1, 1, 1, 1, 200, 2, 0, 0, 9, 9],
    );
    let image = Wmf::new(9, 9)
        .stretch(SRCCOPY, [0, 0, 9, 9], (3, 2), &bitmap)
        .only("image");

    assert_eq!(pixels(&image), (3, vec![CLEAR, CLEAR, G, R, CLEAR, CLEAR]));
}

#[test]
fn a_mask_makes_a_picture_transparent() {
    let colors = |values: [u32; 4]| -> Vec<u8> {
        let bits: Vec<u8> = values
            .iter()
            .flat_map(|value| value.to_le_bytes())
            .collect();
        dib((4, 1), 32, BI_RGB, &[], &bits)
    };
    // White in the mask is where the picture leaves the paper.
    let mask = dib((4, 1), 1, BI_RGB, &BLACK_AND_WHITE, &[0b0011_0000, 0, 0, 0]);
    let red = 0x00FF_0000;
    let black_around = colors([red, 0, 0, 0]);
    let white_around = colors([red, 0, 0x00FF_FFFF, 0x00FF_FFFF]);
    let passes: [&[(u32, &[u8])]; 3] = [
        &[(SRCAND, &mask), (SRCPAINT, &black_around)],
        &[(SRCAND, &mask), (SRCINVERT, &black_around)],
        &[
            (SRCINVERT, &white_around),
            (SRCAND, &mask),
            (SRCINVERT, &white_around),
        ],
    ];
    for passes in passes {
        let wmf = passes.iter().fold(Wmf::new(9, 9), |wmf, (operation, dib)| {
            wmf.stretch(*operation, [1, 2, 4, 4], (4, 1), dib)
        });
        let image = wmf.only("image");
        assert_eq!(image.place(), [1.0, 2.0, 4.0, 4.0]);
        assert_eq!(pixels(&image), (4, vec![R, K, CLEAR, CLEAR]));
    }

    // A mask alone is black where it is black.
    let alone = Wmf::new(9, 9).stretch(SRCAND, [1, 2, 4, 4], (4, 1), &mask);
    assert_eq!(pixels(&alone.only("image")), (4, vec![K, K, CLEAR, CLEAR]));
}

#[test]
fn passes_over_different_places_stay_apart() {
    let wmf = Wmf::new(9, 9)
        .stretch(SRCCOPY, [0, 0, 4, 4], (2, 2), &four_colors())
        .stretch(SRCCOPY, [4, 0, 4, 4], (2, 2), &four_colors())
        .rectangle(0, 0, 1, 1)
        .stretch(SRCCOPY, [4, 0, 4, 4], (2, 2), &four_colors());

    let names: Vec<String> = wmf
        .elements()
        .into_iter()
        .map(|element| element.name)
        .collect();
    assert_eq!(names, ["svg", "image", "image", "path", "image"]);
}

#[test]
fn a_bitmap_turns_with_its_size_and_its_axis() {
    let place = [1.0, 2.0, 4.0, 4.0];
    let mirrored = Wmf::new(9, 9).stretch(SRCCOPY, [5, 2, -4, 4], (2, 2), &four_colors());
    let backwards = Wmf::new(9, 9).stretch(SRCCOPY, [1, 2, 4, 4], (2, 2), &four_colors());
    // An axis that runs up, with and without a height that undoes it.
    let upwards = |to: [i16; 4]| {
        Wmf::new(9, -9).words(META_SET_WINDOW_ORG, &[9, 0]).stretch(
            SRCCOPY,
            to,
            (2, 2),
            &four_colors(),
        )
    };
    for (wmf, expected) in [
        (backwards, vec![R, G, B, W]),
        (mirrored, vec![G, R, W, B]),
        (upwards([1, 3, 4, 4]), vec![B, W, R, G]),
        (upwards([1, 7, 4, -4]), vec![R, G, B, W]),
    ] {
        let image = wmf.only("image");
        assert_eq!(image.place(), place);
        assert_eq!(pixels(&image), (2, expected));
    }
}

/// Four rows of one pixel: red, green, blue and white from the top.
fn four_rows() -> Vec<u8> {
    dib(
        (1, 4),
        8,
        BI_RGB,
        &PALETTE,
        &[3, 0, 0, 0, 2, 0, 0, 0, 1, 0, 0, 0, 0, 0, 0, 0],
    )
}

#[test]
fn a_part_of_a_bitmap_counts_rows_from_the_top_or_the_bottom() {
    // One row at row 1.
    let mut from_top: Vec<u8> = SRCCOPY.to_le_bytes().to_vec();
    from_top.extend(bytes(&[1, 1, 1, 0, 9, 9, 0, 0]));
    from_top.extend(four_rows());
    let mut from_bottom: Vec<u8> = SRCCOPY.to_le_bytes().to_vec();
    from_bottom.extend(bytes(&[0, 1, 1, 1, 0, 9, 9, 0, 0]));
    from_bottom.extend(four_rows());
    let mut to_device: Vec<u8> = bytes(&[0, 4, 0, 1, 0, 1, 1, 0, 0]);
    to_device.extend(four_rows());

    for (record_type, body, expected) in [
        (META_DIB_STRETCH_BLT, from_top, G),
        (META_STRETCH_DIB, from_bottom, B),
        (META_SET_DIB_TO_DEV, to_device, B),
    ] {
        let image = Wmf::new(9, 9).record(record_type, &body).only("image");
        assert_eq!(pixels(&image), (1, vec![expected]));
    }
}

#[test]
fn a_block_transfer_paints_a_pixel_per_unit() {
    let blit = |source: [i16; 2], to: [i16; 4]| {
        let mut body: Vec<u8> = SRCCOPY.to_le_bytes().to_vec();
        body.extend(bytes(&[source[1], source[0], to[3], to[2], to[1], to[0]]));
        body.extend(four_colors());
        Wmf::new(9, 9).record(META_DIB_BIT_BLT, &body)
    };

    let whole = blit([0, 0], [1, 2, 2, 2]).only("image");
    assert_eq!(whole.place(), [1.0, 2.0, 2.0, 2.0]);
    // A place that is larger than the bitmap keeps the rest as it was.
    let larger = blit([1, 0], [1, 2, 6, 6]).only("image");
    assert_eq!(larger.place(), [1.0, 2.0, 1.0, 2.0]);
    assert_eq!(pixels(&larger), (1, vec![G, W]));
    // Nothing of the bitmap is there.
    assert!(svg(&blit([5, 5], [1, 2, 2, 2]).data()).is_none());
}

#[test]
fn a_block_transfer_without_a_bitmap_paints_the_brush() {
    for (record_type, source) in [
        (META_DIB_BIT_BLT, &[0i16, 0, 0][..]),
        (META_BIT_BLT, &[0, 0, 0]),
        (META_DIB_STRETCH_BLT, &[0, 0, 0, 0, 0]),
        (META_STRETCH_BLT, &[0, 0, 0, 0, 0]),
    ] {
        let mut body: Vec<u8> = PATCOPY.to_le_bytes().to_vec();
        body.extend(bytes(source));
        body.extend(bytes(&[4, 3, 2, 1]));
        let rectangle = Wmf::new(9, 9)
            .solid(RED)
            .record(record_type, &body)
            .only("rect");
        assert_eq!(rectangle.place(), [1.0, 2.0, 3.0, 4.0]);
        assert_eq!(rectangle.get("fill"), "#ff0000");
    }
}

#[test]
fn a_stencil_has_the_colors_of_the_text_in_a_device_context() {
    let stencil = |palette: &[u32]| dib((2, 1), 1, BI_RGB, palette, &[0b0100_0000, 0, 0, 0]);
    let colors = |wmf: Wmf| {
        wmf.color(META_SET_TEXT_COLOR, RED)
            .color(META_SET_BK_COLOR, GREEN)
    };
    let stretched = |palette: &[u32]| {
        pixels(
            &colors(Wmf::new(9, 9))
                .stretch(SRCCOPY, [0, 0, 9, 9], (2, 1), &stencil(palette))
                .only("image"),
        )
        .1
    };
    assert_eq!(stretched(&BLACK_AND_WHITE), [R, G]);
    // A palette of its own is not a stencil.
    assert_eq!(stretched(&[0x00FF_FFFF, 0]), [W, K]);

    // META_STRETCHDIB does not go through one.
    let mut body: Vec<u8> = SRCCOPY.to_le_bytes().to_vec();
    body.extend(bytes(&[0, 1, 2, 0, 0, 9, 9, 0, 0]));
    body.extend(stencil(&BLACK_AND_WHITE));
    let image = colors(Wmf::new(9, 9))
        .record(META_STRETCH_DIB, &body)
        .only("image");
    assert_eq!(pixels(&image).1, [K, W]);
}

#[test]
fn text_stands_where_its_alignment_says() {
    // 100 units high, so 90 above the baseline and 20 below it; 200 wide.
    let place = |align: i16| {
        let text = Wmf::inch()
            .words(META_SET_BK_MODE, &[TRANSPARENT as i16])
            .font(-100, 0, 0, b"Arial")
            .select(0)
            .words(META_SET_TEXT_ALIGN, &[align, 0])
            .text(500, 500, b"Hxg!")
            .only("text");
        assert_eq!(text.get("font-size"), "100");
        assert_eq!(text.text, "Hxg!");
        (text.number("x"), text.number("y"))
    };

    assert_eq!(place(0), (500.0, 590.0));
    assert_eq!(place(8), (500.0, 480.0));
    assert_eq!(place(24), (500.0, 500.0));
    assert_eq!(place(24 | 2), (300.0, 500.0));
    assert_eq!(place(24 | 6), (400.0, 500.0));
}

#[test]
fn a_font_height_above_zero_is_that_of_the_line() {
    let size = |height: i16| {
        Wmf::inch()
            .font(height, 0, 0, b"Arial")
            .select(0)
            .text(0, 0, b"Hxg")
            .only("text")
            .number("font-size")
    };

    assert_eq!(size(-110), 110.0);
    assert_eq!(size(110), 100.0);
    assert_eq!(size(0), 16.0);
}

#[test]
fn text_has_a_bold_font_until_one_is_selected() {
    let text = Wmf::inch().text(0, 0, b"Hxg").only("text");

    assert!(text.get("font-family").starts_with("'Arial'"));
    assert_eq!(text.get("font-weight"), "700");
    assert_eq!(text.get("fill"), "#000000");
}

#[test]
fn text_keeps_its_shape_in_a_stretched_or_turned_window() {
    let text = |window: [i16; 2], origin: i16| {
        Wmf {
            placeable: Some(([0, 0, 1000, 1000], 1000)),
            ..Wmf::new(window[0], window[1])
        }
        .words(META_SET_WINDOW_ORG, &[origin, 0])
        .words(META_SET_BK_MODE, &[TRANSPARENT as i16])
        .words(META_SET_TEXT_ALIGN, &[24, 0])
        .font(-100, 0, 0, b"Arial")
        .select(0)
        .text(100, 200, b"Hxg")
    };

    // The size follows the height of the window.
    let stretched = text([1000, 2000], 0);
    assert_eq!(stretched.only("text").number("font-size"), 50.0);
    assert_eq!(stretched.only("text").number("y"), 100.0);

    let turned = text([1000, -1000], 1000);
    assert_eq!(turned.only("text").number("y"), 800.0);
    assert_eq!(turned.only("text").number("font-size"), 100.0);
    assert!(!turned.svg().contains("scale"));
}

#[test]
fn text_follows_the_advances_of_its_record() {
    let pieces = |advances: &[i16]| {
        Wmf::inch()
            .font(-100, 0, 0, b"Arial")
            .select(0)
            .ext_text(100, 0, b"Hxg!", 0, None, advances)
            .elements()
            .into_iter()
            .filter(|element| element.name == "tspan")
            .map(|element| (element.number("x"), element.text))
            .collect::<Vec<(f64, String)>>()
    };

    // The font has advances of 50, so rounding does not take a word apart.
    assert_eq!(pieces(&[51, 49, 51, 50]), [(100.0, "Hxg!".to_string())]);
    assert_eq!(
        pieces(&[50, 80, 50, 50]),
        [(100.0, "Hx".to_string()), (230.0, "g!".to_string())]
    );
}

#[test]
fn text_with_advances_ends_or_has_its_middle_at_the_reference() {
    let start = |align: i16| {
        Wmf::inch()
            .font(-100, 0, 0, b"Arial")
            .select(0)
            .words(META_SET_TEXT_ALIGN, &[align, 0])
            .ext_text(500, 0, b"Hxg", 0, None, &[60, 60, 60])
            .elements()
            .iter()
            .find(|element| element.name == "tspan")
            .map(|element| element.number("x"))
    };

    assert_eq!(start(2), Some(320.0));
    assert_eq!(start(6), Some(410.0));
}

#[test]
fn text_can_go_on_where_the_last_one_ended() {
    let wmf = Wmf::inch()
        .words(META_SET_BK_MODE, &[TRANSPARENT as i16])
        .font(-100, 0, 0, b"Arial")
        .select(0)
        .words(META_SET_TEXT_ALIGN, &[1 | 24, 0])
        .words(META_MOVE_TO, &[500, 200])
        .text(0, 0, b"Hxg")
        .ext_text(0, 0, b"A", 0, None, &[90])
        .text(7, 7, b"B")
        .words(META_LINE_TO, &[500, 900]);

    let starts: Vec<f64> = wmf
        .elements()
        .iter()
        .filter(|element| element.name == "text")
        .map(|element| element.number("x"))
        .collect();
    assert_eq!(starts, [200.0, 350.0, 440.0]);
    assert_eq!(wmf.only("path").get("d"), "M490 500L900 500");
}

#[test]
fn text_goes_on_to_the_right_on_an_axis_to_the_left() {
    let starts: Vec<f64> = Wmf::inch()
        .words(META_SET_WINDOW_EXT, &[1000, -1000])
        .words(META_SET_WINDOW_ORG, &[0, 1000])
        .words(META_SET_BK_MODE, &[TRANSPARENT as i16])
        .font(-100, 0, 0, b"Arial")
        .select(0)
        .words(META_SET_TEXT_ALIGN, &[1 | 24, 0])
        .words(META_MOVE_TO, &[500, 800])
        .text(0, 0, b"Hxg")
        .text(0, 0, b"A")
        .elements()
        .iter()
        .filter(|element| element.name == "text")
        .map(|element| element.number("x"))
        .collect();
    assert_eq!(starts, [200.0, 350.0]);
}

#[test]
fn turned_text_turns_about_its_reference() {
    let wmf = Wmf::inch()
        .words(META_SET_BK_MODE, &[TRANSPARENT as i16])
        .font(-100, 900, 0, b"Arial")
        .select(0)
        .text(500, 400, b"Hxg");

    assert_eq!(wmf.only("g").get("transform"), "rotate(-90 500 400)");
    assert_eq!(wmf.only("text").number("y"), 490.0);
}

#[test]
fn an_opaque_background_lies_under_the_line() {
    let wmf = Wmf::inch()
        .color(META_SET_BK_COLOR, GREEN)
        .font(-100, 0, 0, b"Arial")
        .select(0)
        .text(500, 400, b"Hx");

    let background = wmf.only("path");
    assert_eq!(background.get("d"), "M500 400L600 400L600 510L500 510Z");
    assert_eq!(background.get("fill"), "#00ff00");
}

#[test]
fn a_text_record_can_fill_and_clip_its_rectangle() {
    let rect = Some([100, 200, 300, 400]);
    let base = || {
        Wmf::inch()
            .words(META_SET_BK_MODE, &[TRANSPARENT as i16])
            .color(META_SET_BK_COLOR, GREEN)
            .font(-100, 0, 0, b"Arial")
            .select(0)
    };
    let wmf = base()
        .ext_text(100, 200, b"Hxg", 6, rect, &[])
        .text(0, 0, b"after");

    let filled = wmf.only("rect");
    assert_eq!(filled.place(), [100.0, 200.0, 200.0, 200.0]);
    assert_eq!(filled.get("fill"), "#00ff00");
    let svg = wmf.svg();
    let (clipped, after) = svg.split_once("</g>").expect("a group that clips");
    assert!(clipped.contains(">Hxg<") && after.contains(">after<"));
    assert_eq!(wmf.only("g").get("clip-path"), "url(#wmf-clip-0)");

    // Many files fill their background with a record without any text.
    let empty = base().ext_text(0, 0, b"", 2, rect, &[]);
    assert_eq!(empty.only("rect").get("fill"), "#00ff00");
}

#[test]
fn text_is_read_in_the_character_set_of_its_font() {
    for (charset, bytes, expected) in [
        (0, &b"\x80\x99\xe9"[..], "€™é"),
        (161, b"\xc1\xe2\xe3", "Αβγ"),
        (204, b"\xcf\xf0\xe8", "При"),
        (238, b"\x8a\x9a\xc8\xe8", "ŠšČč"),
        (128, b"\x8a\xbf\x8e\x9a", "漢字"),
        (129, b"\xc7\xd1\xb1\xdb A", "한글 A"),
        (134, b"\xba\xba\xd7\xd6", "汉字"),
        (136, b"\xba\x7e\xa6\x72", "漢字"),
    ] {
        let wmf = Wmf::inch()
            .font(-100, 0, charset, b"Arial")
            .select(0)
            // A character of two bytes has two advances.
            .ext_text(0, 0, bytes, 0, None, &vec![50; bytes.len()]);
        let text: String = wmf
            .elements()
            .into_iter()
            .map(|element| element.text)
            .collect();
        assert_eq!(text.trim(), expected);
    }
}

#[test]
fn the_name_of_a_face_is_in_its_character_set() {
    let text = Wmf::inch()
        .font(-100, 0, 129, b"\xb1\xbc\xb8\xb2")
        .select(0)
        .text(0, 0, b"Hxg")
        .only("text");

    assert!(text.get("font-family").starts_with("'굴림'"));
}

/// The characters of a symbol font are private ones that no other font has, and
/// some fonts have none of them (issue #2981).
/// XML has no way to write one, and a picture that is no XML ended the conversion.
#[test]
fn a_control_character_in_the_name_of_a_face_is_left_out() {
    let text = Wmf::inch()
        .font(-100, 0, 0, b"Ar\x01i\x1Fal")
        .select(0)
        .text(0, 0, b"A")
        .only("text");
    let families: &str = text.get("font-family");
    assert!(families.starts_with("'Arial'"), "{families}");
}

#[test]
fn a_symbol_is_drawn_by_its_font_or_as_the_character_that_looks_like_it() {
    let wmf = Wmf::inch()
        .font(-100, 0, 2, b"Symbol")
        .select(0)
        .text(0, 0, b"ab");
    let drawn = |has_symbol: fn(&str, char) -> bool| -> String {
        let metrics = text::Metrics {
            has_symbol,
            ..TEST_METRICS
        };
        let svg: Vec<u8> = convert(&wmf.data(), metrics).expect("a picture");
        let svg = String::from_utf8(svg).expect("SVG is text");
        let mut texts: Vec<Element> = elements(&svg);
        texts.retain(|element| element.name == "text");
        texts.remove(0).text
    };

    assert_eq!(drawn(|_, _| true), "\u{F061}\u{F062}");
    assert_eq!(drawn(|_, _| false), "\u{3B1}\u{3B2}");
    assert_eq!(drawn(|_, symbol| symbol == '\u{F061}'), "\u{F061}\u{3B2}");
}

/// The advance of one character can be unknown without that of the others.
#[test]
fn text_ends_at_its_place_with_a_character_that_the_font_lacks() {
    let metrics = text::Metrics {
        advances: |_, _, text| (text == "a").then(|| vec![0.8]),
        ..TEST_METRICS
    };
    let wmf = Wmf::inch()
        .words(META_SET_TEXT_ALIGN, &[2 | 24, 0])
        .font(-100, 0, 0, b"Arial")
        .select(0)
        .text(500, 500, b"a\xB5");
    let svg: Vec<u8> = convert(&wmf.data(), metrics).expect("a picture");
    let svg = String::from_utf8(svg).expect("SVG is text");
    let text: Element = elements(&svg)
        .into_iter()
        .find(|element| element.name == "text")
        .expect("a text");

    assert_eq!(text.number("x"), 500.0 - 80.0 - 50.0);
}

#[test]
fn the_system_font_has_a_name_too() {
    let family = |face: &[u8]| {
        Wmf::inch()
            .font(-100, 0, 0, face)
            .select(0)
            .text(0, 0, b"Hxg")
            .only("text")
            .get("font-family")
            .to_string()
    };

    assert_eq!(family(b"System"), family(b"Arial"));
    assert_ne!(family(b"Systematic"), family(b"Arial"));
}

#[test]
fn text_out_has_its_place_after_the_text() {
    let mut body: Vec<u8> = bytes(&[3]);
    body.extend(b"A&B\0");
    body.extend(bytes(&[400, 300]));
    let text = Wmf::inch()
        .words(META_SET_TEXT_ALIGN, &[24, 0])
        .color(META_SET_TEXT_COLOR, BLUE)
        .record(META_TEXT_OUT, &body);

    assert!(text.svg().contains(">A&amp;B</text>"));
    let text = text.only("text");
    assert_eq!((text.number("x"), text.number("y")), (300.0, 400.0));
    assert_eq!(text.get("fill"), "#0000ff");
}

#[test]
fn an_unknown_record_does_not_lose_the_rest() {
    let wmf = Wmf::new(100, 100)
        .solid(RED)
        .words(0x7777, &[1, 2, 3])
        .words(META_RECTANGLE, &[1])
        .words(META_EXT_TEXT_OUT, &[0, 0, 500, 0])
        .stretch(SRCCOPY, [0, 0, 9, 9], (4, 4), &[1, 2, 3])
        .rectangle(0, 0, 9, 9);

    assert_eq!(wmf.only("path").get("fill"), "#ff0000");
}

#[test]
fn a_file_that_is_cut_off_keeps_what_it_has() {
    let start = Wmf::new(100, 100).solid(RED).rectangle(0, 0, 9, 9);
    let whole = start.clone().rectangle(5, 5, 9, 9).data();
    let kept = start.data().len() - 6;
    for length in kept..whole.len() - 6 {
        let svg = svg(&whole[..length]).expect("the first rectangle");
        let shapes = elements(&svg)
            .iter()
            .filter(|element| element.name == "path")
            .count();
        assert_eq!(shapes, 1, "{length} of {} bytes", whole.len());
    }

    // A size that no record can have ends the picture there.
    for size in [0u32, 2, 0x7FFF_FFFF, 0x8000_0003, u32::MAX] {
        let mut data: Vec<u8> = whole.clone();
        data[kept..kept + 4].copy_from_slice(&size.to_le_bytes());
        assert!(svg(&data).is_some(), "{size:#x}");
    }
}

/// A picture with every kind of record.
fn everything() -> Wmf {
    let mut pattern: Vec<u8> = bytes(&[3, 0]);
    pattern.extend(four_colors());
    let mut bottom_up: Vec<u8> = SRCCOPY.to_le_bytes().to_vec();
    bottom_up.extend(bytes(&[0, 1, 1, 1, 0, 9, 9, 0, 0]));
    bottom_up.extend(four_rows());
    Wmf::inch()
        .record(META_SAVE_DC, &[])
        .words(META_SCALE_WINDOW_EXT, &[1, 1, 1, 1])
        .words(META_INTERSECT_CLIP_RECT, &[900, 900, 0, 0])
        .words(META_EXCLUDE_CLIP_RECT, &[90, 90, 0, 0])
        .pen(1, 4, RED)
        .select(0)
        .brush(BS_HATCHED, GREEN, 3)
        .select(1)
        .rectangle(0, 0, 500, 500)
        .record(META_DIB_CREATE_PATTERN_BRUSH, &pattern)
        .select(2)
        .words(META_ROUND_RECT, &[9, 9, 500, 500, 0, 0])
        .words(META_PIE, &[0, 20, 30, 90, 40, 30, 20, 10])
        .words(META_POLY_POLYGON, &[2, 3, 2, 0, 0, 9, 0, 9, 9, 2, 3, 4, 5])
        .words(META_POLYGON, &[3, 0, 0, 9, 0, 9, 9])
        .font(-100, 450, 129, b"\xb1\xbc\xb8\xb2")
        .select(3)
        .ext_text(9, 9, b"\xc7\xd1 text", 6, Some([0, 0, 99, 99]), &[40; 7])
        .stretch(
            SRCPAINT,
            [0, 0, 99, 99],
            (4, 1),
            &dib((4, 1), 4, 2, &PALETTE, &[1, 0, 0, 3, 0x12, 0x30, 0, 1]),
        )
        .record(META_STRETCH_DIB, &bottom_up)
        .words(META_DELETE_OBJECT, &[1])
        .words(META_RESTORE_DC, &[-1])
        .rectangle(0, 0, 5, 5)
}

#[test]
fn no_wrong_number_in_a_file_stops_the_program() {
    let data: Vec<u8> = everything().data();
    assert!(svg(&data).is_some());
    for length in 0..data.len() {
        let _ = svg(&data[..length]);
    }
    for offset in 0..data.len() - 1 {
        for value in [0u16, 1, 0x7FFF, 0x8000, 0xFFFF] {
            let mut data: Vec<u8> = data.clone();
            data[offset..offset + 2].copy_from_slice(&value.to_le_bytes());
            if let Some(svg) = svg(&data) {
                // Whatever is drawn is a document that can be read.
                elements(&svg);
            }
        }
    }
}

#[test]
fn a_bitmap_that_claims_a_huge_size_is_left_out() {
    for size in [
        (i32::MAX, i32::MAX),
        (i32::MAX, 1),
        (1, i32::MIN),
        (1 << 13, 1 << 12),
        (-4, 4),
        (0, 4),
    ] {
        for (bit_count, compression) in [(1, BI_RGB), (8, 1), (4, 2), (24, BI_RGB)] {
            let bitmap = dib(size, bit_count, compression, &BLACK_AND_WHITE, &[0; 64]);
            let wmf = Wmf::new(100, 100).stretch(SRCCOPY, [0, 0, 9, 9], (4, 4), &bitmap);
            assert!(svg(&wmf.data()).is_none(), "{size:?} {bit_count}");
        }
    }
}

#[test]
fn bitmaps_stop_at_the_limit_of_a_picture() {
    // Each claims 2^24 pixels in 60 bytes, and four of them reach the limit.
    let bitmap = dib((1 << 12, 1 << 12), 8, 1, &BLACK_AND_WHITE, &[1, 1, 0, 1]);
    let mut left: usize = MAX_PIXELS;
    let read = (0..6)
        .filter(|_| Bitmap::read(&bitmap, &mut left).is_some())
        .count();

    assert_eq!((read, left), (4, 0));
}

#[test]
fn a_state_cannot_be_saved_without_end() {
    let mut wmf = Wmf::new(100, 100);
    for _ in 0..MAX_SAVED_STATES + 100 {
        wmf = wmf.record(META_SAVE_DC, &[]);
    }
    for _ in 0..MAX_CLIP_HOLES + 100 {
        wmf = wmf.words(META_EXCLUDE_CLIP_RECT, &[1, 1, 0, 0]);
    }
    let svg = wmf.rectangle(0, 0, 9, 9).svg();

    assert_eq!(svg.matches("<clipPath").count(), MAX_CLIP_HOLES + 1);
}

#[test]
fn a_pattern_of_a_hidden_shape_is_there_for_later_ones() {
    let wmf = Wmf::inch()
        .brush(BS_HATCHED, GREEN, 3)
        .select(0)
        .record(META_SAVE_DC, &[])
        .words(META_INTERSECT_CLIP_RECT, &[10, 10, 0, 0])
        .words(META_INTERSECT_CLIP_RECT, &[90, 90, 50, 50])
        .rectangle(0, 0, 100, 100)
        .words(META_RESTORE_DC, &[-1])
        .rectangle(0, 0, 200, 200);

    let id: String = wmf.only("pattern").get("id").to_string();
    // The tile of the hatch has a path of its own.
    let fills: Vec<String> = wmf
        .elements()
        .iter()
        .map(|path| path.get("fill").to_string())
        .collect();
    assert!(fills.contains(&format!("url(#{id})")), "{fills:?}");
}

#[test]
fn colors_of_a_pattern_stop_at_the_limit_of_a_picture() {
    let mut pattern: Vec<u8> = bytes(&[3, 0]);
    pattern.extend(dib((8, 8), 1, BI_RGB, &BLACK_AND_WHITE, &[0xAA; 32]));
    let mut wmf = Wmf::inch().record(META_DIB_CREATE_PATTERN_BRUSH, &pattern);
    wmf = wmf.select(0);
    for color in 0..10 {
        wmf = wmf
            .color(META_SET_TEXT_COLOR, color)
            .rectangle(0, 0, 100, 100);
    }
    let mut player = Player::new(None, TEST_METRICS);
    // The brush, and then the pictures of three colors.
    player.pixels_left = 4 * 64;
    player.play(&wmf.records);

    assert_eq!(player.body.matches("<pattern ").count(), 3);
    assert_eq!(player.body.matches("<path ").count(), 10);
}

/// The PDF writer draws the tile again for every shape.
#[test]
fn uses_of_a_pattern_stop_at_the_limit_of_a_picture() {
    let mut pattern: Vec<u8> = bytes(&[3, 0]);
    pattern.extend(dib((8, 8), 1, BI_RGB, &BLACK_AND_WHITE, &[0xAA; 32]));
    let mut wmf = Wmf::inch()
        .record(META_DIB_CREATE_PATTERN_BRUSH, &pattern)
        .select(0);
    for _ in 0..10 {
        wmf = wmf.rectangle(0, 0, 100, 100);
    }
    let mut player = Player::new(None, TEST_METRICS);
    player.pixels_left = 4 * 64;
    player.play(&wmf.records);

    assert_eq!(player.body.matches("fill=\"url(").count(), 3);
    assert_eq!(player.body.matches("<path ").count(), 10);
}

#[test]
fn drawing_stops_at_the_limit_of_a_picture() {
    let rectangle = Wmf::inch().rectangle(0, 0, 100, 100);
    let mut player = Player::new(None, TEST_METRICS);
    player.play(&rectangle.records);
    assert_eq!(player.body.matches("<path ").count(), 1);

    player.markup_left = 0;
    player.play(&rectangle.records);
    assert_eq!(player.body.matches("<path ").count(), 1);
}

#[test]
fn elements_and_groups_count_towards_the_limit_of_a_picture() {
    let mut pixels = Wmf::inch();
    for x in 0..100 {
        pixels = pixels.words(META_SET_PIXEL, &[0, 0, 9, x]);
    }
    let mut player = Player::new(None, TEST_METRICS);
    player.markup_left = 10 * ELEMENT_COST;
    player.play(&pixels.records);
    assert!((1..10).contains(&player.body.matches('<').count()));

    // Every other line has the clip, whose chain the PDF gets for each group.
    let mut groups = Wmf::inch();
    for y in 0..MAX_CLIP_HOLES as i16 {
        groups = groups.words(META_EXCLUDE_CLIP_RECT, &[y + 1, 1, y, 0]);
    }
    for _ in 0..100 {
        groups = groups
            .words(META_LINE_TO, &[9, 9])
            .record(META_SAVE_DC, &[])
            .words(META_SELECT_CLIP_REGION, &[0])
            .words(META_LINE_TO, &[0, 0])
            .words(META_RESTORE_DC, &[-1]);
    }
    let mut player = Player::new(None, TEST_METRICS);
    player.markup_left = 20 * MAX_CLIP_HOLES * ELEMENT_COST;
    player.play(&groups.records);
    assert!((2..20).contains(&player.body.matches("<g ").count()));
}

#[test]
fn a_small_file_gets_little_of_the_limits() {
    assert_eq!(allowance(600, MAX_PIXELS), MAX_PIXELS / 16);
    assert_eq!(allowance(1 << 17, MAX_PIXELS), MAX_PIXELS / 2);
    assert_eq!(allowance(usize::MAX, MAX_PIXELS), MAX_PIXELS);
}

/// Typst has to read the document, with its patterns, clips, bitmaps and text.
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn typst_draws_the_picture() {
    use crate::render::typst_gen::ImageAsset;

    let picture: Vec<u8> = convert(&everything().data(), TEST_METRICS).expect("a picture");
    let asset = ImageAsset {
        path: "picture.svg".to_string(),
        data: picture,
    };
    let pdf: Vec<u8> = crate::render::pdf::compile_to_pdf(
        "#image(\"picture.svg\", width: 72pt, height: 144pt, fit: \"stretch\")",
        &[asset],
        None,
        &[],
        false,
        false,
    )
    .expect("the picture should compile");
    assert!(pdf.starts_with(b"%PDF-"));
}
