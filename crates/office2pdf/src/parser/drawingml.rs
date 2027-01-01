//! Shared DrawingML primitives: scheme-color resolution, OOXML color
//! transforms (tint/shade/hueOff/satMod/satOff/lumMod/lumOff/alpha), picture
//! transparency, and validation of raster media before it reaches the renderer.
//!
//! DrawingML color markup (`<a:srgbClr>`, `<a:schemeClr>`, `<a:sysClr>`,
//! `<a:prstClr>`, `<a:scrgbClr>` and `<a:hslClr>` with nested transform children) is identical across pptx, docx, and xlsx parts.
//! This module holds the single implementation; format parsers supply their
//! own theme palette and alias map through [`SchemeColors`]. Raster picture
//! parts likewise share one sniff-and-decode validation path here.

use std::collections::HashMap;

use quick_xml::Reader;
use quick_xml::events::{BytesStart, Event};

use self::preset_colors::preset_color;
use crate::ir::{
    Color, DeclaredFontClass, GradientFill, GradientStop, ImageFormat, LineCap, PatternFill,
    PatternPreset, ShapeKind,
};
use crate::parser::xml_util::{get_attr_i64, get_attr_str, parse_hex_color};

#[path = "drawingml_preset_colors.rs"]
mod preset_colors;

/// Detect and fully decode a supported raster image.
///
/// OOXML relationship targets are only labels: a `.png` part can still hold
/// corrupt bytes or bytes in another supported format. Sniffing followed by a
/// complete decode keeps malformed media out of Typst while preserving the
/// payload's actual format for both PPTX and XLSX.
pub(crate) fn validated_raster_format(data: &[u8]) -> Option<ImageFormat> {
    let detected = image::guess_format(data).ok()?;
    let format = match detected {
        image::ImageFormat::Png => ImageFormat::Png,
        image::ImageFormat::Jpeg => ImageFormat::Jpeg,
        image::ImageFormat::Gif => ImageFormat::Gif,
        image::ImageFormat::Bmp => ImageFormat::Bmp,
        image::ImageFormat::Tiff => ImageFormat::Tiff,
        _ => return None,
    };
    image::load_from_memory_with_format(data, detected).ok()?;
    Some(format)
}

/// The end geometry an `a:ln/@cap` names, or `None` when the element states no
/// cap or names a value `ST_LineCap` does not define.
///
/// `None` and `flat` are the same rendered stroke — DrawingML's default is
/// `flat` — but they are different facts: an absent attribute lets a referenced
/// theme line decide, while `cap="flat"` overrides it. Chart lines and shape
/// outlines read the same attribute, so one mapping serves both (issues #1590,
/// #1682).
pub(crate) fn line_cap(element: &BytesStart<'_>) -> Option<LineCap> {
    match get_attr_str(element, b"cap").as_deref() {
        Some("flat") => Some(LineCap::Flat),
        Some("rnd") => Some(LineCap::Round),
        Some("sq") => Some(LineCap::Square),
        _ => None,
    }
}

/// Mirror a geometry whose points are shares of its box, as `a:xfrm/@flipH` and `@flipV` do.
/// The other kinds are left alone: lines have their flips in the order of their ends, and the
/// rest look the same mirrored.
pub(crate) fn mirror_outline(kind: &mut ShapeKind, flip_h: bool, flip_v: bool) {
    let mirror = |point: &mut (f64, f64)| {
        if flip_h {
            point.0 = 1.0 - point.0;
        }
        if flip_v {
            point.1 = 1.0 - point.1;
        }
    };
    match kind {
        ShapeKind::Polygon { vertices } => vertices.iter_mut().for_each(mirror),
        ShapeKind::Path { subpaths } => subpaths
            .iter_mut()
            .flat_map(|subpath| &mut subpath.vertices)
            .for_each(mirror),
        _ => {}
    }
}

/// The angle in degrees of a gradient that is mirrored with its shape.
pub(crate) fn mirrored_angle(angle: f64, flip_h: bool, flip_v: bool) -> f64 {
    let horizontal: f64 = if flip_h { 180.0 - angle } else { angle };
    let vertical: f64 = if flip_v { -horizontal } else { horizontal };
    vertical.rem_euclid(360.0)
}

/// A format-agnostic view of a theme's color scheme.
///
/// `aliases` carries format-specific scheme aliases, such as the pptx
/// `<p:clrMap>` or xlsx's implicit `bg`/`tx` mappings. Pass an empty map when
/// the format has no alias layer.
pub(crate) struct SchemeColors<'a> {
    pub(crate) colors: &'a HashMap<String, Color>,
    pub(crate) aliases: &'a HashMap<String, String>,
}

/// The `<a:clrScheme>` slot a background or text scheme name stands for when
/// nothing maps it onto one.
///
/// A theme names its slots `dk1`/`lt1`/`dk2`/`lt2`, while the parts that *use*
/// a colour name them `tx1`/`bg1`/`tx2`/`bg2`. PowerPoint bridges the two with
/// the slide master's `<p:clrMap>`, which is why [`SchemeColors::aliases`]
/// exists — but a workbook and a document carry no such part, and neither does
/// a chart part in any host, so for them the pairing is implicit and this is
/// where it lives (ECMA-376 §20.1.6.2).
///
/// Without it `<a:schemeClr val="tx1">` resolved to nothing, and every chart
/// frame and major gridline that names it fell back to the renderer's built-in
/// grey — RGB 134 against the RGB 217 the file asked for (issue #1145).
fn light_dark_slot_for(scheme_name: &str) -> Option<&'static str> {
    match scheme_name {
        "tx1" => Some("dk1"),
        "bg1" => Some("lt1"),
        "tx2" => Some("dk2"),
        "bg2" => Some("lt2"),
        _ => None,
    }
}

/// Resolve a scheme color name (e.g. `accent1`, `bg1`) against the theme.
///
/// The alias map is consulted first; if the aliased entry is missing, the raw
/// name is tried so a partially populated theme still resolves. Only once both
/// spellings have missed does the implicit [`light_dark_slot_for`] pairing
/// apply, so a declared map — including one that swaps the pair for a
/// light-on-dark master — always outranks it.
pub(crate) fn resolve_scheme_color(scheme: &SchemeColors<'_>, scheme_name: &str) -> Option<Color> {
    let mapped_name = scheme
        .aliases
        .get(scheme_name)
        .map(String::as_str)
        .unwrap_or(scheme_name);

    let named = |name: &str| -> Option<Color> { scheme.colors.get(name).copied() };

    named(mapped_name)
        .or_else(|| named(scheme_name))
        .or_else(|| light_dark_slot_for(mapped_name).and_then(named))
        .or_else(|| light_dark_slot_for(scheme_name).and_then(named))
}

#[derive(Debug, Clone, Copy)]
pub(crate) enum ColorTransform {
    Tint(f64),
    Shade(f64),
    HueOff(f64),
    SatMod(f64),
    SatOff(f64),
    LumMod(f64),
    LumOff(f64),
}

/// A parsed DrawingML color: the resolved RGB value plus an optional alpha.
#[derive(Debug, Clone, Copy, Default)]
pub(crate) struct ParsedColor {
    pub(crate) color: Option<Color>,
    pub(crate) alpha: Option<f64>,
}

/// Whether `name` is the local name of one of DrawingML's six colour elements.
pub(crate) fn is_color_element(name: &[u8]) -> bool {
    matches!(
        name,
        b"srgbClr" | b"schemeClr" | b"sysClr" | b"prstClr" | b"scrgbClr" | b"hslClr"
    )
}

fn parse_base_color(element: &BytesStart<'_>, scheme: &SchemeColors<'_>) -> Option<Color> {
    if element.local_name().as_ref() == b"schemeClr" {
        return get_attr_str(element, b"val").and_then(|name| resolve_scheme_color(scheme, &name));
    }
    parse_literal_color(element)
}

/// The colour of an element that states it without the theme.
fn parse_literal_color(element: &BytesStart<'_>) -> Option<Color> {
    let share = |name: &[u8]| get_attr_str(element, name).and_then(|raw| parse_percentage(&raw));
    match element.local_name().as_ref() {
        b"srgbClr" => get_attr_str(element, b"val").and_then(|hex| parse_hex_color(&hex)),
        b"sysClr" => get_attr_str(element, b"lastClr").and_then(|hex| parse_hex_color(&hex)),
        b"prstClr" => get_attr_str(element, b"val").and_then(|name| preset_color(&name)),
        b"scrgbClr" => {
            // The shares are of light, not of the encoded byte.
            let channel = |name: &[u8]| {
                share(name).map(|light| linear_to_srgb_channel(light.clamp(0.0, 1.0)).round() as u8)
            };
            Some(Color::new(channel(b"r")?, channel(b"g")?, channel(b"b")?))
        }
        b"hslClr" => {
            // In 1/60,000 of a degree.
            let hue = get_attr_i64(element, b"hue")? as f64 / 60_000.0;
            Some(hsl_to_rgb(
                hue.rem_euclid(360.0),
                share(b"sat")?.clamp(0.0, 1.0),
                share(b"lum")?.clamp(0.0, 1.0),
            ))
        }
        _ => None,
    }
}

/// An `ST_Percentage` as a share of one: `50000`, or `50%` in a Strict package.
fn parse_percentage(raw: &str) -> Option<f64> {
    match raw.strip_suffix('%') {
        Some(percent) => percent.parse::<f64>().ok().map(|value| value / 100.0),
        None => raw.parse::<f64>().ok().map(|value| value / 100_000.0),
    }
}

/// Both `a:gs/@pos` and `a:alpha/@val` use `ST_PositiveFixedPercentage`.
fn fixed_percentage(element: &BytesStart<'_>, name: &[u8]) -> Option<f64> {
    let value = parse_percentage(get_attr_str(element, name)?.trim())?;
    value.is_finite().then(|| value.clamp(0.0, 1.0))
}

pub(crate) fn parse_color_transform(element: &BytesStart<'_>) -> Option<ColorTransform> {
    let raw_value: i64 = get_attr_i64(element, b"val")?;
    match element.local_name().as_ref() {
        b"tint" => Some(ColorTransform::Tint(raw_value as f64 / 100_000.0)),
        b"shade" => Some(ColorTransform::Shade(raw_value as f64 / 100_000.0)),
        // DrawingML stores hue angles in 1/60,000 degree units, unlike the
        // percentage scale used by saturation and luminance transforms.
        b"hueOff" => Some(ColorTransform::HueOff(raw_value as f64 / 60_000.0)),
        b"satMod" => Some(ColorTransform::SatMod(raw_value as f64 / 100_000.0)),
        b"satOff" => Some(ColorTransform::SatOff(raw_value as f64 / 100_000.0)),
        b"lumMod" => Some(ColorTransform::LumMod(raw_value as f64 / 100_000.0)),
        b"lumOff" => Some(ColorTransform::LumOff(raw_value as f64 / 100_000.0)),
        _ => None,
    }
}

/// Decode one 0-255 sRGB channel to linear light.
///
/// `a:shade` scales light, not the encoded byte. Halving the byte of `#4472C4`
/// gives `#223962`, where PowerPoint renders `#2F528F` — the value this curve
/// reproduces on all three channels (issue #667).
fn srgb_channel_to_linear(channel: f64) -> f64 {
    let normalized: f64 = channel / 255.0;
    if normalized <= 0.040_45 {
        normalized / 12.92
    } else {
        ((normalized + 0.055) / 1.055).powf(2.4)
    }
}

/// Re-encode linear light as a 0-255 sRGB channel, inverting
/// [`srgb_channel_to_linear`].
fn linear_to_srgb_channel(linear: f64) -> f64 {
    let encoded: f64 = if linear <= 0.003_130_8 {
        linear * 12.92
    } else {
        1.055 * linear.powf(1.0 / 2.4) - 0.055
    };
    encoded * 255.0
}

pub(crate) fn apply_color_transforms(color: Color, transforms: &[ColorTransform]) -> Color {
    // Native Word and PowerPoint tint operate in linear light. Blending
    // encoded sRGB bytes makes tints too dark; the rectangle probe covers both
    // theme and direct colors. Native PowerPoint shade uses this curve (#667).
    let mut r: f64 = color.r as f64;
    let mut g: f64 = color.g as f64;
    let mut b: f64 = color.b as f64;

    for transform in transforms {
        match transform {
            ColorTransform::Tint(t) => {
                r = linear_to_srgb_channel(1.0 - t + srgb_channel_to_linear(r) * t);
                g = linear_to_srgb_channel(1.0 - t + srgb_channel_to_linear(g) * t);
                b = linear_to_srgb_channel(1.0 - t + srgb_channel_to_linear(b) * t);
            }
            ColorTransform::Shade(s) => {
                r = linear_to_srgb_channel(srgb_channel_to_linear(r) * s);
                g = linear_to_srgb_channel(srgb_channel_to_linear(g) * s);
                b = linear_to_srgb_channel(srgb_channel_to_linear(b) * s);
            }
            _ => {}
        }
    }

    let tinted = Color::new(
        r.round().clamp(0.0, 255.0) as u8,
        g.round().clamp(0.0, 255.0) as u8,
        b.round().clamp(0.0, 255.0) as u8,
    );

    // Then apply the hue, saturation, and luminance transforms in HSL space.
    let has_hsl_transforms: bool = transforms.iter().any(|t| {
        matches!(
            t,
            ColorTransform::HueOff(_)
                | ColorTransform::SatMod(_)
                | ColorTransform::SatOff(_)
                | ColorTransform::LumMod(_)
                | ColorTransform::LumOff(_)
        )
    });

    if !has_hsl_transforms {
        return tinted;
    }

    let (mut hue, mut saturation, mut lightness) = rgb_to_hsl(tinted);

    for transform in transforms {
        match transform {
            ColorTransform::HueOff(value) => {
                hue += value;
            }
            ColorTransform::SatMod(value) => {
                saturation = (saturation * value).clamp(0.0, 1.0);
            }
            ColorTransform::SatOff(value) => {
                saturation = (saturation + value).clamp(0.0, 1.0);
            }
            ColorTransform::LumMod(value) => {
                lightness = (lightness * value).clamp(0.0, 1.0);
            }
            ColorTransform::LumOff(value) => {
                lightness = (lightness + value).clamp(0.0, 1.0);
            }
            _ => {}
        }
    }

    saturation = saturation.clamp(0.0, 1.0);
    hue = hue.rem_euclid(360.0);
    hsl_to_rgb(hue, saturation, lightness)
}

/// Parse a self-closing color element (no transform children possible).
pub(crate) fn parse_color_from_empty(
    element: &BytesStart<'_>,
    scheme: &SchemeColors<'_>,
) -> ParsedColor {
    ParsedColor {
        color: parse_base_color(element, scheme),
        alpha: None,
    }
}

/// Parse a color element with children, consuming events through its end tag
/// and applying any nested transforms.
pub(crate) fn parse_color_from_start(
    reader: &mut Reader<&[u8]>,
    element: &BytesStart<'_>,
    scheme: &SchemeColors<'_>,
) -> ParsedColor {
    let base_color = parse_base_color(element, scheme);
    let mut transforms: Vec<ColorTransform> = Vec::new();
    let mut alpha: Option<f64> = None;
    let mut depth: usize = 1;

    while depth > 0 {
        let event = reader.read_event();
        match event {
            Ok(Event::Start(ref child) | Event::Empty(ref child)) => {
                if matches!(event, Ok(Event::Start(_))) {
                    depth += 1;
                }
                if child.local_name().as_ref() == b"alpha" {
                    alpha = fixed_percentage(child, b"val");
                } else if let Some(transform) = parse_color_transform(child) {
                    transforms.push(transform);
                }
            }
            Ok(Event::End(_)) => {
                depth -= 1;
            }
            Ok(Event::Eof) => break,
            Err(_) => break,
            _ => {}
        }
    }

    let color = base_color.map(|base| apply_color_transforms(base, &transforms));

    ParsedColor { color, alpha }
}

/// An explicit pattern replaces the style's fill even when one of its colours
/// is omitted. A self-closing element uses both defaults.
pub(crate) fn empty_pattern_fill(element: &BytesStart<'_>) -> Option<PatternFill> {
    let preset = PatternPreset::from_ooxml(&get_attr_str(element, b"prst")?)?;
    Some(PatternFill::new(preset, Color::black(), Color::white()))
}

/// Consume the whole fill so its colours can never become the enclosing
/// shape's solid paint, even if the preset is unknown (#3174).
pub(crate) fn parse_pattern_fill(
    reader: &mut Reader<&[u8]>,
    element: &BytesStart<'_>,
    scheme: &SchemeColors<'_>,
) -> Option<PatternFill> {
    let Some(mut pattern) = empty_pattern_fill(element) else {
        let _ = reader.read_to_end(element.name());
        return None;
    };
    loop {
        match reader.read_event().ok()? {
            Event::Start(child) => {
                let foreground = match child.local_name().as_ref() {
                    b"fgClr" => true,
                    b"bgClr" => false,
                    _ => {
                        reader.read_to_end(child.name()).ok()?;
                        continue;
                    }
                };
                let parsed = pattern_color(reader, scheme)?;
                if let Some(color) = parsed.color {
                    if foreground {
                        pattern.foreground = color;
                        pattern.foreground_opacity = parsed.alpha;
                    } else {
                        pattern.background = color;
                        pattern.background_opacity = parsed.alpha;
                    }
                }
            }
            Event::End(_) => return Some(pattern),
            Event::Eof => return None,
            _ => {}
        }
    }
}

fn pattern_color(reader: &mut Reader<&[u8]>, scheme: &SchemeColors<'_>) -> Option<ParsedColor> {
    let mut color = ParsedColor::default();
    loop {
        match reader.read_event().ok()? {
            Event::Start(child) if is_color_element(child.local_name().as_ref()) => {
                color = parse_color_from_start(reader, &child, scheme);
            }
            Event::Empty(child) if is_color_element(child.local_name().as_ref()) => {
                color = parse_color_from_empty(&child, scheme);
            }
            Event::Start(child) => {
                reader.read_to_end(child.name()).ok()?;
            }
            Event::End(_) => return Some(color),
            Event::Eof => return None,
            _ => {}
        }
    }
}

/// Read through the end of `a:gradFill`. Shapes, slide backgrounds and theme
/// fills all use the same stop colours and transforms, including alpha (#3069).
pub(crate) fn parse_gradient_fill(
    reader: &mut Reader<&[u8]>,
    scheme: &SchemeColors<'_>,
) -> Option<GradientFill> {
    let mut stops = Vec::new();
    let mut angle = 0.0;
    let mut in_list = false;
    let mut position = None;
    loop {
        let event = reader.read_event().ok()?;
        let empty = matches!(event, Event::Empty(_));
        let element = match event {
            Event::Start(e) | Event::Empty(e) => e,
            Event::End(e) => {
                match e.local_name().as_ref() {
                    b"gradFill" => break,
                    b"gsLst" => in_list = false,
                    b"gs" => position = None,
                    _ => {}
                }
                continue;
            }
            Event::Eof => return None,
            _ => continue,
        };
        match element.local_name().as_ref() {
            b"gsLst" if !empty => in_list = true,
            b"gs" if in_list && !empty => position = fixed_percentage(&element, b"pos"),
            name if is_color_element(name) => {
                let Some(position) = position.take() else {
                    continue;
                };
                let parsed = if empty {
                    parse_color_from_empty(&element, scheme)
                } else {
                    parse_color_from_start(reader, &element, scheme)
                };
                if let Some(color) = parsed.color {
                    stops.push(GradientStop {
                        position,
                        color,
                        opacity: parsed.alpha,
                    });
                }
            }
            b"lin" => {
                if let Some(raw) = get_attr_i64(&element, b"ang") {
                    angle = raw as f64 / 60_000.0;
                }
            }
            _ => {}
        }
    }
    (!stops.is_empty()).then_some(GradientFill { stops, angle })
}

fn rgb_to_hsl(color: Color) -> (f64, f64, f64) {
    let red = color.r as f64 / 255.0;
    let green = color.g as f64 / 255.0;
    let blue = color.b as f64 / 255.0;

    let max = red.max(green.max(blue));
    let min = red.min(green.min(blue));
    let delta = max - min;
    let lightness = (max + min) / 2.0;

    if delta == 0.0 {
        return (0.0, 0.0, lightness);
    }

    let saturation = delta / (1.0 - (2.0 * lightness - 1.0).abs());
    let hue_sector = if max == red {
        ((green - blue) / delta).rem_euclid(6.0)
    } else if max == green {
        ((blue - red) / delta) + 2.0
    } else {
        ((red - green) / delta) + 4.0
    };

    (60.0 * hue_sector, saturation, lightness)
}

fn hsl_to_rgb(hue: f64, saturation: f64, lightness: f64) -> Color {
    if saturation == 0.0 {
        let channel = (lightness * 255.0).round() as u8;
        return Color::new(channel, channel, channel);
    }

    let chroma = (1.0 - (2.0 * lightness - 1.0).abs()) * saturation;
    let hue_prime = hue / 60.0;
    let secondary = chroma * (1.0 - ((hue_prime.rem_euclid(2.0)) - 1.0).abs());
    let match_lightness = lightness - chroma / 2.0;

    let (red, green, blue) = match hue_prime {
        h if (0.0..1.0).contains(&h) => (chroma, secondary, 0.0),
        h if (1.0..2.0).contains(&h) => (secondary, chroma, 0.0),
        h if (2.0..3.0).contains(&h) => (0.0, chroma, secondary),
        h if (3.0..4.0).contains(&h) => (0.0, secondary, chroma),
        h if (4.0..5.0).contains(&h) => (secondary, 0.0, chroma),
        _ => (chroma, 0.0, secondary),
    };

    let to_u8 = |value: f64| ((value + match_lightness).clamp(0.0, 1.0) * 255.0).round() as u8;

    Color::new(to_u8(red), to_u8(green), to_u8(blue))
}

/// Scheme slot names defined by `<a:clrScheme>`.
const CLR_SCHEME_SLOTS: &[&str] = &[
    "dk1", "dk2", "lt1", "lt2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6",
    "hlink", "folHlink",
];

/// `accent1`..`accent6` of a parsed theme palette, in order.
///
/// A chart series that states no fill of its own takes its colour from this
/// list. The result is empty unless all six are present, so a partial theme
/// leaves the renderer on its built-in palette rather than cycling through a
/// short list and repeating colours the file never named (issue #670).
pub(crate) fn theme_accent_palette(colors: &HashMap<String, Color>) -> Vec<Color> {
    let accents: Vec<Color> = (1..=6)
        .filter_map(|index| colors.get(&format!("accent{index}")).copied())
        .collect();
    if accents.len() == 6 {
        accents
    } else {
        Vec::new()
    }
}

/// Read `<a:alphaModFix amt>` as a 0.0-1.0 transparency factor.
///
/// `amt` is a percentage in thousandths of a percent, so the `amt="70000"`
/// Excel and PowerPoint both write means "draw this picture at 70% strength".
pub(crate) fn parse_alpha_mod_fix(element: &BytesStart<'_>) -> Option<f64> {
    get_attr_i64(element, b"amt").map(|amount| (amount as f64 / 100_000.0).clamp(0.0, 1.0))
}

/// Multiply the image's alpha channel by `alpha` and re-encode as PNG.
///
/// Typst has no per-image opacity and background-overlay tricks break on
/// non-white fills, so `<a:alphaModFix>` is baked into the pixels instead.
/// Returns `None` for anything the image decoder cannot read — an SVG, or a
/// metafile already converted to one — leaving the caller on the original
/// bytes.
pub(crate) fn apply_image_alpha(data: &[u8], alpha: f64) -> Option<(Vec<u8>, ImageFormat)> {
    let decoded = image::load_from_memory(data).ok()?;
    let mut rgba = decoded.into_rgba8();
    for pixel in rgba.pixels_mut() {
        pixel[3] = (f64::from(pixel[3]) * alpha).round().clamp(0.0, 255.0) as u8;
    }
    let mut out = std::io::Cursor::new(Vec::new());
    image::DynamicImage::ImageRgba8(rgba)
        .write_to(&mut out, image::ImageFormat::Png)
        .ok()?;
    Some((out.into_inner(), ImageFormat::Png))
}

/// Convert an image's RGB channels to luma while leaving alpha unchanged.
///
/// DrawingML's `<a:grayscl>` effect has no direct equivalent in Typst, so it
/// is baked into supported raster assets. Unsupported image data is left to
/// the caller unchanged, matching the alpha-effect fallback above.
pub(crate) fn apply_image_grayscale(data: &[u8]) -> Option<(Vec<u8>, ImageFormat)> {
    let decoded = image::load_from_memory(data).ok()?;
    let mut rgba = decoded.into_rgba8();
    for pixel in rgba.pixels_mut() {
        let red = f64::from(pixel[0]);
        let green = f64::from(pixel[1]);
        let blue = f64::from(pixel[2]);
        let luma = (0.299 * red + 0.587 * green + 0.114 * blue).round() as u8;
        pixel[0] = luma;
        pixel[1] = luma;
        pixel[2] = luma;
    }
    let mut out = std::io::Cursor::new(Vec::new());
    image::DynamicImage::ImageRgba8(rgba)
        .write_to(&mut out, image::ImageFormat::Png)
        .ok()?;
    Some((out.into_inner(), ImageFormat::Png))
}

/// Enter a direct child, skipping siblings and their entire subtrees.
fn enter_theme_child(reader: &mut Reader<&[u8]>, child: &[u8]) -> bool {
    loop {
        match reader.read_event() {
            Ok(Event::Start(e)) if e.local_name().as_ref() == child => return true,
            Ok(Event::Start(e)) => {
                if reader.read_to_end(e.name()).is_err() {
                    return false;
                }
            }
            Ok(Event::End(_) | Event::Eof) | Err(_) => return false,
            _ => {}
        }
    }
}

/// Only `themeElements/clrScheme` supplies the active palette. Alternatives in
/// `extraClrSchemeLst` repeat the same slot names, even for missing slots (#2508).
pub(crate) fn parse_theme_color_scheme(xml: &str) -> HashMap<String, Color> {
    let mut colors = HashMap::new();
    let mut reader = Reader::from_str(xml);
    for tag in [b"theme".as_slice(), b"themeElements", b"clrScheme"] {
        if !enter_theme_child(&mut reader, tag) {
            return colors;
        }
    }

    let mut current_slot = None;
    loop {
        match reader.read_event() {
            Ok(Event::Start(e)) if current_slot.is_none() => {
                let local = e.local_name();
                current_slot = CLR_SCHEME_SLOTS
                    .iter()
                    .copied()
                    .find(|slot| slot.as_bytes() == local.as_ref());
                if current_slot.is_none() && reader.read_to_end(e.name()).is_err() {
                    break;
                }
            }
            Ok(Event::Start(e) | Event::Empty(e)) => {
                if let Some(slot) = current_slot
                    && let Some(color) = parse_literal_color(&e)
                {
                    colors.insert(slot.to_owned(), color);
                }
            }
            Ok(Event::End(e)) => {
                if e.local_name().as_ref() == b"clrScheme" {
                    break;
                }
                if current_slot.is_some_and(|slot| slot.as_bytes() == e.local_name().as_ref()) {
                    current_slot = None;
                }
            }
            Ok(Event::Eof) | Err(_) => break,
            _ => {}
        }
    }
    colors
}

/// The Latin typefaces a theme part's `<a:fontScheme>` declares. A slot the
/// theme leaves empty stays `None`, because DrawingML spells "inherit" as an
/// empty `typeface` and an empty family would select nothing.
#[derive(Debug, Default, Clone, PartialEq, Eq)]
pub(crate) struct ThemeFontScheme {
    pub(crate) major_latin: Option<String>,
    pub(crate) minor_latin: Option<String>,
}

impl ThemeFontScheme {
    /// Resolve the chart default and explicit axis typefaces using its package theme.
    /// An absent axis declaration keeps inheriting the resolved chart default.
    pub(crate) fn resolve_chart_text_fonts(&self, chart: &mut crate::ir::Chart) {
        chart.text_font_family =
            self.resolve_chart_text_typeface(chart.text_font_family.as_deref());
        let secondary_axis_family: Option<&mut Option<String>> = chart
            .secondary_value_axis
            .as_mut()
            .map(|axis| &mut axis.text_font_family);
        for family in [
            &mut chart.category_axis_text_font_family,
            &mut chart.value_axis_text_font_family,
        ]
        .into_iter()
        .chain(secondary_axis_family)
        {
            *family = family
                .as_deref()
                .and_then(|declared| self.resolve_typeface(declared));
        }
    }

    /// Resolve a DrawingML `typeface` attribute. The placeholders `+mj-lt`
    /// and `+mn-lt` name this scheme's major and minor Latin fonts; any
    /// other value is a literal family name.
    pub(crate) fn resolve_typeface(&self, typeface: &str) -> Option<String> {
        match typeface {
            "" => None,
            "+mj-lt" => self.major_latin.clone(),
            "+mn-lt" => self.minor_latin.clone(),
            literal => Some(literal.to_string()),
        }
    }

    /// The face a chart sets its strings in, given whatever its
    /// `c:chartSpace/c:txPr` declared.
    ///
    /// Chart text is body text, so a chart that names nothing lands where an
    /// explicit `+mn-lt` would: the theme's minor font. Without this the text
    /// fell through to the engine's own default, which is a serif face that
    /// appears nowhere else in the document (issue #668).
    pub(crate) fn resolve_chart_text_typeface(&self, declared: Option<&str>) -> Option<String> {
        match declared {
            Some(typeface) => self.resolve_typeface(typeface),
            None => self.minor_latin.clone(),
        }
    }
}

/// Parse just the `<a:fontScheme>` Latin typefaces out of a theme part
/// (`theme1.xml`).
pub(crate) fn parse_theme_font_scheme(xml: &str) -> ThemeFontScheme {
    let mut fonts = ThemeFontScheme::default();
    let mut reader = Reader::from_str(xml);
    let mut in_major: bool = false;
    let mut in_minor: bool = false;

    loop {
        match reader.read_event() {
            Ok(Event::Start(ref e)) => match e.local_name().as_ref() {
                b"majorFont" => in_major = true,
                b"minorFont" => in_minor = true,
                _ => {}
            },
            Ok(Event::End(ref e)) => match e.local_name().as_ref() {
                b"majorFont" => in_major = false,
                b"minorFont" => in_minor = false,
                _ => {}
            },
            Ok(Event::Empty(ref e)) if e.local_name().as_ref() == b"latin" => {
                let typeface: Option<String> =
                    get_attr_str(e, b"typeface").filter(|typeface| !typeface.is_empty());
                // Only a slot's first `<a:latin>` is its Latin face; the
                // script-specific `<a:font>` entries that follow are not.
                if in_major {
                    fonts.major_latin = fonts.major_latin.take().or(typeface);
                } else if in_minor {
                    fonts.minor_latin = fonts.minor_latin.take().or(typeface);
                }
                // Both first matches are final. Some themes append hundreds of palettes.
                if fonts.major_latin.is_some() && fonts.minor_latin.is_some() {
                    break;
                }
            }
            Ok(Event::Eof) => break,
            Err(_) => break,
            _ => {}
        }
    }

    fonts
}

#[cfg(test)]
#[path = "drawingml_tests.rs"]
mod tests;

/// Classify a face from `@pitchFamily` and `@panose` (issue #891).
///
/// `pitchFamily`'s high nibble is the family — 1 roman, 2 swiss, 3 modern —
/// and is checked first because it states the class outright. PANOSE digit 2
/// is the serif style, where 11..13 are the sans variants and 15 is rounded
/// sans (Calibri's `020F…`); 2..10 are the serif ones. Digit 1 must be 02,
/// Latin Text, for digit 2 to carry that meaning at all.
pub(crate) fn declared_font_class(
    panose: Option<&str>,
    pitch_family: Option<&str>,
) -> Option<DeclaredFontClass> {
    if let Some(value) = pitch_family.and_then(|raw| raw.trim().parse::<u8>().ok()) {
        match value >> 4 {
            1 => return Some(DeclaredFontClass::Serif),
            2 => return Some(DeclaredFontClass::SansSerif),
            3 => return Some(DeclaredFontClass::Monospace),
            _ => {}
        }
    }
    let panose = panose?.trim();
    if panose.len() < 4 || u8::from_str_radix(&panose[0..2], 16).ok()? != 2 {
        return None;
    }
    match u8::from_str_radix(&panose[2..4], 16).ok()? {
        11..=13 | 15 => Some(DeclaredFontClass::SansSerif),
        2..=10 => Some(DeclaredFontClass::Serif),
        _ => None,
    }
}

/// What the parts of a presentation say about the fonts they name, keyed by
/// lowercased family name.
#[derive(Debug, Default)]
pub(crate) struct DeclaredFonts {
    pub(crate) classes: HashMap<String, DeclaredFontClass>,
    /// The face that PowerPoint takes for a missing font of a character set.
    pub(crate) alternate_names: HashMap<String, String>,
}

/// What PowerPoint for Mac 16.118 prints in place of a missing font whose
/// `@charset` is `charset`, a signed byte. It takes Calibri for the others that
/// were tried: none, 0, 1, 2 and -52 (Cyrillic).
fn powerpoint_face_of_charset(charset: i8) -> Option<&'static str> {
    match charset {
        -128 => Some("Yu Gothic"),
        -127 => Some("Malgun Gothic"),
        -122 => Some("Microsoft YaHei"),
        -120 => Some("Microsoft JhengHei"),
        -78 => Some("Arial"),
        _ => None,
    }
}

/// Collect the class that every `<a:latin>` of a part states for its family, and
/// the character set that it, `<a:ea>` and `<a:cs>` state.
///
/// One sweep per part beats threading the attributes through each of the ten
/// places a run's typeface is read, and the answer is the same: neither varies
/// by where a family is named.
pub(crate) fn scan_declared_fonts(xml: &str, out: &mut DeclaredFonts) {
    let mut reader: Reader<&[u8]> = Reader::from_str(xml);
    loop {
        match reader.read_event() {
            Ok(Event::Empty(ref e)) | Ok(Event::Start(ref e))
                if matches!(e.local_name().as_ref(), b"latin" | b"ea" | b"cs") =>
            {
                let Some(typeface) = get_attr_str(e, b"typeface") else {
                    continue;
                };
                // `+mn-lt`/`+mj-lt` name the theme's slot, not a face.
                if typeface.starts_with('+') || typeface.trim().is_empty() {
                    continue;
                }
                let family: String = typeface.trim().to_ascii_lowercase();
                if let Some(face) = get_attr_str(e, b"charset")
                    .and_then(|charset| charset.trim().parse().ok())
                    .and_then(powerpoint_face_of_charset)
                {
                    out.alternate_names
                        .entry(family.clone())
                        .or_insert_with(|| face.to_string());
                }
                if e.local_name().as_ref() == b"latin"
                    && let Some(class) = declared_font_class(
                        get_attr_str(e, b"panose").as_deref(),
                        get_attr_str(e, b"pitchFamily").as_deref(),
                    )
                {
                    out.classes.entry(family).or_insert(class);
                }
            }
            Ok(Event::Eof) | Err(_) => break,
            _ => {}
        }
    }
}
