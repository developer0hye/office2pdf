//! `EMR_EXTTEXTOUTW` text as native PowerPoint for Mac paints it (issue #2497).
//!
//! The record layouts follow MS-EMF (`EmrText`, `LogFont`). The placement does
//! not follow GDI: it was measured on PowerPoint 16.115 PDF exports of
//! one-factor EMF probes covering Arial, Calibri, Times New Roman, Tahoma,
//! Verdana, Cambria and Malgun Gothic at 7–50 logical units:
//!
//! - the em size is `|lfHeight|` logical units whatever the height's sign;
//! - glyphs keep the face's own advances: the `Dx` array is ignored, so one
//!   start position per record (which also keeps words whole in the text layer);
//! - `TA_TOP` puts the baseline `round(size × (hhea ascender + line gap))`
//!   below the reference, `TA_BASELINE` `round(size × line gap)` below it, and
//!   `TA_BOTTOM` ends the em box there: `y − size` plus the `TA_TOP` drop;
//! - `TA_RIGHT` and `TA_CENTER` step back `n × round(0.6 × size)` (half of it
//!   for centre), `n` the record's character count, whatever the glyphs, the
//!   `Dx` array or the `Bounds` rectangle say;
//! - `ETO_CLIPPED` clips to the record's rectangle and `ETO_OPAQUE` fills it
//!   with the background colour first.

use std::fmt::Write;

use super::{FaceMetrics, Point, RgbColor, format_number as number, read_i32, read_u32};

const TA_UPDATECP: u32 = 0x1;
const TA_HORIZONTAL_MASK: u32 = 0x6;
const TA_RIGHT: u32 = 0x2;
const TA_CENTER: u32 = 0x6;
const TA_VERTICAL_MASK: u32 = 0x18;
const TA_BOTTOM: u32 = 0x8;
const TA_BASELINE: u32 = 0x18;
const ETO_OPAQUE: u32 = 0x2;
const ETO_CLIPPED: u32 = 0x4;
const ETO_GLYPH_INDEX: u32 = 0x10;
/// Advance per character that right and centre alignment step back, in em.
const ALIGNMENT_ADVANCE_EM: f64 = 0.6;

#[derive(Clone, Debug)]
pub(super) struct EmfFont {
    height: i32,
    escapement: i32,
    weight: i32,
    italic: bool,
    underline: bool,
    strikeout: bool,
    face: String,
}

#[derive(Clone)]
pub(super) struct TextState {
    pub(super) font: Option<EmfFont>,
    pub(super) align: u32,
    pub(super) color: RgbColor,
    pub(super) background: RgbColor,
}

impl Default for TextState {
    fn default() -> Self {
        Self {
            font: None,
            align: 0,
            color: RgbColor::from_colorref(0x0000_0000),
            background: RgbColor::from_colorref(0x00FF_FFFF),
        }
    }
}

/// What one text record paints, in paint order.
pub(super) struct TextPaint {
    /// `ETO_OPAQUE` rectangle `[left, top, right, bottom]` and its colour.
    pub(super) background: Option<([i32; 4], RgbColor)>,
    pub(super) markup: Option<String>,
}

/// Read `EMR_EXTCREATEFONTINDIRECTW`: the object handle and its `LogFont`.
pub(super) fn read_font(body: &[u8]) -> Option<(u32, EmfFont)> {
    let handle = read_u32(body, 0)?;
    let face: Vec<u16> = utf16_units(body.get(32..96)?)
        .take_while(|&unit| unit != 0)
        .collect();
    Some((
        handle,
        EmfFont {
            height: read_i32(body, 4)?,
            escapement: read_i32(body, 12)?,
            weight: read_i32(body, 20)?,
            italic: *body.get(24)? != 0,
            underline: *body.get(25)? != 0,
            strikeout: *body.get(26)? != 0,
            face: String::from_utf16_lossy(&face),
        },
    ))
}

/// Paint one `EMR_EXTTEXTOUTW` record. `None` means the record is malformed.
pub(super) fn paint_text(
    body: &[u8],
    state: &TextState,
    current_point: Option<Point>,
    metrics: fn(&str) -> Option<FaceMetrics>,
    next_clip_id: &mut u32,
) -> Option<TextPaint> {
    let reference = if state.align & TA_UPDATECP != 0 {
        // TODO(#2504): GDI also advances the current position.
        current_point.unwrap_or(Point { x: 0, y: 0 })
    } else {
        Point {
            x: read_i32(body, 28)?,
            y: read_i32(body, 32)?,
        }
    };
    let count = read_u32(body, 36)? as usize;
    let options = read_u32(body, 44)?;
    let rectangle = [
        read_i32(body, 48)?,
        read_i32(body, 52)?,
        read_i32(body, 56)?,
        read_i32(body, 60)?,
    ];
    let has_rectangle = rectangle[2] > rectangle[0] && rectangle[3] > rectangle[1];
    let background =
        (options & ETO_OPAQUE != 0 && has_rectangle).then_some((rectangle, state.background));
    let mut paint = TextPaint {
        background,
        markup: None,
    };

    if options & ETO_GLYPH_INDEX != 0 {
        // Glyph indices name glyphs of one font, not characters.
        tracing::debug!("EMF glyph-index text skipped");
        return Some(paint);
    }
    let Some(font) = state.font.as_ref() else {
        tracing::debug!("EMF text without a selected font skipped");
        return Some(paint);
    };
    let size = f64::from(font.height.unsigned_abs());
    if count == 0 || size == 0.0 {
        return Some(paint);
    }

    // offString counts from the start of the record, before its 8-byte header.
    let start = (read_u32(body, 40)? as usize).checked_sub(8)?;
    let bytes = body.get(start..start.checked_add(count.checked_mul(2)?)?)?;
    let units: Vec<u16> = utf16_units(bytes).collect();
    let text: String = String::from_utf16_lossy(&units)
        .chars()
        .filter(|character| !character.is_control())
        .collect();
    if text.trim().is_empty() {
        return Some(paint);
    }

    let face = metrics(&font.face).unwrap_or(FaceMetrics {
        ascent_with_gap_em: 1.0,
        line_gap_em: 0.0,
    });
    let drop = match state.align & TA_VERTICAL_MASK {
        TA_BASELINE => (size * face.line_gap_em).round(),
        TA_BOTTOM => (size * face.ascent_with_gap_em).round() - size,
        _ => (size * face.ascent_with_gap_em).round(),
    };
    let step = count as f64 * (size * ALIGNMENT_ADVANCE_EM).round();
    let back = match state.align & TA_HORIZONTAL_MASK {
        TA_CENTER => step / 2.0,
        TA_RIGHT => step,
        _ => 0.0,
    };
    let x = f64::from(reference.x) - back;
    let y = f64::from(reference.y) + drop;

    let mut markup = String::new();
    let clip = (options & ETO_CLIPPED != 0 && has_rectangle).then(|| {
        *next_clip_id += 1;
        let id = format!("emf-clip-{next_clip_id}");
        let _ = writeln!(
            markup,
            "  <clipPath id=\"{id}\"><rect x=\"{}\" y=\"{}\" width=\"{}\" height=\"{}\"/></clipPath>",
            rectangle[0],
            rectangle[1],
            rectangle[2] - rectangle[0],
            rectangle[3] - rectangle[1]
        );
        id
    });
    let rotation = (font.escapement != 0).then(|| {
        format!(
            "rotate({} {} {})",
            number(-f64::from(font.escapement) / 10.0),
            reference.x,
            reference.y
        )
    });
    // A clip path applies in the coordinates of the element that names it,
    // rotation included, so a turned run takes its clip from a wrapper.
    let wrap_clip = rotation.is_some() && clip.is_some();
    if wrap_clip && let Some(id) = &clip {
        let _ = write!(markup, "  <g clip-path=\"url(#{id})\">");
    } else {
        markup.push_str("  ");
    }
    let _ = write!(
        markup,
        "<text x=\"{}\" y=\"{}\" font-family=\"{}\" font-size=\"{}\" fill=\"{}\"",
        number(x),
        number(y),
        escape(&family_list(&font.face, &text)),
        number(size),
        state.color.as_svg_hex()
    );
    if font.weight != 0 && font.weight != 400 {
        let _ = write!(markup, " font-weight=\"{}\"", font.weight.clamp(100, 900));
    }
    if font.italic {
        markup.push_str(" font-style=\"italic\"");
    }
    let decorations: Vec<&str> = [
        font.underline.then_some("underline"),
        font.strikeout.then_some("line-through"),
    ]
    .into_iter()
    .flatten()
    .collect();
    if !decorations.is_empty() {
        let _ = write!(markup, " text-decoration=\"{}\"", decorations.join(" "));
    }
    if let Some(rotation) = &rotation {
        let _ = write!(markup, " transform=\"{rotation}\"");
    }
    if !wrap_clip && let Some(id) = &clip {
        let _ = write!(markup, " clip-path=\"url(#{id})\"");
    }
    let _ = write!(markup, " xml:space=\"preserve\">{}</text>", escape(&text));
    if wrap_clip {
        markup.push_str("</g>");
    }
    markup.push('\n');
    paint.markup = Some(markup);
    Some(paint)
}

/// Little-endian UTF-16 code units; a trailing odd byte is ignored.
fn utf16_units(bytes: &[u8]) -> impl Iterator<Item = u16> + '_ {
    let (units, _) = bytes.as_chunks::<2>();
    units.iter().map(|&unit| u16::from_le_bytes(unit))
}

/// The CSS family list for a run: the record's face, then the chain the
/// document emitter would fall back through, so a host without the face
/// paints a metric-compatible substitute rather than Typst's default.
pub(in crate::parser) fn family_list(face: &str, text: &str) -> String {
    crate::render::font_subst::family_chain_for_text(face, None, text)
        .iter()
        .map(|family| {
            let name: String = family.name.replace('\\', "\\\\").replace('\'', "\\'");
            format!("'{name}'")
        })
        .collect::<Vec<_>>()
        .join(", ")
}

pub(in crate::parser) fn escape(value: &str) -> String {
    let mut out = String::with_capacity(value.len());
    for character in value.chars() {
        match character {
            '&' => out.push_str("&amp;"),
            '<' => out.push_str("&lt;"),
            '>' => out.push_str("&gt;"),
            '"' => out.push_str("&quot;"),
            // XML has no way to write these, and one ends the conversion. The name of
            // a face can hold them.
            '\0'..='\u{8}' | '\u{B}' | '\u{C}' | '\u{E}'..='\u{1F}' | '\u{FFFE}' | '\u{FFFF}' => {}
            other => out.push(other),
        }
    }
    out
}
