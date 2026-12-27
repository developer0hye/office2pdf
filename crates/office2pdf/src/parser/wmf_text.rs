//! `META_TEXTOUT` and `META_EXTTEXTOUT` in WMF pictures.
//!
//! PowerPoint and Word for Mac place this text as GDI does, unlike the text of
//! an EMF (see `pptx_emf_text.rs`). In PDF exports of probe files:
//!
//! - a height below zero is the em size; one above zero is the height of a line,
//!   the `usWinAscent` and `usWinDescent` of the face;
//! - the reference point is at the top of the line, at its bottom or on the
//!   baseline, without any line gap;
//! - the `Dx` array sets the advance of each character;
//! - right and center alignment use the width that the text has;
//! - an opaque background covers the line under the text;
//! - the size follows the y axis, and a turned axis does not turn the text.

use std::collections::HashMap;
use std::fmt::Write;

use super::{
    Clip, Color, Player, Point, Rect, corners, normalized, number, polygon, read_f64, read_i16,
    read_u16,
};
use crate::parser::emf::text::{escape, family_list};
use crate::render::font_subst::symbols_to_draw;
use crate::symbol_fonts::{is_symbol_font, symbol_character};

const TA_UPDATE_CP: u16 = 0x01;
const TA_HORIZONTAL_MASK: u16 = 0x06;
const TA_RIGHT: u16 = 0x02;
const TA_CENTER: u16 = 0x06;
const TA_VERTICAL_MASK: u16 = 0x18;
const TA_BOTTOM: u16 = 0x08;
const TA_BASELINE: u16 = 0x18;
const ETO_OPAQUE: u16 = 0x0002;
const ETO_CLIPPED: u16 = 0x0004;
const ETO_GLYPH_INDEX: u16 = 0x0010;
const ETO_PDY: u16 = 0x2000;

const SYMBOL_CHARSET: u8 = 2;
/// The size of a `LOGFONT` before the name of the face.
const FONT_FACE_OFFSET: usize = 18;
const FONT_FACE_SIZE: usize = 32;
/// The system font, which text has until a record selects another one.
const SYSTEM_FONT_HEIGHT: f64 = 16.0;
/// What native exports draw it with, by its name as well.
const SYSTEM_FONT_FACE: &str = "Arial";
const BOLD_WEIGHT: i16 = 600;

/// How far the pen may be from its `Dx` position before the text gets a new
/// start, in em. Whole words then stay one piece in the text of the PDF.
const PEN_TOLERANCE_EM: f64 = 0.03;

/// What the text needs to know about a face, in em.
#[derive(Clone, Copy)]
pub(super) struct Metrics {
    /// `usWinAscent` and `usWinDescent`.
    pub(super) line: fn(&str) -> Option<(f64, f64)>,
    /// The advance of each character of a text, for a bold face or a regular one.
    pub(super) advances: fn(&str, bool, &str) -> Option<Vec<f64>>,
    /// Whether a symbol font has a glyph for its private character.
    pub(super) has_symbol: fn(&str, char) -> bool,
}

pub(super) const SYSTEM_METRICS: Metrics = Metrics {
    line: |family| {
        crate::render::pdf::font_chart_band_metrics_em(family)
            .map(|(ascent, descent, _)| (ascent, descent))
    },
    advances: crate::render::pdf::glyph_advances_em,
    has_symbol: crate::render::pdf::installed_font_has_symbol,
};

pub(super) struct Font {
    height: f64,
    escapement: f64,
    weight: i16,
    is_italic: bool,
    is_underlined: bool,
    is_struck_out: bool,
    charset: u8,
    face: String,
}

impl Font {
    /// TODO(lfWidth): a width other than zero stretches the glyphs. The files in
    /// the corpora set it only for the system font, which they do not write in.
    pub(super) fn read(body: &[u8]) -> Option<Self> {
        let &[italic, underline, strikeout, charset] = body.get(10..14)? else {
            return None;
        };
        let face: &[u8] = body.get(FONT_FACE_OFFSET..)?;
        let face: &[u8] = &face[..face.len().min(FONT_FACE_SIZE)];
        let face: &[u8] = face.split(|&byte| byte == 0).next().unwrap_or_default();
        let face: String = decode(face, charset);
        let face: String = if face.eq_ignore_ascii_case("System") {
            SYSTEM_FONT_FACE.to_string()
        } else {
            face
        };
        Some(Self {
            height: read_f64(body, 0)?,
            escapement: read_f64(body, 4)?,
            weight: read_i16(body, 8)?,
            is_italic: italic != 0,
            is_underlined: underline != 0,
            is_struck_out: strikeout != 0,
            charset,
            face,
        })
    }

    fn system() -> Self {
        Self {
            height: SYSTEM_FONT_HEIGHT,
            escapement: 0.0,
            weight: 700,
            is_italic: false,
            is_underlined: false,
            is_struck_out: false,
            charset: 0,
            face: SYSTEM_FONT_FACE.to_string(),
        }
    }
}

/// The text of a record, before a font gives it characters.
pub(super) struct Run<'a> {
    position: Point,
    options: u16,
    /// Two opposite corners.
    rect: Option<(Point, Point)>,
    text: &'a [u8],
    /// The advance of each byte, in logical units.
    advances: Option<Vec<f64>>,
}

impl<'a> Run<'a> {
    pub(super) fn read_text_out(body: &'a [u8]) -> Option<Self> {
        let length: usize = usize::from(read_u16(body, 0)?);
        Some(Self {
            position: super::read_yx(body, 2 + length.next_multiple_of(2))?,
            options: 0,
            rect: None,
            text: body.get(2..2 + length)?,
            advances: None,
        })
    }

    pub(super) fn read_ext_text_out(body: &'a [u8]) -> Option<Self> {
        let length: usize = usize::from(read_u16(body, 4)?);
        let options: u16 = read_u16(body, 6)?;
        let mut offset: usize = 8;
        let rect: Option<(Point, Point)> = if options & (ETO_OPAQUE | ETO_CLIPPED) != 0 {
            offset += 8;
            Some((
                (read_f64(body, 8)?, read_f64(body, 10)?),
                (read_f64(body, 12)?, read_f64(body, 14)?),
            ))
        } else {
            None
        };
        let text: &[u8] = body.get(offset..offset + length)?;
        offset += length.next_multiple_of(2);
        // With ETO_PDY each advance has a y part after it.
        let step: usize = if options & ETO_PDY != 0 { 4 } else { 2 };
        let advances: Option<Vec<f64>> = (0..length)
            .map(|index| read_f64(body, offset + index * step))
            .collect();
        Some(Self {
            position: super::read_yx(body, 0)?,
            options,
            rect,
            text,
            advances: advances.filter(|_| length > 0),
        })
    }
}

/// A line of text in the units of the SVG document, from its left end.
struct Line {
    characters: Vec<char>,
    /// The advance of each character in em, or half an em where that is not known.
    advances: Vec<f64>,
    /// Where each character starts and the last one ends, if the record says so.
    positions: Option<Vec<f64>>,
    width: f64,
}

impl Player {
    pub(super) fn paint_text(&mut self, run: &Run<'_>) -> Option<()> {
        let mut clip = self.state.clip.clone();
        if let Some((from, to)) = run.rect {
            let rect: Rect = normalized(self.point(from), self.point(to));
            if run.options & ETO_OPAQUE != 0 {
                let color: Color = self.state.background;
                self.fill_rect(rect, &color.hex());
            }
            if run.options & ETO_CLIPPED != 0 {
                clip = Some(Clip::intersection(clip.as_ref(), rect));
            }
        }
        if run.text.is_empty() {
            return Some(());
        }
        if run.options & ETO_GLYPH_INDEX != 0 {
            // The numbers name glyphs of one font, not characters.
            return None;
        }

        let font = self.state.font.clone();
        let system: Font;
        let font: &Font = match &font {
            Some(font) => font,
            None => {
                system = Font::system();
                &system
            }
        };
        let (signed_scale_x, scale_y) = self.scale();
        let (scale_x, scale_y) = (signed_scale_x.abs(), scale_y.abs());
        let (ascent, descent) = (self.metrics.line)(&font.face)
            .filter(|(ascent, descent)| ascent + descent > 0.0)
            .unwrap_or((0.9, 0.2));
        let size: f64 = scale_y
            * if font.height < 0.0 {
                -font.height
            } else if font.height > 0.0 {
                font.height / (ascent + descent)
            } else {
                SYSTEM_FONT_HEIGHT
            };

        let align: u16 = self.state.text_align;
        let moves: bool = align & TA_UPDATE_CP != 0;
        let position: Point = if moves {
            self.state.position
        } else {
            run.position
        };
        let reference: Point = self.point(position);
        let line: Line = self.line(run, font, size, scale_x);
        if moves && align & TA_HORIZONTAL_MASK == 0 && scale_x > 0.0 {
            // Native exports leave the position where it is for text that ends
            // or has its middle there.
            // The text runs to the right on an axis to the left too.
            self.state.position.0 += line.width / signed_scale_x;
        }

        let left: f64 = reference.0
            - match align & TA_HORIZONTAL_MASK {
                TA_CENTER => line.width / 2.0,
                TA_RIGHT => line.width,
                _ => 0.0,
            };
        let baseline: f64 = reference.1
            + match align & TA_VERTICAL_MASK {
                TA_BASELINE => 0.0,
                TA_BOTTOM => -descent * size,
                _ => ascent * size,
            };
        self.include([reference]);

        let mut markup = String::new();
        let rotation: Option<String> = (font.escapement != 0.0).then(|| {
            format!(
                "rotate({} {} {})",
                number(-font.escapement / 10.0),
                number(reference.0),
                number(reference.1)
            )
        });
        if let Some(rotation) = &rotation {
            let _ = write!(markup, "<g transform=\"{rotation}\">");
        }
        if self.state.is_background_opaque && line.width > 0.0 {
            let behind: Rect = [
                left,
                baseline - ascent * size,
                left + line.width,
                baseline + descent * size,
            ];
            let _ = write!(
                markup,
                "<path d=\"{}\" fill=\"{}\"/>",
                polygon(&corners(behind), true),
                self.state.background.hex()
            );
        }
        self.write_text(&mut markup, &line, font, (left, baseline), size, scale_x);
        if rotation.is_some() {
            markup.push_str("</g>");
        }
        markup.push('\n');
        self.paint_pending();
        self.write(&markup, clip.as_ref());
        Some(())
    }

    /// The characters of a run and where they go.
    fn line(&self, run: &Run<'_>, font: &Font, size: f64, scale_x: f64) -> Line {
        let is_symbol: bool = font.charset == SYMBOL_CHARSET || is_symbol_font(&font.face);
        let is_bold: bool = font.weight >= BOLD_WEIGHT;
        let advance = |character: char| -> Option<f64> {
            (self.metrics.advances)(&font.face, is_bold, &character.to_string())?
                .first()
                .copied()
        };
        // A run can be long, and each look at the font takes a while, so every
        // character is looked up once.
        let characters: Vec<char> = if is_symbol {
            let mut drawn: HashMap<u8, char> = HashMap::new();
            run.text
                .iter()
                .map(|&code| {
                    *drawn
                        .entry(code)
                        .or_insert_with(|| self.drawn_symbol(font, code))
                })
                .collect()
        } else {
            decode(run.text, font.charset).chars().collect()
        };
        let mut known: HashMap<char, f64> = HashMap::new();
        let advances: Vec<f64> = characters
            .iter()
            .map(|&character| {
                *known
                    .entry(character)
                    .or_insert_with(|| advance(character).unwrap_or(0.5))
            })
            .collect();

        // A character of two bytes has the advances of both.
        let positions: Option<Vec<f64>> = run.advances.as_ref().and_then(|advances| {
            let mut positions: Vec<f64> = vec![0.0];
            let mut end: f64 = 0.0;
            let mut index: usize = 0;
            while index < run.text.len() {
                let length: usize = if !is_symbol && is_lead_byte(font.charset, run.text[index]) {
                    2
                } else {
                    1
                };
                end += advances[index..(index + length).min(advances.len())]
                    .iter()
                    .sum::<f64>()
                    * scale_x;
                positions.push(end);
                index += length;
            }
            (positions.len() == characters.len() + 1).then_some(positions)
        });
        let width: f64 = match &positions {
            Some(positions) => positions.last().copied().unwrap_or_default(),
            None => {
                advances.iter().sum::<f64>() * size
                    + self.state.char_extra * scale_x * characters.len() as f64
            }
        };
        Line {
            characters,
            advances,
            positions,
            width: width.max(0.0),
        }
    }

    /// The character that draws the glyph `code` of a symbol font: the private one
    /// where the font has it, or else the common one that looks like it. No font
    /// context is active yet while a document is read, so the installed font has to
    /// tell.
    fn drawn_symbol(&self, font: &Font, code: u8) -> char {
        let symbol: char = symbol_character(&font.face, u32::from(code)).unwrap_or(' ');
        if (self.metrics.has_symbol)(&font.face, symbol) {
            return symbol;
        }
        symbols_to_draw(&font.face, &symbol.to_string())
            .and_then(|(drawn, _)| drawn.chars().next())
            .unwrap_or(symbol)
    }

    fn write_text(
        &self,
        markup: &mut String,
        line: &Line,
        font: &Font,
        (left, baseline): Point,
        size: f64,
        scale_x: f64,
    ) {
        let text: String = line.characters.iter().copied().filter(is_text).collect();
        if text.trim().is_empty() || size <= 0.0 {
            return;
        }
        let _ = write!(
            markup,
            "<text y=\"{}\" font-family=\"{}\" font-size=\"{}\" fill=\"{}\"",
            number(baseline),
            escape(&family_list(&font.face, &text)),
            number(size),
            self.state.text_color.hex()
        );
        if font.weight != 0 && font.weight != 400 {
            let _ = write!(markup, " font-weight=\"{}\"", font.weight.clamp(100, 900));
        }
        if font.is_italic {
            markup.push_str(" font-style=\"italic\"");
        }
        let decoration: &str = match (font.is_underlined, font.is_struck_out) {
            (true, true) => " text-decoration=\"underline line-through\"",
            (true, false) => " text-decoration=\"underline\"",
            (false, true) => " text-decoration=\"line-through\"",
            (false, false) => "",
        };
        markup.push_str(decoration);
        markup.push_str(" xml:space=\"preserve\"");

        let Some(positions) = &line.positions else {
            if self.state.char_extra != 0.0 {
                let spacing: String = number(self.state.char_extra * scale_x);
                let _ = write!(markup, " letter-spacing=\"{spacing}\"");
            }
            let _ = write!(markup, " x=\"{}\">{}</text>", number(left), escape(&text));
            return;
        };
        let _ = write!(markup, " x=\"{}\">", number(left));
        for (start, piece) in self.pieces(line, positions, size) {
            let _ = write!(
                markup,
                "<tspan x=\"{}\">{}</tspan>",
                number(left + start),
                escape(&piece)
            );
        }
        markup.push_str("</text>");
    }

    /// The text in pieces that the font spaces as the record wants, each with its
    /// start.
    fn pieces(&self, line: &Line, positions: &[f64], size: f64) -> Vec<(f64, String)> {
        // Letters that join or run from the right have no pen position of their
        // own, so such a text only has a start.
        let is_simple: bool = !line
            .characters
            .iter()
            .any(|&character| is_shaped(character));
        let mut pieces: Vec<(f64, String)> = Vec::new();
        let mut pen: f64 = 0.0;
        for ((&character, &position), advance) in
            line.characters.iter().zip(positions).zip(&line.advances)
        {
            if is_text(&character) {
                let is_off: bool = (pen - position).abs() > PEN_TOLERANCE_EM * size;
                match pieces.last_mut() {
                    Some((_, piece)) if !(is_simple && is_off) => piece.push(character),
                    _ => {
                        pieces.push((position, character.to_string()));
                        pen = position;
                    }
                }
            }
            pen += advance * size;
        }
        pieces
    }
}

/// Whether `character` can stand in an XML document and shows something.
fn is_text(character: &char) -> bool {
    !character.is_control() && !matches!(character, '\u{FFFE}' | '\u{FFFF}')
}

/// Whether `character` is of a script whose letters change with their neighbours
/// or run from the right.
fn is_shaped(character: char) -> bool {
    matches!(
        character,
        '\u{0300}'..='\u{036F}' | '\u{0590}'..='\u{109F}' | '\u{1780}'..='\u{18AF}'
    )
}

/// Whether `byte` is the first of the two bytes of a character.
fn is_lead_byte(charset: u8, byte: u8) -> bool {
    match charset {
        128 => matches!(byte, 0x81..=0x9F | 0xE0..=0xFC),
        129 | 134 | 136 => matches!(byte, 0x81..=0xFE),
        _ => false,
    }
}

/// Text in the code page of a font's character set.
fn decode(bytes: &[u8], charset: u8) -> String {
    let label: &str = match charset {
        77 => "macintosh",
        128 => "shift_jis",
        129 => "euc-kr",
        134 => "gbk",
        136 => "big5",
        161 => "windows-1253",
        162 => "windows-1254",
        163 => "windows-1258",
        177 => "windows-1255",
        178 => "windows-1256",
        186 => "windows-1257",
        204 => "windows-1251",
        222 => "windows-874",
        238 => "windows-1250",
        // The default character set is that of the machine that shows the file.
        _ => "windows-1252",
    };
    // MIME decoding has every one of these.
    let mut message: Vec<u8> = format!(
        "Content-Type: text/plain; charset={label}\r\nContent-Transfer-Encoding: 8bit\r\n\r\n"
    )
    .into_bytes();
    message.extend_from_slice(bytes);
    mailparse::parse_mail(&message)
        .and_then(|message| message.get_body())
        .unwrap_or_else(|_| bytes.iter().map(|&byte| char::from(byte)).collect())
}
