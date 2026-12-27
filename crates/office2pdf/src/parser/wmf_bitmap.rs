//! The bitmaps of a WMF picture (MS-WMF 2.2.2.9, `DeviceIndependentBitmap`) and
//! the raster operations that combine them.
//!
//! Metafiles paint a picture with a transparent background in two or three
//! passes over one rectangle: a mask with AND, then the picture with OR or XOR.
//! SVG has no such operations. For any raster operation, though, each bit of the
//! result is 0, 1, the bit below it or its inverse, so a pass is a pair of
//! masks, `(below & keep) ^ flip`, and passes over the same rectangle make
//! another such pair. What is left at the end is a picture with transparency.

use std::io::Cursor;

/// The largest bitmap that is read. A header of 40 bytes can claim any size.
const MAX_PIXELS: usize = 1 << 24;
const RGB: u32 = 0x00FF_FFFF;
/// A pixel that the bitmap leaves out, as RLE can.
const LEFT_OUT: u32 = 0xFF00_0000;
const BLACK: u32 = 0;

const BI_RGB: u32 = 0;
const BI_RLE8: u32 = 1;
const BI_RLE4: u32 = 2;
const BI_BITFIELDS: u32 = 3;
const CORE_HEADER_SIZE: u32 = 12;
const INFO_HEADER_SIZE: u32 = 40;

/// Pixels as `0xRRGGBB`, rows from the top.
pub(super) struct Bitmap {
    pub(super) width: usize,
    pub(super) height: usize,
    pixels: Vec<u32>,
    /// One bit per pixel, 0 for black and 1 for white: a mask or a stencil
    /// instead of a picture with colors of its own.
    is_stencil: bool,
}

impl Bitmap {
    /// Read a packed DIB. `pixels_left` is what the picture may still decode.
    pub(super) fn read(data: &[u8], pixels_left: &mut usize) -> Option<Self> {
        let header = Header::read(data)?;
        let count: usize = header.width.checked_mul(header.height)?;
        if count == 0 || count > MAX_PIXELS.min(*pixels_left) {
            tracing::debug!(
                width = header.width,
                height = header.height,
                "WMF bitmap skipped for its size"
            );
            return None;
        }
        let bits: &[u8] = data.get(header.bits_offset..)?;
        let mut pixels: Vec<u32> = match header.compression {
            BI_RLE8 | BI_RLE4 => header.read_run_lengths(bits),
            _ => header.read_rows(bits)?,
        };
        *pixels_left -= count;
        if !header.is_top_down {
            // Rows are stored from the bottom.
            let (width, height) = (header.width, header.height);
            for row in 0..height / 2 {
                let (upper, lower) = pixels.split_at_mut((height - 1 - row) * width);
                upper[row * width..(row + 1) * width].swap_with_slice(&mut lower[..width]);
            }
        }
        Some(Self {
            width: header.width,
            height: header.height,
            pixels,
            is_stencil: header.bit_count == 1 && header.palette == [BLACK, RGB],
        })
    }

    /// The bitmap in the colors that GDI gives a stencil: the text color for
    /// its black pixels and the background color for its white ones.
    pub(super) fn in_text_colors(mut self, text: u32, background: u32) -> Self {
        self.pixels = self.colored(text, background).collect();
        self
    }

    fn colored(&self, text: u32, background: u32) -> impl Iterator<Item = u32> + Clone {
        self.pixels.iter().map(move |&pixel| match pixel {
            BLACK if self.is_stencil => text,
            RGB if self.is_stencil => background,
            _ => pixel,
        })
    }

    pub(super) fn is_stencil(&self) -> bool {
        self.is_stencil
    }

    /// The whole bitmap as a PNG file, a stencil in the colors of the text.
    pub(super) fn to_png(&self, text: u32, background: u32) -> Option<Vec<u8>> {
        encode_png(self.width, self.height, self.colored(text, background))
    }
}

struct Header {
    width: usize,
    height: usize,
    is_top_down: bool,
    bit_count: u16,
    compression: u32,
    /// The bits of red, green and blue in a pixel of 16 or 32 bits.
    masks: [u32; 3],
    palette: Vec<u32>,
    bits_offset: usize,
}

impl Header {
    fn read(data: &[u8]) -> Option<Self> {
        let size: u32 = super::read_u32(data, 0)?;
        let is_core: bool = size == CORE_HEADER_SIZE;
        if !is_core && size < INFO_HEADER_SIZE {
            return None;
        }
        let (width, height, bit_count) = if is_core {
            (
                i32::from(super::read_u16(data, 4)?),
                i32::from(super::read_u16(data, 6)?),
                super::read_u16(data, 10)?,
            )
        } else {
            (
                super::read_i32(data, 4)?,
                super::read_i32(data, 8)?,
                super::read_u16(data, 14)?,
            )
        };
        let compression: u32 = if is_core {
            BI_RGB
        } else {
            super::read_u32(data, 16)?
        };
        let colors_used: usize = if is_core {
            0
        } else {
            super::read_u32(data, 32)? as usize
        };
        let is_supported: bool = matches!(
            (compression, bit_count),
            (BI_RGB, 1 | 4 | 8 | 16 | 24 | 32)
                | (BI_RLE8, 8)
                | (BI_RLE4, 4)
                | (BI_BITFIELDS, 16 | 32)
        );
        if !is_supported || width <= 0 {
            tracing::debug!(compression, bit_count, width, "WMF bitmap skipped");
            return None;
        }

        let mut offset: usize = size as usize;
        let masks: [u32; 3] = match (compression, bit_count) {
            (BI_BITFIELDS, _) => {
                // The masks follow a header of 40 bytes and are part of a longer
                // one, at the same place in the data.
                if size == INFO_HEADER_SIZE {
                    offset += 12;
                }
                [
                    super::read_u32(data, 40)?,
                    super::read_u32(data, 44)?,
                    super::read_u32(data, 48)?,
                ]
            }
            (_, 16) => [0x7C00, 0x03E0, 0x001F],
            _ => [0x00FF_0000, 0x0000_FF00, 0x0000_00FF],
        };

        let entry_size: usize = if is_core { 3 } else { 4 };
        let entries: usize = match bit_count {
            1 | 4 | 8 if colors_used == 0 => 1 << bit_count,
            1 | 4 | 8 => colors_used.min(1 << bit_count),
            _ => colors_used,
        };
        let bits_offset: usize = offset.checked_add(entries.checked_mul(entry_size)?)?;
        let palette: Vec<u32> = if bit_count <= 8 {
            data.get(offset..bits_offset)?
                .chunks_exact(entry_size)
                .map(|entry| rgb(entry[2], entry[1], entry[0]))
                .collect()
        } else {
            Vec::new()
        };
        Some(Self {
            width: usize::try_from(width).ok()?,
            height: usize::try_from(height.unsigned_abs()).ok()?,
            is_top_down: height < 0,
            bit_count,
            compression,
            masks,
            palette,
            bits_offset,
        })
    }

    fn color(&self, index: usize) -> u32 {
        self.palette.get(index).copied().unwrap_or(BLACK)
    }

    /// Rows without compression, in the order of the file. Rows that a file cut
    /// short does not have stay left out.
    fn read_rows(&self, bits: &[u8]) -> Option<Vec<u32>> {
        let stride: usize = self
            .width
            .checked_mul(usize::from(self.bit_count))?
            .div_ceil(32)
            * 4;
        if bits.len() < stride {
            return None;
        }
        let mut pixels: Vec<u32> = vec![LEFT_OUT; self.width * self.height];
        for (row, target) in bits
            .chunks_exact(stride)
            .zip(pixels.chunks_exact_mut(self.width))
        {
            for (x, pixel) in target.iter_mut().enumerate() {
                *pixel = match self.bit_count {
                    1 => self.color(usize::from(row[x / 8] >> (7 - x % 8) & 1)),
                    4 => self.color(usize::from(row[x / 2] >> (4 * (1 - x % 2)) & 0xF)),
                    8 => self.color(usize::from(row[x])),
                    16 => self.masked(u32::from(u16::from_le_bytes([row[x * 2], row[x * 2 + 1]]))),
                    24 => rgb(row[x * 3 + 2], row[x * 3 + 1], row[x * 3]),
                    _ => self.masked(u32::from_le_bytes([
                        row[x * 4],
                        row[x * 4 + 1],
                        row[x * 4 + 2],
                        row[x * 4 + 3],
                    ])),
                };
            }
        }
        Some(pixels)
    }

    /// The color in a pixel that packs its channels under [`Header::masks`].
    fn masked(&self, value: u32) -> u32 {
        let [red, green, blue] = self.masks.map(|mask| {
            if mask == 0 {
                return 0;
            }
            let shift: u32 = mask.trailing_zeros();
            let full: u64 = u64::from(mask >> shift);
            (u64::from((value & mask) >> shift) * 255 / full) as u8
        });
        rgb(red, green, blue)
    }

    /// RLE4 and RLE8 (MS-WMF 3.1.6), in the order of the file.
    fn read_run_lengths(&self, bits: &[u8]) -> Vec<u32> {
        let mut pixels: Vec<u32> = vec![LEFT_OUT; self.width * self.height];
        let mut x: usize = 0;
        let mut y: usize = 0;
        let mut offset: usize = 0;
        let is_rle4: bool = self.compression == BI_RLE4;
        while let Some(&[count, value]) = bits.get(offset..offset + 2)
            && y < self.height
        {
            offset += 2;
            let mut put = |x: &mut usize, index: u8| {
                if *x < self.width {
                    pixels[y * self.width + *x] = self.color(usize::from(index));
                }
                *x += 1;
            };
            let nibble = |byte: u8, position: usize| -> u8 {
                if position.is_multiple_of(2) {
                    byte >> 4
                } else {
                    byte & 0xF
                }
            };
            match (count, value) {
                (0, 0) => {
                    x = 0;
                    y += 1;
                }
                (0, 1) => break,
                (0, 2) => {
                    let Some(&[right, down]) = bits.get(offset..offset + 2) else {
                        break;
                    };
                    offset += 2;
                    x += usize::from(right);
                    y += usize::from(down);
                }
                (0, literal) => {
                    let literal: usize = usize::from(literal);
                    let length: usize = if is_rle4 {
                        literal.div_ceil(2)
                    } else {
                        literal
                    };
                    let Some(run) = bits.get(offset..offset + length) else {
                        break;
                    };
                    for position in 0..literal {
                        if is_rle4 {
                            put(&mut x, nibble(run[position / 2], position));
                        } else {
                            put(&mut x, run[position]);
                        }
                    }
                    // A literal run is padded to a word.
                    offset += length.next_multiple_of(2);
                }
                (count, value) => {
                    for position in 0..usize::from(count) {
                        let index: u8 = if is_rle4 {
                            nibble(value, position)
                        } else {
                            value
                        };
                        put(&mut x, index);
                    }
                }
            }
        }
        pixels
    }
}

/// The part of a bitmap that a record paints, inside the bitmap.
#[derive(Clone, Copy)]
pub(super) struct Part {
    pub(super) x: usize,
    pub(super) y: usize,
    pub(super) width: usize,
    pub(super) height: usize,
}

/// How a raster operation reads its operands: the byte of a `ROP3` code that
/// lists the result for each of pattern, source and destination.
#[derive(Clone, Copy)]
pub(super) struct RasterOperation(u8);

impl RasterOperation {
    pub(super) fn from_code(code: u32) -> Self {
        Self((code >> 16) as u8)
    }

    pub(super) fn is_pattern_copy(self) -> bool {
        self.0 == 0xF0
    }

    /// Whether the bitmap does not matter.
    pub(super) fn ignores_source(self) -> bool {
        (self.0 >> 2 ^ self.0) & 0b0011_0011 == 0
    }

    /// `(keep, flip)`: the result is `(destination & keep) ^ flip`.
    pub(super) fn masks(self, pattern: u32, source: u32) -> (u32, u32) {
        let mut keep: u32 = 0;
        let mut flip: u32 = 0;
        for case in 0..4u8 {
            let pattern_bits: u32 = if case & 2 != 0 { pattern } else { !pattern };
            let source_bits: u32 = if case & 1 != 0 { source } else { !source };
            let here: u32 = pattern_bits & source_bits & RGB;
            let over_black: bool = self.0 >> (case * 2) & 1 != 0;
            let over_white: bool = self.0 >> (case * 2 + 1) & 1 != 0;
            if over_black {
                flip |= here;
            }
            if over_black != over_white {
                keep |= here;
            }
        }
        (keep, flip)
    }
}

/// Passes over one rectangle: `(below & keep) ^ flip` for each pixel.
pub(super) struct Layer {
    pub(super) width: usize,
    pub(super) height: usize,
    keep: Vec<u32>,
    flip: Vec<u32>,
}

impl Layer {
    pub(super) fn new(
        bitmap: &Bitmap,
        part: Part,
        (mirror_x, mirror_y): (bool, bool),
        operation: RasterOperation,
        pattern: u32,
    ) -> Self {
        let mut keep: Vec<u32> = Vec::with_capacity(part.width * part.height);
        let mut flip: Vec<u32> = Vec::with_capacity(part.width * part.height);
        for y in 0..part.height {
            let row: usize = if mirror_y { part.height - 1 - y } else { y };
            let start: usize = (part.y + row) * bitmap.width + part.x;
            let source: &[u32] = &bitmap.pixels[start..start + part.width];
            for x in 0..part.width {
                let column: usize = if mirror_x { part.width - 1 - x } else { x };
                let (keep_pixel, flip_pixel) = match source[column] {
                    LEFT_OUT => (RGB, 0),
                    pixel => operation.masks(pattern, pixel),
                };
                keep.push(keep_pixel);
                flip.push(flip_pixel);
            }
        }
        Self {
            width: part.width,
            height: part.height,
            keep,
            flip,
        }
    }

    /// Add a later pass of the same size.
    pub(super) fn add(&mut self, later: &Self) {
        let passes = later.keep.iter().zip(&later.flip);
        for ((keep, flip), (later_keep, later_flip)) in
            self.keep.iter_mut().zip(&mut self.flip).zip(passes)
        {
            *keep &= later_keep;
            *flip = *flip & later_keep ^ later_flip;
        }
    }

    /// The layer as a PNG file, or `None` when nothing of it shows.
    ///
    /// A pixel that only changes what is below it, such as one of a lone XOR,
    /// gets the color it has over white, the usual paper.
    pub(super) fn to_png(&self) -> Option<Vec<u8>> {
        let pixels = self
            .keep
            .iter()
            .zip(&self.flip)
            .map(|(&keep, &flip)| match (keep, flip) {
                (RGB, 0) => LEFT_OUT,
                _ => keep ^ flip,
            });
        if pixels.clone().all(|pixel| pixel == LEFT_OUT) {
            return None;
        }
        encode_png(self.width, self.height, pixels)
    }
}

fn encode_png(
    width: usize,
    height: usize,
    pixels: impl Iterator<Item = u32> + Clone,
) -> Option<Vec<u8>> {
    let (width_px, height_px) = (u32::try_from(width).ok()?, u32::try_from(height).ok()?);
    let is_opaque: bool = pixels.clone().all(|pixel| pixel != LEFT_OUT);
    let mut bytes: Vec<u8> = Vec::with_capacity(width * height * if is_opaque { 3 } else { 4 });
    for pixel in pixels {
        let [_, red, green, blue] = pixel.to_be_bytes();
        bytes.extend_from_slice(&[red, green, blue]);
        if !is_opaque {
            bytes.push(if pixel == LEFT_OUT { 0 } else { 0xFF });
        }
    }
    let image: image::DynamicImage = if is_opaque {
        image::RgbImage::from_raw(width_px, height_px, bytes)?.into()
    } else {
        image::RgbaImage::from_raw(width_px, height_px, bytes)?.into()
    };
    let mut png = Cursor::new(Vec::new());
    image.write_to(&mut png, image::ImageFormat::Png).ok()?;
    Some(png.into_inner())
}

/// A PNG file as the address of an SVG `<image>`.
pub(super) fn data_url(png: &[u8]) -> String {
    const ALPHABET: &[u8; 64] = b"ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/";
    let mut url = String::with_capacity(22 + png.len().div_ceil(3) * 4);
    url.push_str("data:image/png;base64,");
    for chunk in png.chunks(3) {
        let bits: u32 = chunk.iter().enumerate().fold(0, |bits, (index, &byte)| {
            bits | u32::from(byte) << (16 - 8 * index)
        });
        for index in 0..4 {
            if index <= chunk.len() {
                url.push(char::from(
                    ALPHABET[(bits >> (18 - 6 * index) & 0x3F) as usize],
                ));
            } else {
                url.push('=');
            }
        }
    }
    url
}

fn rgb(red: u8, green: u8, blue: u8) -> u32 {
    u32::from_be_bytes([0, red, green, blue])
}
