use std::io::Cursor;
use std::sync::LazyLock;

use typst::foundations::Bytes;
use typst::visualize::{ExchangeFormat, RasterImage};

use super::{ConvertWarning, DocxImageAsset, ImageFormat};

/// Retain validated PNGs and the compressed scans of ordinary JPEGs.
/// Re-encoding a photograph as PNG can dominate conversion time and PDF size.
pub(super) fn image_asset(
    data: &[u8],
    relationship_id: &str,
    warnings: &mut Vec<ConvertWarning>,
) -> Option<DocxImageAsset> {
    if data.starts_with(b"\x89PNG\r\n\x1a\n") {
        return Some(normalize_png(data, relationship_id, warnings));
    }
    if let Some(data) = plain_jpeg(data)
        && RasterImage::plain(Bytes::new(data.clone()), ExchangeFormat::Jpg).is_ok()
    {
        return Some(DocxImageAsset {
            data,
            format: ImageFormat::Jpeg,
        });
    }
    let mut png = Cursor::new(Vec::new());
    image::load_from_memory(data)
        .ok()?
        .write_to(&mut png, image::ImageFormat::Png)
        .ok()?;
    Some(DocxImageAsset {
        data: png.into_inner(),
        format: ImageFormat::Png,
    })
}

/// Word places the stored pixels using the drawing transform. Leaving Exif
/// orientation in the stream would also turn them in the renderer. Keep only
/// the first image, with its decoding tables and color headers. Typst checks
/// the result before we use it. Other formats and CMYK go through the PNG path.
fn plain_jpeg(data: &[u8]) -> Option<Vec<u8>> {
    let mut rest = data.strip_prefix(&[0xff, 0xd8])?;
    let mut plain = Vec::with_capacity(data.len());
    plain.extend_from_slice(&[0xff, 0xd8]);
    let mut has_frame = false;
    let mut has_scan = false;
    while let [0xff, marker, ..] = *rest {
        if marker == 0xff {
            rest = &rest[1..];
            continue;
        }
        if marker == 0xd9 {
            plain.extend_from_slice(&[0xff, 0xd9]);
            return has_scan.then_some(plain);
        }
        let length = u16::from_be_bytes(rest.get(2..4)?.try_into().ok()?);
        let (segment, tail) = rest.split_at_checked(2 + usize::from(length))?;
        let payload = segment.get(4..)?;
        rest = tail;
        match marker {
            0xc0..=0xc2 if !has_frame => {
                if payload.first() != Some(&8) || !matches!(payload.get(5), Some(1 | 3)) {
                    return None;
                }
                has_frame = true;
                plain.extend_from_slice(segment);
            }
            0xc4 | 0xdb | 0xdd => plain.extend_from_slice(segment),
            0xda if has_frame => {
                // Stuffed FF bytes and restart markers belong to the scan.
                // Notes can also precede a later scan in the same picture.
                let end = rest
                    .windows(2)
                    .position(|w| w[0] == 0xff && !matches!(w[1], 0x00 | 0xd0..=0xd7 | 0xff))?;
                plain.extend_from_slice(segment);
                plain.extend_from_slice(&rest[..end]);
                rest = &rest[end..];
                has_scan = true;
            }
            0xe0 if payload.starts_with(b"JFIF\0") && payload.len() >= 14 => {
                // Retain density, with zero thumbnail width and height.
                plain.extend_from_slice(&[0xff, 0xe0, 0, 16]);
                plain.extend_from_slice(&payload[..12]);
                plain.extend_from_slice(&[0, 0]);
            }
            0xee if payload.starts_with(b"Adobe") && payload.len() >= 12 => {
                plain.extend_from_slice(&[0xff, 0xee, 0, 14]);
                plain.extend_from_slice(&payload[..12]);
            }
            0xe0..=0xef | 0xfe => {}
            _ => return None,
        }
    }
    None
}

fn normalize_png(
    data: &[u8],
    relationship_id: &str,
    warnings: &mut Vec<ConvertWarning>,
) -> DocxImageAsset {
    // This shares the renderer's memoized decoder and preserves valid PNG color
    // profiles and metadata instead of unnecessarily re-encoding every picture.
    let decoded = RasterImage::plain(Bytes::new(data.to_vec()), ExchangeFormat::Png);
    let data = match decoded {
        Ok(_) => data.to_vec(),
        Err(error) => {
            let recovered = recover_png(data);
            let recovery = if recovered.is_some() {
                "retained decoded samples; unavailable samples are zero-filled"
            } else {
                "black placeholder; original drawing extent retained"
            };
            tracing::warn!(
                format = "DOCX",
                image_relationship_id = relationship_id,
                input_bytes = data.len(),
                reason = %error,
                recovery,
                "Recovered damaged PNG picture"
            );
            warnings.push(ConvertWarning::PartialElement {
                format: "DOCX".to_string(),
                element: "image".to_string(),
                detail: format!("PNG decoding failed: {error}; {recovery}"),
            });
            recovered.unwrap_or_else(|| BLACK_PLACEHOLDER.clone())
        }
    };
    DocxImageAsset {
        data,
        format: ImageFormat::Png,
    }
}

fn recover_png(data: &[u8]) -> Option<Vec<u8>> {
    let mut options = png::DecodeOptions::default();
    // A bad checksum need not destroy otherwise decodable image samples.
    options.set_ignore_checksums(true);
    options.set_ignore_text_chunk(true);
    let mut decoder = png::Decoder::new_with_options(Cursor::new(data), options);
    decoder.set_transformations(png::Transformations::EXPAND);
    let mut reader = decoder.read_info().ok()?;
    let size = reader.output_buffer_size()?;
    // The decoder's limits do not cover the caller's output allocation.
    let allocation_limit = image::Limits::default().max_alloc?;
    if u64::try_from(size).ok()? > allocation_limit {
        return None;
    }
    let (color_type, bit_depth) = reader.output_color_type();
    let mut pixels: Vec<u8> = vec![0; size];
    // next_frame writes each decoded row/pass before reporting a damaged tail.
    // The initialized remainder is deterministic, including Adam7 holes.
    let _frame_result = reader.next_frame(&mut pixels);
    let mut info = reader.info().clone();
    info.color_type = color_type;
    info.bit_depth = bit_depth;
    info.interlaced = false;
    info.palette = None;
    info.trns = None;
    info.bkgd = None;
    info.sbit = None;
    info.animation_control = None;
    info.frame_control = None;
    let mut normalized: Vec<u8> = Vec::new();
    {
        let encoder = png::Encoder::with_info(&mut normalized, info).ok()?;
        let mut writer = encoder.write_header().ok()?;
        writer.write_image_data(&pixels).ok()?;
    }
    Some(normalized)
}

static BLACK_PLACEHOLDER: LazyLock<Vec<u8>> = LazyLock::new(|| {
    let mut data: Vec<u8> = Vec::new();
    {
        let mut encoder = png::Encoder::new(&mut data, 1, 1);
        encoder.set_color(png::ColorType::Rgb);
        encoder.set_depth(png::BitDepth::Eight);
        let mut writer = encoder.write_header().expect("memory-backed PNG header");
        writer
            .write_image_data(&[0, 0, 0])
            .expect("one RGB pixel in a memory-backed PNG");
    }
    data
});

#[cfg(test)]
mod plain_jpeg_tests {
    use super::plain_jpeg;

    fn jpeg(components: u8) -> Vec<u8> {
        let frame = [
            0xff, 0xc0, 0, 11, 8, 0, 9, 0, 9, components, 0, 0, 0, 0xff, 0xda, 0, 2, 1, 0xff, 0xd9,
        ];
        [&[0xff, 0xd8, 0xff, 0xe1, 0, 8][..], b"Exif\0\0", &frame].concat()
    }

    #[test]
    fn leaves_the_notes_out() {
        let plain = plain_jpeg(&jpeg(3)).expect("an RGB JPEG");
        assert_eq!(plain[..4], [0xff, 0xd8, 0xff, 0xc0]);
        assert!(plain.ends_with(&[1, 0xff, 0xd9]));
    }

    #[test]
    fn refuses_cmyk_and_broken_files() {
        assert_eq!(plain_jpeg(&jpeg(4)), None);
        assert_eq!(plain_jpeg(&jpeg(3)[..20]), None);
        assert_eq!(plain_jpeg(&[0xff, 0xd8, 0xff, 0xe0, 0, 0]), None);
    }

    #[test]
    fn rejects_incomplete_scans_and_malformed_inter_scan_lengths() {
        let mut data = jpeg(1);
        data.truncate(data.len() - 2);
        assert_eq!(plain_jpeg(&data), None);
        data.extend_from_slice(&[0xff, 0xe1, 0, 1, 0xff, 0xd9]);
        assert_eq!(plain_jpeg(&data), None);
    }

    #[test]
    fn retains_stuffed_bytes_and_restarts_but_drops_notes_between_scans() {
        let mut data = jpeg(1);
        data.truncate(data.len() - 2);
        data.extend_from_slice(&[0xff, 0x00, 0xe1, 0xff, 0xd0, 2, 0xff, 0xd7, 3]);
        let scan = [0xff, 0xda, 0, 2, 9, 0xff, 0xd9];
        let expected = [&data[..2], &data[12..], &scan].concat();
        data.extend_from_slice(b"\xff\xfe\0\x06note\xff\xe1\0\x06Exif");
        data.extend_from_slice(&scan);
        data.extend_from_slice(b"trailer");
        assert_eq!(plain_jpeg(&data), Some(expected));
    }

    #[test]
    fn keeps_color_headers_without_embedded_thumbnails_or_extra_payloads() {
        let data = jpeg(3);
        let jfif = b"JFIF\0\x01\x02\x01\0H\0H";
        let adobe = b"Adobe\0d\0\0\0\0\x01";
        let mut raw = data[..2].to_vec();
        raw.extend_from_slice(b"\xff\xe0\0\x13");
        raw.extend_from_slice(jfif);
        raw.extend_from_slice(b"\x01\x01RGB\xff\xe0\0\x09JFXX\0XX");
        raw.extend_from_slice(b"\xff\xee\0\x10");
        raw.extend_from_slice(adobe);
        raw.extend_from_slice(b"XX\xff\xe2\0\x07MPF\0X");
        raw.extend_from_slice(&data[12..]);
        let expected = [
            &data[..2],
            b"\xff\xe0\0\x10",
            jfif,
            b"\0\0\xff\xee\0\x0e",
            adobe,
            &data[12..],
        ]
        .concat();
        assert_eq!(plain_jpeg(&raw), Some(expected));
    }
}
