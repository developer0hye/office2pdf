use std::io::Cursor;
use std::sync::LazyLock;

use typst::foundations::Bytes;
use typst::visualize::{ExchangeFormat, RasterImage};

use super::{ConvertWarning, DocxImageAsset, ImageFormat};

/// A picture for the renderer. PNG and JPEG stay as they are: encoding a
/// photograph again as PNG takes long, and makes the PDF twenty times larger.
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

/// The JPEG without its notes: the renderer would follow the orientation in the
/// Exif, which Word ignores. `None` if it is not RGB or grey: CMYK needs converting.
fn plain_jpeg(data: &[u8]) -> Option<Vec<u8>> {
    let mut rest = data.strip_prefix(&[0xff, 0xd8])?;
    let mut plain = vec![0xff, 0xd8];
    let mut has_plain_colors = false;
    while let [0xff, marker, high, low, ..] = *rest {
        if marker == 0xff {
            rest = &rest[1..];
            continue;
        }
        let end = 2 + usize::from(u16::from_be_bytes([high, low]));
        let segment = rest.get(..end).filter(|segment| segment.len() >= 4)?;
        if matches!(marker, 0xc0..=0xc2) {
            has_plain_colors = matches!(segment.get(9), Some(1 | 3));
        }
        if marker == 0xda {
            plain.extend(rest);
            return has_plain_colors.then_some(plain);
        }
        // Exif and other notes: where it was taken, or a smaller copy.
        if !matches!(marker, 0xe1 | 0xed | 0xfe) {
            plain.extend(segment);
        }
        rest = &rest[end..];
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
}
