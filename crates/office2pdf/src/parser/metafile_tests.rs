use std::io::Cursor;

use super::{decode_metafile, has_metafile_extension};
use crate::ir::ImageFormat;

/// A WMF without a placeable header that holds one rectangle.
pub(crate) fn wmf_with_rectangle() -> Vec<u8> {
    let records: [&[i16]; 3] = [
        // META_SETWINDOWEXT, META_RECTANGLE and META_EOF.
        &[5, 0, 0x020C, 100, 200],
        &[7, 0, 0x041B, 90, 190, 10, 10],
        &[3, 0, 0],
    ];
    [1, 9, 0x0300, 0, 0, 0, 0, 0, 0]
        .iter()
        .chain(records.into_iter().flatten())
        .flat_map(|word: &i16| word.to_le_bytes())
        .collect()
}

/// An EMF that holds one rectangle.
pub(crate) fn emf_with_rectangle() -> Vec<u8> {
    let mut data: Vec<u8> = Vec::new();
    let mut record = |record_type: u32, body: &[u8]| {
        data.extend(record_type.to_le_bytes());
        data.extend((body.len() as u32 + 8).to_le_bytes());
        data.extend(body);
    };
    let mut header: Vec<u8> = vec![0; 80];
    header[32..36].copy_from_slice(b" EMF");
    record(1, &header);
    // EMR_SELECTOBJECT with the stock object BLACK_BRUSH, and EMR_RECTANGLE.
    record(39, &[&1u32.to_le_bytes()[..], &[0; 12]].concat());
    record(37, &1u32.to_le_bytes());
    record(43, &[0u32, 0, 50, 40].map(u32::to_le_bytes).concat());
    record(14, &[0; 12]);
    data
}

fn png() -> Vec<u8> {
    let mut png = Cursor::new(Vec::new());
    image::RgbImage::new(2, 2)
        .write_to(&mut png, image::ImageFormat::Png)
        .expect("a PNG");
    png.into_inner()
}

#[test]
fn names_of_metafiles_have_any_case() {
    assert!(has_metafile_extension("media/image1.wmf"));
    assert!(has_metafile_extension("media/image3.WMF"));
    assert!(has_metafile_extension("media/image1.Emf"));
    assert!(!has_metafile_extension("media/image1.png"));
}

#[test]
fn the_content_says_what_a_metafile_part_holds() {
    let svg = |data: &[u8]| {
        let (svg, format) = decode_metafile(data).expect("a picture");
        assert_eq!(format, ImageFormat::Svg);
        String::from_utf8(svg).expect("SVG is text")
    };
    assert!(svg(&wmf_with_rectangle()).contains("viewBox=\"0 0 200 100\""));
    assert!(svg(&emf_with_rectangle()).contains("viewBox=\"0 0 50 40\""));

    assert_eq!(decode_metafile(&png()), Some((png(), ImageFormat::Png)));
    assert_eq!(decode_metafile(b"neither"), None);
    assert_eq!(decode_metafile(&[]), None);
}
