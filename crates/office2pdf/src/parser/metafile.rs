//! Picture parts that Office stores as Windows metafiles.

use crate::ir::ImageFormat;

/// Whether the name of a picture part says metafile.
pub(crate) fn has_metafile_extension(path: &str) -> bool {
    let path: String = path.to_ascii_lowercase();
    path.ends_with(".emf") || path.ends_with(".wmf")
}

/// A metafile part in a format that Typst draws: SVG for an EMF or a WMF.
///
/// The extension does not say which of the two a part holds, and some parts hold
/// neither: files in use have an EMF or a PNG under the name `.wmf`. Office goes
/// by the content, and so does this. `None` when nothing can be drawn.
pub(crate) fn decode_metafile(data: &[u8]) -> Option<(Vec<u8>, ImageFormat)> {
    if let Some(format) = super::drawingml::validated_raster_format(data) {
        return Some((data.to_vec(), format));
    }
    let svg: Vec<u8> = if is_emf(data) {
        super::emf::convert_emf_to_svg(data)?
    } else {
        super::wmf::convert_wmf_to_svg(data)?
    };
    Some((svg, ImageFormat::Svg))
}

/// An EMF starts with a record of type 1, `EMR_HEADER`. The first words of a WMF
/// never make that number.
fn is_emf(data: &[u8]) -> bool {
    data.starts_with(&1u32.to_le_bytes())
}

#[cfg(test)]
#[path = "metafile_tests.rs"]
pub(crate) mod tests;
