//! The room of a `wp:inline` picture on its line, and where the picture lies in it.

use crate::ir::{ImageData, ImageFillRect, Insets};

/// The side of a picture that states no `a:xfrm`. Word draws it an inch wide and high,
/// whatever its extent and its pixels are.
const UNSTATED_SIDE_PT: f64 = 72.0;

/// Two sizes closer than this are the same. Word rounds the extent and the transform of a
/// resized picture on its own.
const SAME_SIZE_PT: f64 = 0.05;

/// What a `wp:inline` with one picture or chart states of its size and its position.
#[derive(Clone, Copy, Debug, Default, PartialEq)]
pub(super) struct InlinePicture {
    /// `wp:extent`, in points.
    pub(super) extent_pt: (f64, f64),
    /// `wp:effectExtent`: what the drawing paints outside its extent.
    pub(super) effect_extent: Insets,
    /// The picture's `a:xfrm`, if it has one.
    pub(super) transform: Option<PictureTransform>,
    /// Whether the extent of a picture that lies on its side stays upright
    /// ([`turned_extents_stay_upright`]).
    pub(super) turned_extent_stays_upright: bool,
}

/// The `a:xfrm` of a picture.
#[derive(Clone, Copy, Debug, Default, PartialEq)]
pub(super) struct PictureTransform {
    /// `a:ext`, in points; zero where it is missing.
    pub(super) size_pt: (f64, f64),
    /// Clockwise, from 0 to 360.
    pub(super) rotation_deg: f64,
    pub(super) flip_h: bool,
    pub(super) flip_v: bool,
}

/// Whether a drawing turned by this angle lies on its side for Word: from 45 to below 135
/// degrees and from 225 to below 315.
pub(super) fn lies_on_its_side(rotation_deg: f64) -> bool {
    (45.0..135.0).contains(&rotation_deg.rem_euclid(180.0))
}

/// Whether Word leaves the extent of a turned inline picture as it is, also where the picture
/// lies on its side.
///
/// Word 2007 did, and Word for Mac 16.118 does so for a document of its compatibility mode,
/// 12, and for one that states no mode. It swaps the sides in the modes 11, 14 and 15.
pub(super) fn turned_extents_stay_upright(compatibility_mode: Option<u32>) -> bool {
    matches!(compatibility_mode, None | Some(12))
}

/// Give the picture the room that Word gives it on its line, and its place in that room.
///
/// Measured in Word for Mac 16.118 (issues #3038, #3039). The extent is the room. The
/// picture is scaled evenly until it fits into it and stands at its top left. A turn does
/// not scale it: the extent, swapped when the picture lies on its side, and the effect
/// extent around it are the room, the unturned extent is centred in the swapped one, and
/// the picture turns about its own centre. A transform without a width or a height draws
/// nothing.
///
/// TODO(#2345): Word adds the effect extent of an upright picture as well.
pub(super) fn seat_inline_picture(image: &mut ImageData, picture: &InlinePicture) {
    let (extent_width, extent_height) = picture.extent_pt;
    if extent_width <= 0.0 || extent_height <= 0.0 {
        return;
    }
    let transform: PictureTransform = picture.transform.unwrap_or(PictureTransform {
        size_pt: (UNSTATED_SIDE_PT, UNSTATED_SIDE_PT),
        ..PictureTransform::default()
    });
    let (width, height) = transform.size_pt;
    let is_same = |a: f64, b: f64| (a - b).abs() <= SAME_SIZE_PT;
    let agrees: bool = is_same(width, extent_width) && is_same(height, extent_height);
    let frame: (f64, f64) = if agrees {
        transform.size_pt
    } else {
        picture.extent_pt
    };
    let (width, height) = if agrees || picture.transform.is_none() {
        (width, height)
    } else if width > 0.0 && height > 0.0 {
        let scale: f64 = (extent_width / width).min(extent_height / height);
        (width * scale, height * scale)
    } else {
        (0.0, 0.0)
    };

    let is_turned: bool = transform.rotation_deg != 0.0;
    let is_swapped: bool =
        lies_on_its_side(transform.rotation_deg) && !picture.turned_extent_stays_upright;
    let extent: (f64, f64) = if is_swapped {
        (frame.1, frame.0)
    } else {
        frame
    };
    let effect: Insets = if is_turned {
        picture.effect_extent
    } else {
        Insets::default()
    };
    let room: (f64, f64) = (
        extent.0 + effect.left + effect.right,
        extent.1 + effect.top + effect.bottom,
    );
    let left: f64 = effect.left + (extent.0 - frame.0) / 2.0;
    let top: f64 = effect.top + (extent.1 - frame.1) / 2.0;
    let right: f64 = room.0 - left - width;
    let bottom: f64 = room.1 - top - height;

    image.width = Some(room.0);
    image.height = Some(room.1);
    image.rotation_deg = is_turned.then_some(transform.rotation_deg);
    image.flip_h = transform.flip_h;
    image.flip_v = transform.flip_v;
    image.fill_rect = [left, top, right, bottom]
        .iter()
        .any(|gap| !is_same(*gap, 0.0))
        .then_some(ImageFillRect {
            left: left / room.0,
            top: top / room.1,
            right: right / room.0,
            bottom: bottom / room.1,
        });
}
