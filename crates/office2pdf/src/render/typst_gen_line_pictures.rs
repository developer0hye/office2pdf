//! A DOCX picture that stands on a line: turned, mirrored or smaller than the room it has
//! there.

use std::fmt::Write;

use super::{GenCtx, centre_pivot_shift, format_f64, generate_image};
use crate::ir::ImageData;

/// How far a picture may reach over the top and the bottom of its room before it is cut off.
/// The parts of a turned picture's bounds are rounded one by one in the file.
const CUT_TOLERANCE_PT: f64 = 0.05;

/// Write a picture whose `width` and `height` are its room on the line and whose
/// `fill_rect` is its place there.
///
/// The picture is mirrored and turned about its own centre, and the room stays as it is.
/// Word cuts a picture off at the top and the bottom of its line and draws what stands out at
/// the sides (measured in Word for Mac 16.118, issues #3038 and #3039).
///
/// TODO(taller lines): Word cuts at the edges of the line, which a taller neighbour raises
/// and the descent of its text lowers. Here the room of the picture is the measure.
pub(super) fn generate_line_picture(out: &mut String, image: &ImageData, ctx: &mut GenCtx) {
    let rotation: f64 = image.rotation_deg.unwrap_or(0.0);
    let is_plain: bool =
        rotation == 0.0 && !image.flip_h && !image.flip_v && image.fill_rect.is_none();
    let (Some(room_width), Some(room_height), false) = (image.width, image.height, is_plain) else {
        generate_image(out, image, ctx);
        return;
    };
    let place = image.fill_rect.unwrap_or_default();
    let (left, top) = (room_width * place.left, room_height * place.top);
    let width: f64 = room_width - left - room_width * place.right;
    let height: f64 = room_height - top - room_height * place.bottom;
    let _ = write!(
        out,
        "#block(width: {}pt, height: {}pt)[",
        format_f64(room_width),
        format_f64(room_height)
    );
    if width > 0.0 && height > 0.0 {
        let (sin, cos) = rotation.to_radians().sin_cos();
        let half_width: f64 = (width * cos).abs() / 2.0 + (height * sin).abs() / 2.0;
        let half_height: f64 = (width * sin).abs() / 2.0 + (height * cos).abs() / 2.0;
        let (centre_x, centre_y) = (left + width / 2.0, top + height / 2.0);
        let is_cut: bool = centre_y - half_height < -CUT_TOLERANCE_PT
            || centre_y + half_height > room_height + CUT_TOLERANCE_PT;
        // Typst clips all four sides of a box, so the box reaches past the picture at the
        // sides.
        let beside: f64 = (half_width - centre_x)
            .max(centre_x + half_width - room_width)
            .max(0.0);
        let origin: f64 = if is_cut {
            let _ = write!(
                out,
                "#place(top + left, dx: -{}pt)[#block(width: {}pt, height: {}pt, clip: true)[",
                format_f64(beside),
                format_f64(room_width + 2.0 * beside),
                format_f64(room_height)
            );
            beside
        } else {
            0.0
        };
        let (dx, dy) = centre_pivot_shift(width, height, rotation, image.flip_h, image.flip_v);
        let _ = write!(
            out,
            "#place(top + left, dx: {}pt, dy: {}pt)[",
            format_f64(origin + left + dx),
            format_f64(top + dy)
        );
        if rotation != 0.0 {
            let _ = write!(
                out,
                "#rotate({}deg, origin: top + left)[",
                format_f64(rotation)
            );
        }
        let is_mirrored: bool = image.flip_h || image.flip_v;
        if is_mirrored {
            let _ = write!(
                out,
                "#scale(x: {}, y: {}, origin: top + left)[",
                if image.flip_h { "-100%" } else { "100%" },
                if image.flip_v { "-100%" } else { "100%" },
            );
        }
        let upright = ImageData {
            rotation_deg: None,
            flip_h: false,
            flip_v: false,
            fill_rect: None,
            width: Some(width),
            height: Some(height),
            ..image.clone()
        };
        generate_image(out, &upright, ctx);
        if is_mirrored {
            out.push(']');
        }
        if rotation != 0.0 {
            out.push(']');
        }
        out.push(']');
        if is_cut {
            out.push_str("]]");
        }
    }
    out.push_str("]\n");
}
