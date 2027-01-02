use super::contexts::{
    DocxConversionContext, DrawingMetadata, InlineGroupExtent, WpgPicture, WpgShapeInfo,
};
use super::inline_picture::seat_inline_picture;
use super::{
    Block, DrawingTextBoxInfo, FloatingImage, FloatingImageVerticalAnchor, FloatingTextBox,
    FrameAnchor, HyperlinkMap, ImageData, ImageMap, ImageParagraphIndent, InlineTextBox, Insets,
    LineSpacing, Run, StyleMap, TextStyle, VmlTextBoxInfo, WordCompatibilityMode, WrapMode,
    convert_labelled_paragraph_blocks, convert_table, convert_table_in_text_box,
    withheld_paragraph_block,
};
use crate::defaults::TYPST_DEFAULT_FONT_SIZE_PT;
use crate::ir::{DrawingDescription, DrawingGroup, LineBox, TextBoxVerticalAlign};
use crate::parser::drawing_description::share_out;
use crate::parser::units::emu_to_pt;

/// The box an inline picture of this size takes on its line. Its bottom edge
/// stands on the baseline.
pub(super) fn inline_picture_box(image: ImageData, width: f64, height: f64) -> InlineTextBox {
    InlineTextBox {
        content: vec![Block::Image(image)],
        width,
        height,
        padding: Insets::default(),
        vertical_align: TextBoxVerticalAlign::Top,
        clip_text: false,
        stroke: None,
        fill: None,
    }
}

/// Hardly any font has a line higher than this.
const HIGHEST_LINE_EM: f64 = 2.0;

/// Give the lines of a paragraph that holds nothing but pictures and spaces their heights,
/// as [`InlineTextBox::paragraph_mark`]s. No glyph gives such a line one.
///
/// Word 16.118.1 (issue #3032) stands the natural line of a font on the baseline of such a
/// line. In a document of Word 2013 or later that is the font of each picture's run. In an
/// earlier one it is the font of the paragraph mark or of the break that ends the line, and
/// of the spaces before a picture; other lines have only what a least or an exact height
/// states. A line of nothing but spaces is in both as high as what ends it, or as their
/// font where the picture behind them does not fit beside them.
///
/// Which line such a picture stands on is not known here. So since Word 2013 the spaces
/// before the first picture between two breaks get their height where that picture is at
/// least [`HIGHEST_LINE_EM`] of their size high, and so higher than their line.
///
/// TODO(spaces before a low picture): since Word 2013 the spaces before a lower picture,
/// or behind another picture, have no height, also where the next picture goes to the next
/// line.
///
/// TODO(large spaces under a multiple): with a multiple above 1 the share below spaces in a
/// larger font than the picture's run makes a shared line higher, unlike Word's.
///
/// TODO(pictures in a large font): in a document of Word 2013 or later the font of its run
/// counts for a picture beside text too, where that font is larger than the text.
pub(super) fn hold_picture_lines(
    runs: &mut Vec<Run>,
    line_spacing: Option<LineSpacing>,
    mode: WordCompatibilityMode,
    mark_style: impl FnOnce() -> TextStyle,
) {
    let is_picture = |run: &Run| {
        run.inline_box
            .as_ref()
            .is_some_and(|inline_box| matches!(inline_box.content[..], [Block::Image(_)]))
    };
    let is_blank = |run: &Run| {
        run.inline_box.is_none()
            && run.footnote.is_none()
            && run.text.chars().all(|c| matches!(c, ' ' | '\n'))
    };
    if !runs.iter().any(is_picture) || !runs.iter().all(|run| is_picture(run) || is_blank(run)) {
        return;
    }
    let mark = |style: TextStyle| Run {
        text: String::new(),
        style,
        href: None,
        footnote: None,
        inline_box: Some(Box::new(InlineTextBox::paragraph_mark())),
    };
    let is_legacy: bool = mode == WordCompatibilityMode::Legacy;
    let states_height: bool = matches!(
        line_spacing,
        Some(LineSpacing::Exact(_) | LineSpacing::AtLeast(_))
    );
    // The pictures, the breaks and the spaces between them, each as a run.
    let mut parts: Vec<Run> = Vec::with_capacity(runs.len());
    for run in runs.drain(..) {
        if is_picture(&run) {
            parts.push(run);
            continue;
        }
        let part = |text: &str| {
            let mut part: Run = run.clone();
            part.text = text.to_string();
            part.style.line_box = Some(LineBox {
                ascent_em: 0.0,
                descent_em: 0.0,
            });
            part
        };
        for line in run.text.split_inclusive('\n') {
            let spaces: &str = line.trim_end_matches('\n');
            parts.extend((!spaces.is_empty()).then(|| part(spaces)));
            parts.extend(line.ends_with('\n').then(|| part("\n")));
        }
    }
    let style_of = |part: &Run| TextStyle {
        line_box: None,
        ..part.style.clone()
    };
    let mut held: Vec<Run> = Vec::with_capacity(2 * parts.len() + 1);
    let mut line_has_picture: bool = false;
    for (index, part) in parts.iter().enumerate() {
        if is_picture(part) {
            line_has_picture = true;
            held.push(part.clone());
            if !is_legacy {
                held.push(mark(part.style.clone()));
            } else if states_height {
                held.push(mark(TextStyle::default()));
            }
            continue;
        }
        let ends_line: bool = part.text == "\n";
        let counts: bool = if ends_line {
            is_legacy || !line_has_picture
        } else {
            let next_picture_pt: Option<f64> = parts[index..]
                .iter()
                .take_while(|next| next.text != "\n")
                .find(|next| is_picture(next))
                .and_then(|next| Some(next.inline_box.as_ref()?.height));
            let size_pt: f64 = part.style.font_size.unwrap_or(TYPST_DEFAULT_FONT_SIZE_PT);
            next_picture_pt.is_some_and(|height_pt| {
                is_legacy || !line_has_picture && height_pt >= HIGHEST_LINE_EM * size_pt
            })
        };
        held.extend(counts.then(|| mark(style_of(part))));
        held.push(part.clone());
        line_has_picture &= !ends_line;
    }
    if is_legacy || !line_has_picture {
        held.push(mark(mark_style()));
    }
    *runs = held;
}

/// The box a drawing group takes on its line, with `content` at its places in it: the extent
/// of the group and what it paints around that. Word does not scale a group whose own size is
/// another, and draws what stands over the edge (measured in Word for Mac 16.118, issue
/// #3037).
pub(super) fn inline_group_box(extent: InlineGroupExtent, content: Vec<Block>) -> InlineTextBox {
    let InlineGroupExtent {
        width,
        height,
        effect,
    } = extent;
    InlineTextBox {
        content,
        width: width + effect.left + effect.right,
        height: height + effect.top + effect.bottom,
        padding: effect,
        vertical_align: TextBoxVerticalAlign::Top,
        clip_text: false,
        stroke: None,
        fill: None,
    }
}

/// The box that a diagram or a chart takes on its line: Word seats it on the baseline of its
/// paragraph and reserves its effect extents around it.
pub(super) fn inline_drawing_box(drawing: DrawingGroup) -> InlineTextBox {
    let extent = InlineGroupExtent {
        width: drawing.width,
        height: drawing.height,
        effect: drawing.effect_extent,
    };
    inline_group_box(extent, vec![Block::DrawingGroup(Box::new(drawing))])
}

/// Give the shapes and pictures of a drawing group the description of the group.
///
/// TODO(text boxes have no description): the group's description is not written where no
/// shape or picture can take it: in a group of nothing but text boxes, or one whose shapes
/// and pictures all have their own.
pub(super) fn describe_group(parts: &mut [Block], group: &DrawingDescription) {
    let parts = parts.iter_mut().filter_map(|part| match part {
        Block::FloatingShape(floating) => Some(&mut floating.shape.description),
        // The frame of a picture, from `group_picture_frame`.
        Block::FloatingTextBox(frame) => match frame.content.as_mut_slice() {
            [Block::Image(image)] => Some(&mut image.description),
            _ => None,
        },
        _ => None,
    });
    share_out(group, parts);
}

/// A picture of a drawing group at its place there. A text box turns about its centre, as the
/// picture does, and stands in the same anchor as the group's shapes, so the children keep
/// their order.
pub(super) fn group_picture_frame(
    picture: &WpgPicture,
    child: &WpgShapeInfo,
    images: &ImageMap,
) -> Option<FloatingTextBox> {
    let asset = images.get(&picture.image_id)?;
    let image = ImageData {
        rotation_deg: None,
        flip_h: picture.flip_h,
        flip_v: picture.flip_v,
        data: asset.data.clone(),
        format: asset.format,
        width: Some(child.width),
        height: Some(child.height),
        crop: picture.crop,
        stroke: None,
        alignment: None,
        stroke_outline: None,
        clip_shape: None,
        fill_rect: None,
        shadow: None,
        paragraph_spacing: None,
        paragraph_indent: None,
        description: picture.description.clone(),
    };
    Some(FloatingTextBox {
        content: vec![Block::Image(image)],
        wrap_mode: child.wrap_mode,
        width: child.width,
        height: child.height,
        fill: None,
        stroke: None,
        shape_rotation_deg: child.rotation_deg,
        padding: Insets::default(),
        vertical_align: TextBoxVerticalAlign::Top,
        clip_text: false,
        vertical_anchor: crate::ir::FrameAnchor::Text,
        vertical_position_align: None,
        horizontal_align: None,
        horizontal_anchor: crate::ir::FrameAnchor::Text,
        offset_x: child.offset_x,
        offset_y: child.offset_y,
    })
}

pub(super) fn extract_drawing_image(
    drawing: &docx_rs::Drawing,
    images: &ImageMap,
    wrap_mode: WrapMode,
    canvas_image_offset: Option<(f64, f64)>,
    metadata: &DrawingMetadata,
) -> Option<Block> {
    let pic = match &drawing.data {
        Some(docx_rs::DrawingData::Pic(pic)) => pic,
        _ => return None,
    };

    let asset = images.get(&pic.id)?;
    let (w_emu, h_emu) = pic.size;
    let width = if w_emu > 0 {
        Some(emu_to_pt(w_emu))
    } else {
        None
    };
    let height = if h_emu > 0 {
        Some(emu_to_pt(h_emu))
    } else {
        None
    };

    let mut image_data = ImageData {
        rotation_deg: (pic.rot != 0).then_some(f64::from(pic.rot)),
        flip_h: false,
        flip_v: false,
        data: asset.data.clone(),
        format: asset.format,
        width,
        height,
        crop: metadata.crop,
        stroke: None,
        alignment: None,
        stroke_outline: None,
        clip_shape: None,
        fill_rect: None,
        shadow: None,
        paragraph_spacing: None,
        paragraph_indent: None,
        description: metadata.description.clone(),
    };

    if pic.position_type == docx_rs::DrawingPositionType::Anchor {
        let offset_x = match pic.position_h {
            docx_rs::DrawingPosition::Offset(emu) => emu_to_pt(emu),
            docx_rs::DrawingPosition::Align(_) => 0.0,
        };
        let offset_y = match pic.position_v {
            docx_rs::DrawingPosition::Offset(emu) => emu_to_pt(emu),
            docx_rs::DrawingPosition::Align(_) => 0.0,
        };

        Some(Block::FloatingImage(FloatingImage {
            image: image_data,
            wrap_mode,
            horizontal_anchor: FrameAnchor::Text,
            horizontal_align: None,
            vertical_position_align: None,
            vertical_anchor: match pic.relative_from_v {
                docx_rs::RelativeFromVType::BottomMargin => {
                    FloatingImageVerticalAnchor::BottomMargin
                }
                docx_rs::RelativeFromVType::InsideMargin => {
                    FloatingImageVerticalAnchor::InsideMargin
                }
                docx_rs::RelativeFromVType::Line => FloatingImageVerticalAnchor::Line,
                docx_rs::RelativeFromVType::Margin => FloatingImageVerticalAnchor::Margin,
                docx_rs::RelativeFromVType::OutsizeMargin => {
                    FloatingImageVerticalAnchor::OutsideMargin
                }
                docx_rs::RelativeFromVType::Page => FloatingImageVerticalAnchor::Page,
                docx_rs::RelativeFromVType::Paragraph => FloatingImageVerticalAnchor::Paragraph,
                docx_rs::RelativeFromVType::TopMargin => FloatingImageVerticalAnchor::TopMargin,
            },
            offset_x,
            offset_y,
        }))
    } else if let Some((offset_x, offset_y)) = canvas_image_offset {
        Some(Block::FloatingImage(FloatingImage {
            image: image_data,
            wrap_mode: crate::ir::WrapMode::None,
            horizontal_anchor: FrameAnchor::Text,
            horizontal_align: None,
            // The canvas stands on its line.
            vertical_anchor: FloatingImageVerticalAnchor::Line,
            vertical_position_align: None,
            offset_x,
            offset_y,
        }))
    } else {
        if let Some(inline) = &metadata.inline {
            seat_inline_picture(&mut image_data, inline);
        }
        Some(Block::Image(image_data))
    }
}

/// Whether a VML shape is a picture that stands on the line of its run, as that of an
/// embedded object does.
pub(super) fn is_inline_shape_picture(shape: &docx_rs::Shape) -> bool {
    shape.image_data.is_some() && !shape.style.as_deref().is_some_and(is_positioned_vml_shape)
}

pub(super) fn extract_shape_image(
    shape: &docx_rs::Shape,
    images: &ImageMap,
    description: DrawingDescription,
) -> Option<Block> {
    let image_id = shape.image_data.as_ref()?.id.as_str();
    let asset = images.get(image_id)?;

    let width = extract_vml_style_dimension(shape.style.as_deref(), "width");
    let height = extract_vml_style_dimension(shape.style.as_deref(), "height");

    Some(Block::Image(ImageData {
        rotation_deg: None,
        flip_h: false,
        flip_v: false,
        data: asset.data.clone(),
        format: asset.format,
        width,
        height,
        crop: None,
        stroke: None,
        alignment: None,
        stroke_outline: None,
        clip_shape: None,
        fill_rect: None,
        shadow: None,
        paragraph_spacing: None,
        // A positioned shape takes its place from its own style, so it keeps
        // a zero indent instead of inheriting its paragraph's `w:ind`
        // (issue #2201).
        paragraph_indent: shape
            .style
            .as_deref()
            .is_some_and(is_positioned_vml_shape)
            .then(ImageParagraphIndent::default),
        description,
    }))
}

pub(super) fn extract_vml_shape_text_box(
    shape: &docx_rs::Shape,
    text_box: &VmlTextBoxInfo,
) -> Option<FloatingTextBox> {
    if text_box.paragraphs.is_empty() {
        return None;
    }

    let style = shape.style.as_deref()?;
    if !is_positioned_vml_shape(style) {
        return None;
    }

    let width = extract_vml_style_length(Some(style), "width")?;
    let height = extract_vml_style_length(Some(style), "height")?;
    let offset_x = extract_vml_style_length(Some(style), "margin-left")
        .or_else(|| extract_vml_style_length(Some(style), "left"))
        .unwrap_or(0.0);
    let offset_y = extract_vml_style_length(Some(style), "margin-top")
        .or_else(|| extract_vml_style_length(Some(style), "top"))
        .unwrap_or(0.0);
    let wrap_mode = text_box
        .wrap_mode
        .or_else(|| extract_vml_style_wrap_mode(Some(style)))
        .unwrap_or(crate::ir::WrapMode::Square);

    Some(FloatingTextBox {
        content: text_box.clone().into_blocks(),
        wrap_mode,
        width,
        height,
        fill: None,
        stroke: None,
        shape_rotation_deg: None,
        padding: crate::ir::Insets::default(),
        vertical_align: crate::ir::TextBoxVerticalAlign::Top,
        clip_text: false,
        vertical_anchor: crate::ir::FrameAnchor::Text,
        vertical_position_align: None,
        horizontal_align: None,
        horizontal_anchor: crate::ir::FrameAnchor::Text,
        offset_x,
        offset_y,
    })
}

/// Whether a VML shape's style places it by its own offsets rather than in
/// the line, as a text box or a picture.
fn is_positioned_vml_shape(style: &str) -> bool {
    has_vml_style_value(style, "position", "absolute")
        || extract_vml_style_length(Some(style), "margin-left").is_some()
        || extract_vml_style_length(Some(style), "margin-top").is_some()
}

fn has_vml_style_value(style: &str, key: &str, expected: &str) -> bool {
    extract_vml_style_value(style, key)
        .map(|value| value.eq_ignore_ascii_case(expected))
        .unwrap_or(false)
}

fn extract_vml_style_wrap_mode(style: Option<&str>) -> Option<crate::ir::WrapMode> {
    let value = extract_vml_style_value(style?, "mso-wrap-style")?;
    match value.to_ascii_lowercase().as_str() {
        "square" => Some(crate::ir::WrapMode::Square),
        "none" => Some(crate::ir::WrapMode::None),
        "tight" | "through" => Some(crate::ir::WrapMode::Tight),
        "top-and-bottom" | "topandbottom" => Some(crate::ir::WrapMode::TopAndBottom),
        _ => None,
    }
}

pub(super) fn extract_vml_style_value(style: &str, key: &str) -> Option<String> {
    for part in style.split(';') {
        let Some((name, value)) = part.split_once(':') else {
            continue;
        };
        if name.trim() == key {
            return Some(value.trim().to_string());
        }
    }

    None
}

fn extract_vml_style_length(style: Option<&str>, key: &str) -> Option<f64> {
    let value = extract_vml_style_value(style?, key)?;
    let value = value.trim();
    if let Some(raw) = value.strip_suffix("pt") {
        return raw.trim().parse::<f64>().ok();
    }
    if let Some(raw) = value.strip_suffix("px") {
        return raw
            .trim()
            .parse::<f64>()
            .ok()
            .map(|px| px * crate::defaults::POINTS_PER_INCH / crate::defaults::PIXELS_PER_INCH);
    }

    None
}

pub(super) fn extract_vml_style_dimension(style: Option<&str>, key: &str) -> Option<f64> {
    let style = style?;
    for part in style.split(';') {
        let Some((name, value)) = part.split_once(':') else {
            continue;
        };
        if name.trim() != key {
            continue;
        }

        let value = value.trim();
        if let Some(raw) = value.strip_suffix("pt") {
            return raw.trim().parse::<f64>().ok();
        }
        if let Some(raw) = value.strip_suffix("px") {
            return raw.trim().parse::<f64>().ok().map(|px| {
                px * crate::defaults::POINTS_PER_INCH / crate::defaults::PIXELS_PER_INCH
            });
        }
        if let Ok(points) = value.parse::<f64>() {
            return Some(points);
        }
    }

    None
}

/// Where a `<w:drawing>` text box belongs in the document.
pub(super) enum DrawingTextBoxPlacement {
    /// The drawing is not a text box.
    Absent,
    /// `wp:anchor`: a box positioned by its offsets or alignment, as its own block.
    Floating(Vec<Block>),
    /// `wp:inline`: a box on the line of the paragraph that anchors it,
    /// carried by the run it was anchored to (issue #1690).
    Inline(Box<InlineTextBox>),
}

/// The paragraphs and tables of a `<w:drawing>` text box, which carries its own
/// flow.
pub(super) fn convert_text_box_content(
    text_box: &docx_rs::TextBox,
    images: &ImageMap,
    hyperlinks: &HyperlinkMap,
    style_map: &StyleMap,
    ctx: &DocxConversionContext,
) -> Vec<Block> {
    let _text_box = ctx.numbering.enter_text_box();
    let mut blocks: Vec<Block> = Vec::new();
    let is_anchored: bool = text_box.position_type == docx_rs::DrawingPositionType::Anchor;
    for child in &text_box.children {
        match child {
            docx_rs::TextBoxContentChild::Paragraph(para) => {
                // A text box carries its own flow: Word lays its paragraphs
                // out as body text even when the box is anchored in a cell.
                convert_labelled_paragraph_blocks(
                    para,
                    &mut blocks,
                    images,
                    hyperlinks,
                    style_map,
                    ctx,
                    None,
                    true,
                );
            }
            docx_rs::TextBoxContentChild::Table(table) => {
                let converted_table: crate::ir::Table = if is_anchored {
                    convert_table_in_text_box(table, images, hyperlinks, style_map, ctx, 0)
                } else {
                    convert_table(table, images, hyperlinks, style_map, ctx, 0)
                };
                blocks.push(Block::Table(converted_table));
            }
        }
    }
    // The box carries its own flow, so a paragraph a removed mark withheld has
    // no later paragraph of this box to merge into (issue #1710).
    blocks.extend(withheld_paragraph_block(ctx));
    blocks
}

pub(super) fn extract_drawing_text_box_blocks(
    drawing: &docx_rs::Drawing,
    images: &ImageMap,
    hyperlinks: &HyperlinkMap,
    style_map: &StyleMap,
    wrap_mode: WrapMode,
    ctx: &DocxConversionContext,
) -> DrawingTextBoxPlacement {
    let Some(docx_rs::DrawingData::TextBox(text_box)) = &drawing.data else {
        return DrawingTextBoxPlacement::Absent;
    };

    let layout: DrawingTextBoxInfo = ctx.drawing_text_boxes.consume_next();
    let blocks: Vec<Block> = convert_text_box_content(text_box, images, hyperlinks, style_map, ctx);

    if text_box.position_type != docx_rs::DrawingPositionType::Anchor {
        let (width, height) = resolve_drawing_text_box_size(text_box, &layout);
        return DrawingTextBoxPlacement::Inline(Box::new(InlineTextBox {
            content: blocks,
            width,
            height,
            padding: layout.padding,
            vertical_align: layout.vertical_align,
            clip_text: layout.clip_text,
            stroke: layout.stroke,
            fill: layout.fill,
        }));
    }

    let offset_x = match text_box.position_h {
        docx_rs::DrawingPosition::Offset(emu) => emu_to_pt(emu),
        docx_rs::DrawingPosition::Align(_) => 0.0,
    };
    let offset_y = match text_box.position_v {
        docx_rs::DrawingPosition::Offset(emu) => emu_to_pt(emu),
        docx_rs::DrawingPosition::Align(_) => 0.0,
    };
    let (width, height) = resolve_drawing_text_box_size(text_box, &layout);

    DrawingTextBoxPlacement::Floating(vec![Block::FloatingTextBox(FloatingTextBox {
        content: blocks,
        wrap_mode,
        width,
        height,
        fill: layout.fill,
        stroke: layout.stroke,
        shape_rotation_deg: None,
        padding: layout.padding,
        vertical_align: layout.vertical_align,
        clip_text: layout.clip_text,
        vertical_anchor: layout.vertical_anchor,
        vertical_position_align: layout.vertical_position_align,
        horizontal_align: layout.horizontal_align,
        horizontal_anchor: layout.horizontal_anchor,
        offset_x,
        offset_y,
    })])
}

fn resolve_drawing_text_box_size(
    text_box: &docx_rs::TextBox,
    layout: &DrawingTextBoxInfo,
) -> (f64, f64) {
    let width = layout.width_pt.unwrap_or_else(|| {
        if text_box.size.0 > 0 {
            emu_to_pt(text_box.size.0)
        } else {
            0.0
        }
    });
    let height = layout.height_pt.unwrap_or_else(|| {
        if text_box.size.1 > 0 {
            emu_to_pt(text_box.size.1)
        } else {
            0.0
        }
    });

    (width, height)
}
