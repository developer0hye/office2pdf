use std::cell::Cell;
use std::ops::Range;

use quick_xml::NsReader;
use quick_xml::events::{BytesStart, Event};
use quick_xml::name::ResolveResult;

use super::super::inline_picture::{InlinePicture, PictureTransform};
use crate::ir::{DrawingDescription, FrameAlign, FrameAnchor, ImageCrop, Insets, WrapMode};
use crate::parser::drawing_description::read_property;
use crate::parser::xml_util::OOXML_XML_VERSION;

use super::anchor::{frame_align, frame_anchor};

const WORD: &[u8] = b"http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const COMPATIBILITY: &[u8] = b"http://schemas.openxmlformats.org/markup-compatibility/2006";
const CHART: &[u8] = b"http://schemas.openxmlformats.org/drawingml/2006/chart";
const PICTURE: &[u8] = b"http://schemas.openxmlformats.org/drawingml/2006/picture";
const DRAWING: &[u8] = b"http://schemas.openxmlformats.org/drawingml/2006/main";
const WORD_DRAWING: &[u8] =
    b"http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
const WORD_GROUP: &[u8] = b"http://schemas.microsoft.com/office/word/2010/wordprocessingGroup";

/// What one `w:drawing` states that the released docx-rs does not expose.
#[derive(Clone, Default)]
pub(in super::super) struct DrawingMetadata {
    pub(in super::super) crop: Option<ImageCrop>,
    /// docx-rs can expose the last member of a `wpg:wgp` as the drawing's only picture.
    pub(in super::super) word_group: bool,
    /// A floating drawing whose `wp:docPr` states `hidden`. Word neither
    /// draws it nor wraps text around it (issue #2299; LibreOffice tdf#119201,
    /// tdf#162527 and tdf#169802 compare Word against Writer).
    /// TODO(no Word evidence for `wp:inline`): whether a hidden inline picture
    /// still reserves its line height is unknown, so only `wp:anchor` is read.
    pub(in super::super) hidden: bool,
    /// Where a `wp:anchor` sits and how text makes room for it; `None` for a
    /// `wp:inline` drawing. docx-rs reads an unknown `relativeFrom` as
    /// `margin` and keeps no wrap, so story pictures and body drawings are placed from
    /// these (issues #2327, #2313).
    pub(in super::super) anchor: Option<AnchorPlacement>,
    /// The width and the height of its `wp:extent`, in points.
    size_pt: Option<(f64, f64)>,
    /// The number of the drawing, if a chart is all that it holds, in line or anchored
    /// outside a table cell and a text box.
    pub(in super::super) chart: Option<usize>,
    /// The `wp:inline` extent and any direct picture's transform. The scan clears
    /// this when a `pic:pic` has a parent other than `a:graphicData`. A group of
    /// shapes alone keeps its extent, so use `word_group` to identify groups.
    pub(in super::super) inline: Option<InlinePicture>,
    /// From the drawing's `wp:docPr`, which Word shows and lets the author edit. The
    /// `pic:cNvPr` of a picture often keeps the file name it was inserted from.
    pub(in super::super) description: DrawingDescription,
}

/// A `wp:anchor`'s position and text wrap, as its own children state them.
#[derive(Clone, Copy, Debug, Default, PartialEq)]
pub(in super::super) struct AnchorPlacement {
    pub(in super::super) horizontal: AnchorAxisPlacement,
    pub(in super::super) vertical: AnchorAxisPlacement,
    /// The `wp:wrap*` element; `None` where the anchor states none.
    wrap: Option<WrapMode>,
    behind_doc: bool,
    /// `distT`, `distR`, `distB` and `distL`, in points.
    pub(in super::super) distance: Insets,
}

impl AnchorPlacement {
    /// How text makes room for the drawing, read as the body's wrap scan
    /// reads it: `behindDoc` puts it behind whatever wrap it states.
    pub(in super::super) fn wrap_mode(&self) -> WrapMode {
        if self.behind_doc {
            WrapMode::Behind
        } else {
            self.wrap.unwrap_or(WrapMode::None)
        }
    }
}

/// One `wp:positionH` or `wp:positionV`.
#[derive(Clone, Copy, Debug, Default, PartialEq)]
pub(in super::super) struct AnchorAxisPlacement {
    /// `relativeFrom` when it names the page, one or all of its margins or
    /// (horizontally) the column; `None` for the frames that move with the
    /// text (paragraph, line, character).
    pub(in super::super) reference: Option<FrameAnchor>,
    /// Whether `relativeFrom` is `character`: the place of the anchor in its line.
    pub(super) counts_from_character: bool,
    /// `wp:posOffset`, in points.
    pub(in super::super) offset_pt: Option<f64>,
    /// `wp:align`.
    pub(in super::super) align: Option<FrameAlign>,
}

impl AnchorAxisPlacement {
    /// The frame the position counts from. One that moves with the text is
    /// the drawing's place in it.
    pub(super) fn frame(&self) -> FrameAnchor {
        self.reference.unwrap_or_default()
    }
}

#[derive(Default)]
struct ScannedDrawing {
    metadata: DrawingMetadata,
    /// The relationship of that chart.
    chart_id: Option<String>,
    subtree_end: usize,
}

/// A drawing that holds one chart and states its place and its size.
pub(super) struct PlacedChart<'a> {
    /// The number of the drawing.
    pub(super) drawing: usize,
    pub(super) relationship_id: &'a str,
    /// `None` for a `wp:inline`.
    pub(super) anchor: Option<AnchorPlacement>,
    /// The width and the height of its `wp:extent`, in points.
    pub(super) size_pt: (f64, f64),
    /// The `wp:effectExtent` of a `wp:inline`.
    pub(super) effect_extent: Insets,
}

/// The released docx-rs does not expose source rectangles, `wp:docPr`
/// visibility or a `wp:anchor`'s wrap. Keep metadata per drawing occurrence,
/// not per media relationship, which pictures can share.
#[derive(Default)]
pub(in super::super) struct PictureCropContext {
    drawings: Vec<ScannedDrawing>,
    cursor: Cell<usize>,
}

impl PictureCropContext {
    pub(in super::super) fn from_xml(xml: Option<&str>) -> Self {
        Self {
            drawings: xml.map(|xml| scan_drawings(xml, None)).unwrap_or_default(),
            ..Self::default()
        }
    }

    /// Collect the drawing contents of inline groups in ordinary story paragraphs
    /// in the same pass that assigns each drawing its picture metadata.
    pub(in super::super) fn from_story_xml(xml: &str) -> (Self, Vec<Range<usize>>) {
        let mut groups = Vec::new();
        let drawings = scan_drawings(xml, Some(&mut groups));
        let pictures = Self {
            drawings,
            ..Self::default()
        };
        (pictures, groups)
    }

    /// The charts that stand on their line, and those that a `wp:anchor` in the flow of the page
    /// places and that move no text.
    pub(super) fn placed_charts(&self) -> impl Iterator<Item = PlacedChart<'_>> {
        self.drawings.iter().filter_map(|drawing| {
            let DrawingMetadata {
                anchor,
                chart,
                size_pt,
                inline,
                ..
            } = drawing.metadata;
            let inline: InlinePicture = inline.unwrap_or_default();
            let size_pt: (f64, f64) = match anchor {
                Some(anchor) => size_pt
                    .filter(|_| matches!(anchor.wrap_mode(), WrapMode::None | WrapMode::Behind))?,
                None => Some(inline.extent_pt)
                    .filter(|(width, height)| *width > 0.0 && *height > 0.0)?,
            };
            Some(PlacedChart {
                drawing: chart?,
                relationship_id: drawing.chart_id.as_deref()?,
                anchor,
                size_pt,
                effect_extent: inline.effect_extent,
            })
        })
    }

    /// See [`InlinePicture::turned_extent_stays_upright`].
    pub(in super::super) fn with_upright_turned_extents(mut self, stay_upright: bool) -> Self {
        for drawing in &mut self.drawings {
            if let Some(inline) = &mut drawing.metadata.inline {
                inline.turned_extent_stays_upright = stay_upright;
            }
        }
        self
    }

    /// Header text-box children use a separate conversion path;
    /// skip their nested drawing entries when the ordinary path does not visit them.
    pub(in super::super) fn next_drawing(&self, skip_nested: bool) -> DrawingMetadata {
        let index: usize = self.cursor.get();
        let Some(drawing) = self.drawings.get(index) else {
            return DrawingMetadata::default();
        };
        self.cursor.set(if skip_nested {
            drawing.subtree_end
        } else {
            index + 1
        });
        drawing.metadata.clone()
    }
}

fn namespace(reader: &NsReader<&[u8]>, element: &BytesStart<'_>) -> Vec<u8> {
    match reader.resolver().resolve_element(element.name()).0 {
        ResolveResult::Bound(value) => value.as_ref().to_vec(),
        _ => Vec::new(),
    }
}

/// The crop of an `a:srcRect`; `None` when it cuts nothing off.
pub(super) fn source_rectangle(element: &BytesStart<'_>) -> Option<ImageCrop> {
    let mut crop: ImageCrop = ImageCrop::default();
    for attribute in element.attributes().flatten() {
        // Source-rectangle attributes are unqualified; alien namespaced
        // attributes must not override the four DrawingML values.
        if attribute.key.prefix().is_some() {
            continue;
        }
        let Ok(value) =
            attribute.decoded_and_normalized_value(OOXML_XML_VERSION, element.decoder())
        else {
            continue;
        };
        let value: &str = value.trim();
        let offset: Option<f64> = if let Some(percent) = value.strip_suffix('%') {
            percent
                .trim()
                .parse::<f64>()
                .ok()
                .map(|number| number / 100.0)
        } else {
            value
                .parse::<i32>()
                .ok()
                .map(|number| f64::from(number) / 100_000.0)
        };
        let Some(offset) = offset.filter(|number| number.is_finite()) else {
            continue;
        };
        match attribute.key.as_ref() {
            b"l" => crop.left = offset,
            b"t" => crop.top = offset,
            b"r" => crop.right = offset,
            b"b" => crop.bottom = offset,
            _ => {}
        }
    }
    (!crop.is_empty()).then_some(crop)
}

/// Whether a `wp:docPr` states its unqualified `hidden` as an `xsd:boolean`
/// true.
pub(in super::super) fn doc_pr_states_hidden(element: &BytesStart<'_>) -> bool {
    element.attributes().flatten().any(|attribute| {
        attribute.key.as_ref() == b"hidden"
            && matches!(attribute.value.trim_ascii(), b"1" | b"true")
    })
}

/// An unqualified attribute's value, decoded.
fn attribute_value(
    reader: &NsReader<&[u8]>,
    element: &BytesStart<'_>,
    name: &[u8],
) -> Option<String> {
    element
        .attributes()
        .flatten()
        .find(|attribute| attribute.key.as_ref() == name)
        .and_then(|attribute| {
            attribute
                .decoded_and_normalized_value(OOXML_XML_VERSION, reader.decoder())
                .ok()
                .map(|value| value.trim().to_string())
        })
}

/// The `r:id` of an element, whatever prefix the document gives it.
fn relationship_id(reader: &NsReader<&[u8]>, element: &BytesStart<'_>) -> Option<String> {
    element
        .attributes()
        .flatten()
        .find(|attribute| {
            attribute.key.prefix().is_some() && attribute.key.local_name().as_ref() == b"id"
        })
        .and_then(|attribute| {
            attribute
                .decoded_and_normalized_value(OOXML_XML_VERSION, reader.decoder())
                .ok()
                .map(|value| value.into_owned())
        })
}

/// An unqualified attribute in EMU, in points; zero where it is missing.
fn length_pt(reader: &NsReader<&[u8]>, element: &BytesStart<'_>, name: &[u8]) -> f64 {
    attribute_value(reader, element, name)
        .and_then(|value| value.parse::<f64>().ok())
        .filter(|emu| emu.is_finite())
        .map_or(0.0, |emu| emu / 12_700.0)
}

/// What a `wp:anchor` start tag states: `behindDoc` and the wrap distances.
fn anchor_start(reader: &NsReader<&[u8]>, element: &BytesStart<'_>) -> AnchorPlacement {
    let distance_pt = |name: &[u8]| -> f64 { length_pt(reader, element, name) };
    AnchorPlacement {
        behind_doc: attribute_value(reader, element, b"behindDoc")
            .is_some_and(|value| matches!(value.as_str(), "1" | "true")),
        distance: Insets {
            top: distance_pt(b"distT"),
            right: distance_pt(b"distR"),
            bottom: distance_pt(b"distB"),
            left: distance_pt(b"distL"),
        },
        ..AnchorPlacement::default()
    }
}

fn anchor_reference(value: &str, horizontal: bool) -> Option<FrameAnchor> {
    match value {
        "column" if horizontal => Some(FrameAnchor::Text),
        value => Some(frame_anchor(value)).filter(|frame| *frame != FrameAnchor::Text),
    }
}

fn anchor_wrap_mode(local: &[u8]) -> Option<WrapMode> {
    match local {
        b"wrapNone" => Some(WrapMode::None),
        b"wrapSquare" => Some(WrapMode::Square),
        b"wrapTight" | b"wrapThrough" => Some(WrapMode::Tight),
        b"wrapTopAndBottom" => Some(WrapMode::TopAndBottom),
        _ => None,
    }
}

/// Which `wp:anchor` field the next text node fills.
#[derive(Clone, Copy)]
struct PendingAnchorText {
    drawing: usize,
    horizontal: bool,
    is_align: bool,
}

fn scan_drawings(
    xml: &str,
    mut story_groups: Option<&mut Vec<Range<usize>>>,
) -> Vec<ScannedDrawing> {
    let mut reader: NsReader<&[u8]> = NsReader::from_str(xml);
    let mut path: Vec<(Vec<u8>, Vec<u8>)> = Vec::new();
    let mut drawings: Vec<ScannedDrawing> = Vec::new();
    let mut open_drawings: Vec<(usize, usize)> = Vec::new();
    let mut outer_content_start = 0;
    let mut skipped_depth: Option<usize> = None;
    let mut pending_text: Option<PendingAnchorText> = None;

    loop {
        let start = reader.buffer_position() as usize;
        let (element, empty) = match reader.read_event() {
            Ok(Event::Start(element)) => (element, false),
            Ok(Event::Empty(element)) => (element, true),
            Ok(Event::Text(text)) => {
                if let Some(pending) = pending_text.take()
                    && let Ok(value) = text.xml_content(OOXML_XML_VERSION)
                    && let Some(anchor) = drawings[pending.drawing].metadata.anchor.as_mut()
                {
                    let axis: &mut AnchorAxisPlacement = if pending.horizontal {
                        &mut anchor.horizontal
                    } else {
                        &mut anchor.vertical
                    };
                    let value: &str = value.trim();
                    if pending.is_align {
                        axis.align = frame_align(value);
                    } else {
                        axis.offset_pt = value
                            .parse::<f64>()
                            .ok()
                            .filter(|emu| emu.is_finite())
                            .map(|emu| emu / 12_700.0);
                    }
                }
                continue;
            }
            Ok(Event::End(_)) => {
                pending_text = None;
                if open_drawings
                    .last()
                    .is_some_and(|(_, depth)| *depth == path.len())
                {
                    let (index, _) = open_drawings.pop().unwrap();
                    drawings[index].subtree_end = drawings.len();
                    // Tables and text boxes convert their own drawings. Including
                    // them here would shift every following group's scan entries.
                    if let Some(groups) = &mut story_groups
                        && open_drawings.is_empty()
                        && drawings[index].metadata.word_group
                        && drawings[index].metadata.anchor.is_none()
                        && !path.iter().any(|(ns, name)| {
                            ns == WORD && matches!(name.as_slice(), b"tbl" | b"txbxContent")
                        })
                    {
                        groups.push(outer_content_start..start);
                    }
                }
                if skipped_depth == Some(path.len()) {
                    skipped_depth = None;
                }
                path.pop();
                continue;
            }
            Ok(Event::Eof) | Err(_) => break,
            _ => continue,
        };
        let uri: Vec<u8> = namespace(&reader, &element);
        let local: Vec<u8> = element.local_name().as_ref().to_vec();
        let skip: bool = super::paragraph_cursor::hides_its_drawings(&element);
        if skipped_depth.is_none() && skip && !empty {
            skipped_depth = Some(path.len() + 1);
        }
        if skipped_depth.is_none() && !skip {
            if let Some((index, _)) = open_drawings.last() {
                let metadata = &mut drawings[*index].metadata;
                if is_in_drawing_properties(&path, &uri, &local) {
                    read_property(&mut metadata.description, &element);
                }
                if uri == WORD_GROUP && local == b"wgp" {
                    metadata.word_group = true;
                }
                scan_inline_picture(
                    &reader,
                    &element,
                    (uri.as_slice(), local.as_slice()),
                    &path,
                    &mut metadata.inline,
                );
            }
            if uri == WORD && local == b"drawing" {
                let index: usize = drawings.len();
                drawings.push(ScannedDrawing {
                    metadata: DrawingMetadata::default(),
                    chart_id: None,
                    subtree_end: index + 1,
                });
                if !empty {
                    if open_drawings.is_empty() {
                        outer_content_start = reader.buffer_position() as usize;
                    }
                    open_drawings.push((index, path.len() + 1));
                }
            } else if uri == DRAWING
                && local == b"srcRect"
                && path.len() >= 2
                && path[path.len() - 1].0 == PICTURE
                && path[path.len() - 1].1 == b"blipFill"
                && path[path.len() - 2].0 == PICTURE
                && path[path.len() - 2].1 == b"pic"
                && let Some((index, _)) = open_drawings.last()
            {
                drawings[*index].metadata.crop = source_rectangle(&element);
            } else if uri == WORD_DRAWING
                && local == b"docPr"
                && path.len() >= 2
                && path[path.len() - 1].0 == WORD_DRAWING
                && path[path.len() - 1].1 == b"anchor"
                && path[path.len() - 2].0 == WORD
                && path[path.len() - 2].1 == b"drawing"
                && let Some((index, _)) = open_drawings.last()
            {
                drawings[*index].metadata.hidden = doc_pr_states_hidden(&element);
            } else if uri == CHART
                && local == b"chart"
                // Not the chart of a group, whose place is that of the whole group, nor an
                // anchored one in a table cell or a text box.
                && path.iter().rev().nth(2).is_some_and(|parent| {
                    parent.1 == b"inline"
                        || parent.1 == b"anchor"
                            && !path.iter().any(|(_, parent)| {
                                matches!(parent.as_slice(), b"tbl" | b"txbxContent")
                            })
                })
                && let Some((index, _)) = open_drawings.last()
            {
                drawings[*index].metadata.chart = Some(*index);
                drawings[*index].chart_id = relationship_id(&reader, &element);
            } else if uri == WORD_DRAWING
                && let Some((index, _)) = open_drawings.last()
            {
                scan_anchor_child(
                    &reader,
                    &element,
                    &path,
                    *index,
                    &mut drawings[*index].metadata,
                    &mut pending_text,
                    empty,
                );
            }
        }
        if !empty {
            path.push((uri, local));
        }
    }
    drawings
}

/// Read the inline extent and precise rotation that docx-rs loses when it
/// keeps the picture's transform size and rounds its rotation to degrees.
fn scan_inline_picture(
    reader: &NsReader<&[u8]>,
    element: &BytesStart<'_>,
    (uri, local): (&[u8], &[u8]),
    path: &[(Vec<u8>, Vec<u8>)],
    inline: &mut Option<InlinePicture>,
) {
    let ancestor = |offset: usize| -> (&[u8], &[u8]) {
        path.len()
            .checked_sub(offset)
            .and_then(|index| path.get(index))
            .map_or((&[], &[]), |(uri, local)| (uri, local))
    };
    let length = |name: &[u8]| -> f64 { length_pt(reader, element, name) };
    if (uri, local) == (WORD_DRAWING, b"inline") && ancestor(1) == (WORD, b"drawing") {
        *inline = Some(InlinePicture::default());
        return;
    }
    let Some(picture) = inline.as_mut() else {
        return;
    };
    if uri == WORD_DRAWING && ancestor(1) == (WORD_DRAWING, b"inline") {
        match local {
            b"extent" => picture.extent_pt = (length(b"cx"), length(b"cy")),
            b"effectExtent" => {
                picture.effect_extent = Insets {
                    left: length(b"l").max(0.0),
                    top: length(b"t").max(0.0),
                    right: length(b"r").max(0.0),
                    bottom: length(b"b").max(0.0),
                };
            }
            _ => {}
        }
    } else if (uri, local) == (PICTURE, b"pic") {
        // The picture of a group or a canvas has its own place there.
        if ancestor(1) != (DRAWING, b"graphicData") {
            *inline = None;
        }
    } else if (uri, local) == (DRAWING, b"xfrm")
        && ancestor(1) == (PICTURE, b"spPr")
        && ancestor(2) == (PICTURE, b"pic")
    {
        let is_true = |name: &[u8]| -> bool {
            attribute_value(reader, element, name)
                .is_some_and(|value| matches!(value.as_str(), "1" | "true"))
        };
        picture.transform = Some(PictureTransform {
            size_pt: (0.0, 0.0),
            rotation_deg: attribute_value(reader, element, b"rot")
                .and_then(|value| value.parse::<f64>().ok())
                .filter(|angle| angle.is_finite())
                .map_or(0.0, |angle| (angle / 60_000.0).rem_euclid(360.0)),
            flip_h: is_true(b"flipH"),
            flip_v: is_true(b"flipV"),
        });
    } else if (uri, local) == (DRAWING, b"ext")
        && ancestor(1) == (DRAWING, b"xfrm")
        && ancestor(2) == (PICTURE, b"spPr")
        && let Some(transform) = picture.transform.as_mut()
    {
        transform.size_pt = (length(b"cx"), length(b"cy"));
    }
}

/// Whether an element is the `wp:docPr` of a drawing or an entry of its extension list.
fn is_in_drawing_properties(path: &[(Vec<u8>, Vec<u8>)], uri: &[u8], local: &[u8]) -> bool {
    let is_doc_pr = |uri: &[u8], local: &[u8]| uri == WORD_DRAWING && local == b"docPr";
    is_doc_pr(uri, local)
        || path
            .iter()
            .rev()
            .nth(2)
            .is_some_and(|(uri, local)| is_doc_pr(uri, local))
}

/// Read one `wp:anchor` element, or one of its position and wrap children,
/// onto the open drawing's metadata.
fn scan_anchor_child(
    reader: &NsReader<&[u8]>,
    element: &BytesStart<'_>,
    path: &[(Vec<u8>, Vec<u8>)],
    drawing: usize,
    metadata: &mut DrawingMetadata,
    pending_text: &mut Option<PendingAnchorText>,
    empty: bool,
) {
    let is = |offset: usize, uri: &[u8], local: &[u8]| -> bool {
        path.len() >= offset
            && path[path.len() - offset].0 == uri
            && path[path.len() - offset].1 == local
    };
    let local = element.local_name();
    let local: &[u8] = local.as_ref();
    if local == b"anchor" && is(1, WORD, b"drawing") {
        metadata.anchor = Some(anchor_start(reader, element));
        return;
    }
    let Some(anchor) = metadata.anchor.as_mut() else {
        return;
    };
    let is_child_of_anchor: bool = is(1, WORD_DRAWING, b"anchor") && is(2, WORD, b"drawing");
    // Word states a position in percent as an `mc:Choice` and repeats it as an offset in the
    // `mc:Fallback`, which this scan skips and the scans for the offsets read.
    let is_choice_of_anchor: bool = is(1, COMPATIBILITY, b"Choice")
        && is(2, COMPATIBILITY, b"AlternateContent")
        && is(3, WORD_DRAWING, b"anchor")
        && is(4, WORD, b"drawing");
    if is_child_of_anchor || is_choice_of_anchor {
        if local == b"extent" {
            let length_pt = |name: &[u8]| -> Option<f64> {
                let emu: f64 = attribute_value(reader, element, name)?.parse().ok()?;
                (emu.is_finite() && emu > 0.0).then_some(emu / 12_700.0)
            };
            metadata.size_pt = length_pt(b"cx").zip(length_pt(b"cy"));
        } else if let Some(wrap_mode) = anchor_wrap_mode(local) {
            anchor.wrap = Some(wrap_mode);
        } else if matches!(local, b"positionH" | b"positionV") {
            let horizontal: bool = local == b"positionH";
            let relative_from: Option<String> = attribute_value(reader, element, b"relativeFrom");
            let reference: Option<FrameAnchor> = relative_from
                .as_deref()
                .and_then(|value| anchor_reference(value, horizontal));
            if horizontal {
                anchor.horizontal.reference = reference;
                anchor.horizontal.counts_from_character =
                    relative_from.as_deref() == Some("character");
            } else {
                anchor.vertical.reference = reference;
            }
        }
    } else if is(2, WORD_DRAWING, b"anchor")
        && is(3, WORD, b"drawing")
        && !empty
        && matches!(local, b"posOffset" | b"align")
    {
        let horizontal: bool = is(1, WORD_DRAWING, b"positionH");
        if horizontal || is(1, WORD_DRAWING, b"positionV") {
            *pending_text = Some(PendingAnchorText {
                drawing,
                horizontal,
                is_align: local == b"align",
            });
        }
    }
}
