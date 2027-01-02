//! Lines of a header or footer that differ in size (issue #2328). Word for Mac 16.118 gives
//! each line the box of the text on it: the largest ascent and the largest descent of its
//! runs. Tabs, spaces and line breaks do not count beside text. Where a line holds nothing
//! else, it takes the box of the break that ends it, and the last one that of the
//! paragraph mark.

use super::*;
use crate::ir::{
    BorderLineStyle, BorderSide, CellBorder, FrameAnchor, HFInline, HeaderFooter,
    HeaderFooterFrame, HeaderFooterParagraph, HeaderFooterPicture, HeaderFooterShape,
    HeaderFooterShapeContent, ImageData, ImageFormat, LineCap, LineJoin, LineSpacing, Margins,
    WrapMode,
};
use crate::render::pdf::{compiled_text_runs_with_images, font_line_metrics_em};

const FAMILY: &str = "Libertinus Serif";
/// The page of these tests, with room for the story between its edge and the body.
const PAGE_HEIGHT_PT: f64 = 600.0;
const EDGE_PT: f64 = 40.0;
const BAND_PT: f64 = 200.0;

fn text_style(size: f64) -> TextStyle {
    TextStyle {
        font_family: Some(FAMILY.to_string()),
        font_size: Some(size),
        ..TextStyle::default()
    }
}

fn text(text: &str, size: f64) -> HFInline {
    HFInline::Run(Run {
        text: text.to_string(),
        style: text_style(size),
        href: None,
        footnote: None,
        inline_box: None,
    })
}

fn paragraph(elements: Vec<HFInline>) -> HeaderFooterParagraph {
    HeaderFooterParagraph {
        style: ParagraphStyle {
            space_before: Some(0.0),
            space_after: Some(0.0),
            ..ParagraphStyle::default()
        },
        elements,
        border: None,
        border_space: None,
        frame: None,
        sheet_section_is_rich: false,
    }
}

/// A paragraph whose mark has this size.
fn marked(elements: Vec<HFInline>, mark_size: f64) -> HeaderFooterParagraph {
    let mut paragraph = paragraph(elements);
    paragraph.style.paragraph_mark_text_style = Some(Box::new(text_style(mark_size)));
    paragraph
}

/// The ascent and descent of lines of [`FAMILY`], in points, from its `hhea` table.
fn line_box(size: f64) -> (f64, f64) {
    let (ascent_em, descent_em, _) = font_line_metrics_em(FAMILY).unwrap();
    (ascent_em * size, descent_em * size)
}

/// The box of a line with text of all these sizes.
fn joined_box(sizes: &[f64]) -> (f64, f64) {
    sizes
        .iter()
        .map(|size| line_box(*size))
        .fold((0.0, 0.0), |line, run| {
            (line.0.max(run.0), line.1.max(run.1))
        })
}

#[derive(Clone, Copy, Debug, PartialEq)]
enum Edge {
    Header,
    Footer,
}

const BOTH_EDGES: [Edge; 2] = [Edge::Header, Edge::Footer];

/// A page with this story in its margin band, `margin_pt` high.
fn page_with_story(
    edge: Edge,
    paragraphs: Vec<HeaderFooterParagraph>,
    margin_pt: f64,
    body_keeps_margin: bool,
) -> FlowPage {
    let story = Some(HeaderFooter {
        distance_from_edge: Some(EDGE_PT),
        body_keeps_margin,
        paragraphs,
        ..HeaderFooter::default()
    });
    let (header, footer) = match edge {
        Edge::Header => (story, None),
        Edge::Footer => (None, story),
    };
    let Page::Flow(page) = make_flow_page(vec![make_paragraph("Body")]) else {
        unreachable!("make_flow_page makes a flow page");
    };
    FlowPage {
        size: PageSize {
            width: 300.0,
            height: PAGE_HEIGHT_PT,
        },
        margins: Margins {
            top: if edge == Edge::Header {
                margin_pt
            } else {
                50.0
            },
            bottom: if edge == Edge::Footer {
                margin_pt
            } else {
                50.0
            },
            left: 30.0,
            right: 30.0,
        },
        header,
        footer,
        ..page
    }
}

/// The baselines of these labels, in points below the top of the page.
fn baselines(page: FlowPage, labels: &[&str]) -> Vec<f64> {
    let output = generate_typst(&make_doc(vec![Page::Flow(page)])).unwrap();
    let source: &str = &output.source;
    let runs = compiled_text_runs_with_images(source, &output.images, 0).unwrap();
    labels
        .iter()
        .map(|label| {
            runs.iter()
                .find(|run| run.text.contains(label))
                .unwrap_or_else(|| panic!("{label} is not drawn:\n{source}"))
                .baseline_pt
        })
        .collect()
}

/// Check that Word's boxes of these lines, stacked down from the header's edge or up from
/// the footer's, seat each labelled one.
fn assert_stacked(
    edge: Edge,
    paragraphs: Vec<HeaderFooterParagraph>,
    lines: &[(Option<&str>, (f64, f64))],
) {
    let labels: Vec<&str> = lines.iter().filter_map(|(label, _)| *label).collect();
    let drawn: Vec<f64> = baselines(page_with_story(edge, paragraphs, BAND_PT, false), &labels);
    let height_pt: f64 = lines.iter().map(|(_, (above, below))| above + below).sum();
    let mut top_pt: f64 = match edge {
        Edge::Header => EDGE_PT,
        Edge::Footer => PAGE_HEIGHT_PT - EDGE_PT - height_pt,
    };
    let mut expected: Vec<f64> = Vec::new();
    for (label, (above, below)) in lines {
        if label.is_some() {
            expected.push(top_pt + above);
        }
        top_pt += above + below;
    }
    for ((label, drawn), expected) in labels.iter().zip(&drawn).zip(&expected) {
        assert!(
            (drawn - expected).abs() < 0.02,
            "{edge:?}: {label} is drawn at {drawn}pt, expected {expected}pt"
        );
    }
}

#[test]
fn each_paragraph_has_the_line_of_its_own_size() {
    for sizes in [[11.0, 16.0, 11.0], [16.0, 11.0, 16.0], [9.0, 24.0, 8.0]] {
        let labels = ["xA", "xB", "xC"];
        for edge in BOTH_EDGES {
            let paragraphs = labels.iter().zip(sizes);
            assert_stacked(
                edge,
                paragraphs
                    .clone()
                    .map(|(label, size)| paragraph(vec![text(label, size)]))
                    .collect(),
                &paragraphs
                    .map(|(label, size)| (Some(*label), line_box(size)))
                    .collect::<Vec<_>>(),
            );
        }
    }
}

#[test]
fn a_wrapped_line_has_the_box_of_the_runs_on_it() {
    // The words are too wide to share a line of 240pt.
    let wide = |label: &str, size: f64| text(&format!("{label}{} ", "m".repeat(18)), size);
    for edge in BOTH_EDGES {
        assert_stacked(
            edge,
            vec![
                paragraph(vec![text("xA", 9.0)]),
                paragraph(vec![wide("xB", 11.0), wide("xC", 14.0), wide("xD", 11.0)]),
                paragraph(vec![text("xE", 9.0)]),
            ],
            &[
                (Some("xA"), line_box(9.0)),
                (Some("xB"), line_box(11.0)),
                (Some("xC"), line_box(14.0)),
                (Some("xD"), line_box(11.0)),
                (Some("xE"), line_box(9.0)),
            ],
        );
    }
}

#[test]
fn a_hard_break_starts_a_line_with_a_box_of_its_own() {
    let content = || {
        vec![
            text("xA", 9.0),
            text("\n", 9.0),
            text("xB ", 9.0),
            text("xC", 20.0),
            text("\n", 20.0),
            text("xD", 11.0),
        ]
    };
    let lines = [vec![9.0], vec![9.0, 20.0], vec![11.0]];
    let labels = ["xA", "xC", "xD"];
    for edge in BOTH_EDGES {
        for (spacing, scale) in [
            (None, None),
            (Some(LineSpacing::Proportional(1.5)), Some(1.5)),
        ] {
            let mut story = paragraph(content());
            story.style.line_spacing = spacing;
            assert_stacked(
                edge,
                vec![story],
                &labels
                    .iter()
                    .zip(&lines)
                    .map(|(label, sizes)| {
                        let (above, below) = joined_box(sizes);
                        // A multiple adds its room below the text.
                        let extra: f64 = scale.map_or(0.0, |s: f64| (s - 1.0) * (above + below));
                        (Some(*label), (above, below + extra))
                    })
                    .collect::<Vec<_>>(),
            );
        }
    }
}

#[test]
fn an_at_least_height_is_a_floor_under_each_line_by_itself() {
    for least in [16.0, 40.0] {
        let floor = |(above, below): (f64, f64)| (above.max(least - below), below);
        for edge in BOTH_EDGES {
            let mut story = paragraph(vec![
                text("xA", 9.0),
                text("\n", 9.0),
                text("xB ", 9.0),
                text("xC", 20.0),
                text("\n", 20.0),
                text("xD", 9.0),
            ]);
            story.style.line_spacing = Some(LineSpacing::AtLeast(least));
            assert_stacked(
                edge,
                vec![story],
                &[
                    (Some("xA"), floor(line_box(9.0))),
                    (Some("xC"), floor(joined_box(&[9.0, 20.0]))),
                    (Some("xD"), floor(line_box(9.0))),
                ],
            );
        }
    }
}

#[test]
fn tabs_spaces_and_breaks_do_not_raise_a_line_of_text_but_a_no_break_space_does() {
    for (between, counts) in [
        ("\t", false),
        ("  ", false),
        ("\u{2002}", false),
        ("\u{3000}", false),
        ("", false),
        ("\u{a0}", true),
    ] {
        for edge in BOTH_EDGES {
            let middle = if counts {
                line_box(24.0)
            } else {
                line_box(9.0)
            };
            assert_stacked(
                edge,
                vec![
                    paragraph(vec![text("xA", 9.0)]),
                    paragraph(vec![text("xB", 9.0), text(between, 24.0), text("xT", 9.0)]),
                    paragraph(vec![text("xC", 9.0), text("\n", 24.0), text("xD", 9.0)]),
                ],
                &[
                    (Some("xA"), line_box(9.0)),
                    (Some("xB"), middle),
                    (Some("xC"), line_box(9.0)),
                    (Some("xD"), line_box(9.0)),
                ],
            );
        }
    }
}

#[test]
fn a_line_without_text_takes_the_box_of_what_ends_it() {
    for edge in BOTH_EDGES {
        // A break ends the first line below xB, the paragraph mark the last one.
        for open in [vec![], vec![text("\t", 30.0)], vec![text("  ", 30.0)]] {
            let mut elements = vec![text("xB", 9.0), text("\n", 9.0)];
            elements.extend(open.clone());
            elements.extend([text("\n", 20.0), text("xC", 9.0), text("\n", 9.0)]);
            elements.extend(open.clone());
            assert_stacked(
                edge,
                vec![
                    paragraph(vec![text("xA", 9.0)]),
                    marked(elements, 14.0),
                    paragraph(vec![text("xD", 9.0)]),
                ],
                &[
                    (Some("xA"), line_box(9.0)),
                    (Some("xB"), line_box(9.0)),
                    (None, line_box(20.0)),
                    (Some("xC"), line_box(9.0)),
                    (None, line_box(14.0)),
                    (Some("xD"), line_box(9.0)),
                ],
            );
        }
        // The whole paragraph is one such line.
        for only in ["\t", "  "] {
            assert_stacked(
                edge,
                vec![
                    paragraph(vec![text("xA", 9.0)]),
                    marked(vec![text(only, 30.0)], 14.0),
                    paragraph(vec![text("xB", 9.0)]),
                ],
                &[
                    (Some("xA"), line_box(9.0)),
                    (None, line_box(14.0)),
                    (Some("xB"), line_box(9.0)),
                ],
            );
        }
    }
}

#[test]
fn a_rule_stands_between_lines_of_different_sizes() {
    const RULE_PT: f64 = 1.0;
    const SPACE_PT: f64 = 2.0;
    for edge in BOTH_EDGES {
        let mut ruled = paragraph(vec![text("xB", 20.0)]);
        ruled.border = Some(CellBorder {
            bottom: Some(BorderSide {
                width: RULE_PT,
                color: Color::new(0, 0, 0),
                style: BorderLineStyle::Solid,
                cap: LineCap::default(),
                join: LineJoin::default(),
            }),
            ..CellBorder::default()
        });
        ruled.border_space = Some(Insets {
            bottom: SPACE_PT,
            ..Insets::default()
        });
        let (above, below) = line_box(20.0);
        assert_stacked(
            edge,
            vec![
                paragraph(vec![text("xA", 9.0)]),
                ruled,
                paragraph(vec![text("xC", 11.0)]),
            ],
            &[
                (Some("xA"), line_box(9.0)),
                (Some("xB"), (above, below + SPACE_PT + RULE_PT)),
                (Some("xC"), line_box(11.0)),
            ],
        );
    }
}

#[test]
fn a_story_outside_its_band_keeps_its_lines_apart() {
    // Word lets the body overlap the story where the margin is negative, and the room
    // between the margin and the story's edge is then less than nothing.
    for edge in BOTH_EDGES {
        let story = || {
            vec![
                paragraph(vec![text("xA", 11.0)]),
                paragraph(vec![text("xB", 16.0)]),
                paragraph(vec![text("xC", 11.0)]),
            ]
        };
        let labels = ["xA", "xB", "xC"];
        let inside = baselines(page_with_story(edge, story(), BAND_PT, false), &labels);
        for margin_pt in [20.0, EDGE_PT, 44.0] {
            let outside = baselines(page_with_story(edge, story(), margin_pt, true), &labels);
            for ((label, inside), outside) in labels.iter().zip(&inside).zip(&outside) {
                assert!(
                    (inside - outside).abs() < 0.02,
                    "{edge:?}, margin {margin_pt}pt: {label} at {outside}pt, expected {inside}pt"
                );
            }
        }
    }
}

/// A picture that no line can stand beside, over 200pt of the column.
fn picture_across(top_pt: f64, height_pt: f64) -> HeaderFooterShape {
    let image = ImageData {
        data: b"<svg xmlns=\"http://www.w3.org/2000/svg\" width=\"9\" height=\"9\"/>".to_vec(),
        rotation_deg: None,
        flip_h: false,
        flip_v: false,
        format: ImageFormat::Svg,
        width: Some(200.0),
        height: Some(height_pt),
        crop: None,
        stroke: None,
        stroke_outline: None,
        alignment: None,
        clip_shape: None,
        fill_rect: None,
        shadow: None,
        paragraph_spacing: None,
        paragraph_indent: None,
        description: Default::default(),
    };
    HeaderFooterShape {
        content: HeaderFooterShapeContent::Picture(HeaderFooterPicture {
            image,
            wrap_mode: WrapMode::TopAndBottom,
            wrap_distance: Insets::default(),
        }),
        frame: HeaderFooterFrame {
            x: Some(30.0),
            y: Some(top_pt),
            width: Some(200.0),
            height: Some(height_pt),
            horizontal_anchor: FrameAnchor::Page,
            vertical_anchor: FrameAnchor::Page,
            horizontal_align: None,
            vertical_align: None,
            inset_left: 0.0,
            inset_right: 0.0,
            inset_top: 0.0,
            text_clip_height: None,
            bottom_offset: None,
            wraps_text: true,
            anchor_paragraph_index: None,
        },
        width: 200.0,
        height: height_pt,
        behind_text: false,
        story_position: None,
    }
}

#[test]
fn a_footer_above_a_picture_keeps_its_lines_apart_outside_its_band() {
    const PICTURE_PT: f64 = 10.0;
    let labels = ["xA", "xB", "xC"];
    let drawn = |margin_pt: f64, body_keeps_margin: bool, has_picture: bool| -> Vec<f64> {
        let paragraphs = vec![
            paragraph(vec![text("xA", 11.0)]),
            paragraph(vec![text("xB", 16.0)]),
            paragraph(vec![text("xC", 11.0)]),
        ];
        let mut page = page_with_story(Edge::Footer, paragraphs, margin_pt, body_keeps_margin);
        if has_picture {
            let top_pt: f64 = PAGE_HEIGHT_PT - EDGE_PT - PICTURE_PT;
            page.footer.as_mut().unwrap().shapes = vec![picture_across(top_pt, PICTURE_PT)];
        }
        baselines(page, &labels)
    };
    let at_the_edge = drawn(BAND_PT, false, false);
    for (margin_pt, body_keeps_margin) in [(BAND_PT, false), (20.0, true), (EDGE_PT, true)] {
        let above_it = drawn(margin_pt, body_keeps_margin, true);
        for ((label, edge), drawn) in labels.iter().zip(&at_the_edge).zip(&above_it) {
            assert!(
                (edge - PICTURE_PT - drawn).abs() < 0.02,
                "margin {margin_pt}pt: {label} at {drawn}pt, without the picture {edge}pt"
            );
        }
    }
}

#[test]
fn the_body_makes_room_for_the_lines_that_are_drawn() {
    let body_pt = |paragraphs: Vec<HeaderFooterParagraph>| {
        baselines(
            page_with_story(Edge::Header, paragraphs, 45.0, false),
            &["Body"],
        )[0]
    };
    let one_line = |size: f64| body_pt(vec![paragraph(vec![text("xA", size)])]);
    let line_pt = |size: f64| line_box(size).0 + line_box(size).1;
    let expected = one_line(9.0) + line_pt(20.0) + line_pt(9.0);
    for elements in [
        // As the paragraphs of a story, and as the lines of one of them.
        vec![
            vec![text("xA", 9.0)],
            vec![text("xB", 20.0)],
            vec![text("xC", 9.0)],
        ],
        vec![vec![
            text("xA", 9.0),
            text("\n", 9.0),
            text("xB", 20.0),
            text("\n", 20.0),
            text("xC", 9.0),
        ]],
    ] {
        let drawn = body_pt(elements.into_iter().map(paragraph).collect());
        assert!(
            (drawn - expected).abs() < 0.02,
            "the body starts at {drawn}pt, expected {expected}pt"
        );
    }
}
