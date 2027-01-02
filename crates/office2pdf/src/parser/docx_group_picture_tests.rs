//! A drawing group in the body draws its pictures at their places, and one on a line takes
//! the room of its extent and its effect extent there (issue #3037). The picture placements
//! for #3037 are from Word 16.118 for Mac. Header and footer groups can use an anchor
//! (#3173) or share a line with text (#3175). Content controls keep their labels (#3178).
use super::inline_picture_tests::{
    LEFT_PT, Page, TEXT_DESCENT_PT, emu, is_near, paragraph, text, transform,
};

const GROUP: &str = "http://schemas.microsoft.com/office/word/2010/wordprocessingGroup";
const SHAPE: &str = "http://schemas.microsoft.com/office/word/2010/wordprocessingShape";

type Point = (f64, f64);

/// `a:xfrm` of a group of this size whose children count from `child_offset` in an extent
/// of `child_size`.
fn group_transform(offset: Point, size: Point, child_offset: Point, child_size: Point) -> String {
    format!(
        r#"<wpg:grpSpPr><a:xfrm><a:off x="{}" y="{}"/><a:ext cx="{}" cy="{}"/><a:chOff x="{}" y="{}"/><a:chExt cx="{}" cy="{}"/></a:xfrm></wpg:grpSpPr>"#,
        emu(offset.0),
        emu(offset.1),
        emu(size.0),
        emu(size.1),
        emu(child_offset.0),
        emu(child_offset.1),
        emu(child_size.0),
        emu(child_size.1),
    )
}

fn group(transform: &str, children: &str) -> String {
    format!(r#"<wpg:wgp xmlns:wpg="{GROUP}"><wpg:cNvGrpSpPr/>{transform}{children}</wpg:wgp>"#)
}

/// A group of `size` whose children count in points.
fn plain_group(size: Point, children: &str) -> String {
    group(
        &group_transform((0.0, 0.0), size, (0.0, 0.0), size),
        children,
    )
}

fn inner_group(transform: &str, children: &str) -> String {
    format!(
        r#"<wpg:grpSp><wpg:cNvPr id="8" name="Group"/><wpg:cNvGrpSpPr/>{transform}{children}</wpg:grpSp>"#
    )
}

fn picture_with(properties: &str, crop: &str) -> String {
    format!(
        r#"<pic:pic><pic:nvPicPr><pic:cNvPr id="5" name="Picture"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rIdImage1"/>{crop}<a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr>{properties}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic>"#
    )
}

/// `a:xfrm` with `attributes` of a child of `size` at `offset`.
fn placed(offset: Point, size: Point, attributes: &str) -> String {
    transform(size, attributes).replace(
        r#"<a:off x="0" y="0"/>"#,
        &format!(r#"<a:off x="{}" y="{}"/>"#, emu(offset.0), emu(offset.1)),
    )
}

fn picture(offset: Point, size: Point, attributes: &str) -> String {
    picture_with(&placed(offset, size, attributes), "")
}

fn shape(offset: Point, size: Point, content: &str) -> String {
    let content: String = if content.is_empty() {
        String::new()
    } else {
        format!("<wps:txbx><w:txbxContent>{content}</w:txbxContent></wps:txbx>")
    };
    format!(
        r#"<wps:wsp xmlns:wps="{SHAPE}"><wps:cNvPr id="6" name="Shape"/><wps:cNvSpPr/><wps:spPr>{}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="D0D0D0"/></a:solidFill></wps:spPr>{content}<wps:bodyPr lIns="0" tIns="0" rIns="0" bIns="0"/></wps:wsp>"#,
        placed(offset, size, "")
    )
}

fn inline(size: Point, effect: [f64; 4], group: &str) -> String {
    let [left, top, right, bottom] = effect.map(emu);
    format!(
        r#"<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="{}" cy="{}"/><wp:effectExtent l="{left}" t="{top}" r="{right}" b="{bottom}"/><wp:docPr id="2" name="Drawing"/><a:graphic><a:graphicData uri="{GROUP}">{group}</a:graphicData></a:graphic></wp:inline></w:drawing></w:r>"#,
        emu(size.0),
        emu(size.1)
    )
}

fn anchored(offset: Point, size: Point, wrap: &str, group: &str) -> String {
    format!(
        r#"<w:r><w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="2" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="column"><wp:posOffset>{}</wp:posOffset></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>{}</wp:posOffset></wp:positionV><wp:extent cx="{}" cy="{}"/><wp:effectExtent l="0" t="0" r="0" b="0"/>{wrap}<wp:docPr id="2" name="Drawing"/><wp:cNvGraphicFramePr/><a:graphic><a:graphicData uri="{GROUP}">{group}</a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>"#,
        emu(offset.0),
        emu(offset.1),
        emu(size.0),
        emu(size.1)
    )
}

/// The corners of the pictures from the top left clockwise, from `(left, top)`.
fn corners(page: &Page, (left, top): Point) -> Vec<[Point; 4]> {
    page.pictures
        .iter()
        .map(|picture| picture.corners.map(|(x, y)| (x - left, y - top)))
        .collect()
}

fn are_near(found: &[[Point; 4]], expected: &[[Point; 4]]) -> bool {
    found.len() == expected.len()
        && found
            .iter()
            .flatten()
            .zip(expected.iter().flatten())
            .all(|(found, expected)| is_near(found.0, expected.0) && is_near(found.1, expected.1))
}

fn upright((left, top): Point, (right, bottom): Point) -> [Point; 4] {
    [(left, top), (right, top), (right, bottom), (left, bottom)]
}

mod anchored_story_group {
    use super::super::story_picture_tests::{build_package, flow_page};
    use super::super::{
        Block, Color, ConvertOptions, DocxParser, HeaderFooterShapeContent, Parser,
    };
    use super::*;

    fn on_page(at: Point, size: Point, content: &str) -> String {
        anchored(at, size, "<wp:wrapNone/>", content)
            .replace("relativeFrom=\"column\"", "relativeFrom=\"page\"")
            .replace("relativeFrom=\"paragraph\"", "relativeFrom=\"page\"")
    }

    #[test]
    fn header_preserves_child_paint_order_and_insets() {
        let data = include_bytes!("../../../../tests/fixtures/docx/issue-3173-header-group.docx");
        let (doc, _) = DocxParser.parse(data, &ConvertOptions::default()).unwrap();
        let header = flow_page(&doc).header.as_ref().unwrap();
        let [group] = header.shapes.as_slice() else {
            panic!("expected one anchored group");
        };
        assert!(group.behind_text);
        assert_eq!((group.frame.x, group.frame.y), (Some(24.0), Some(20.0)));
        assert_eq!((group.width, group.height), (288.0, 128.0));
        let HeaderFooterShapeContent::TextBox(frame) = &group.content else {
            panic!("the last gradient replaced the whole group");
        };
        let shapes: Vec<_> = frame
            .content
            .iter()
            .map(|block| {
                let Block::FloatingShape(child) = block else {
                    panic!("expected four shapes");
                };
                child
            })
            .collect();
        assert_eq!(shapes.len(), 4);
        assert_eq!(shapes[0].shape.fill, Some(Color::new(20, 47, 75)));
        assert_eq!(shapes[1].shape.fill, Some(Color::new(80, 195, 172)));
        assert_eq!(shapes[2].shape.fill, Some(Color::new(240, 187, 66)));
        let stripe = shapes[3];
        assert_eq!((stripe.offset_x, stripe.offset_y), (16.0, 60.0));
        assert_eq!((stripe.width, stripe.height), (256.0, 54.0));
        let gradient = stripe.shape.gradient_fill.as_ref().unwrap();
        assert_eq!(gradient.stops.last().unwrap().opacity, Some(0.0));
    }

    #[test]
    fn a_footer_group_keeps_both_opacities_of_a_pattern_fill() {
        let size = (160.0, 50.0);
        let child = shape((0.0, 0.0), size, "").replace(
            r#"<a:solidFill><a:srgbClr val="D0D0D0"/></a:solidFill>"#,
            r#"<a:pattFill prst="wdDnDiag">
                 <a:fgClr><a:srgbClr val="0A141E"><a:alpha val="80000"/></a:srgbClr></a:fgClr>
                 <a:bgClr><a:srgbClr val="DCE6F0"><a:alpha val="40%"/></a:srgbClr></a:bgClr>
               </a:pattFill>"#,
        );
        let group = on_page((30.0, 720.0), size, &plain_group(size, &child));
        let package = build_package("<w:p/>", &paragraph("", &group));
        let (doc, _) = DocxParser
            .parse(&package, &ConvertOptions::default())
            .unwrap();
        let output = crate::render::typst_gen::generate_typst(&doc).unwrap();
        assert!(output.source.contains("tiling("));
        assert!(output.source.contains("rgb(10, 20, 30, 204)"));
        assert!(output.source.contains("rgb(220, 230, 240, 102)"));
    }

    #[test]
    fn footer_composes_nested_picture_offsets_once_and_keeps_the_next_picture() {
        let size = (200.0, 80.0);
        let nested = inner_group(
            &group_transform((80.0, 20.0), (100.0, 50.0), (5.0, 10.0), (50.0, 25.0)),
            &picture((10.0, 12.0), (15.0, 8.0), ""),
        );
        let members = [
            shape((0.0, 0.0), size, ""),
            picture((14.0, 12.0), (34.0, 20.0), ""),
            nested,
        ]
        .concat();
        let group = on_page((40.0, 700.0), size, &plain_group(size, &members));
        let next = on_page(
            (300.0, 730.0),
            (20.0, 30.0),
            &picture((0.0, 0.0), (20.0, 30.0), ""),
        )
        .replace(
            GROUP,
            "http://schemas.openxmlformats.org/drawingml/2006/picture",
        );
        let package = build_package("<w:p/>", &paragraph("", &[group, next].concat()));
        let page = Page::of_package(&package);
        let placed = corners(&page, (0.0, 0.0));
        let expected = [
            upright((54.0, 712.0), (88.0, 732.0)),
            upright((130.0, 724.0), (160.0, 740.0)),
            upright((300.0, 730.0), (320.0, 760.0)),
        ];
        assert!(are_near(&placed, &expected), "{placed:?}");
    }

    #[test]
    fn fixed_text_box_in_a_group_clips_only_its_own_label() {
        let size = (240.0, 52.0);
        // With automatic spacing a substitute font can put the top of
        // the third line inside the short box, keeping that run searchable.
        let rows = |last| {
            ["First", "Second", last]
                .map(|s| paragraph(r#"w:line="240" w:lineRule="exact""#, &text(s)))
                .concat()
        };
        let left = shape((4.0, 4.0), (104.0, 17.0), &rows("Hidden"))
            .replace(r#"bIns="0"/>"#, r#"bIns="0"><a:noAutofit/></wps:bodyPr>"#);
        let right = shape((124.0, 4.0), (104.0, 48.0), &rows("Visible"));
        let pair = plain_group(size, &(left + &right));
        let header = paragraph("", &on_page((24.0, 16.0), size, &pair));
        let footer = paragraph("", &inline(size, [0.0; 4], &pair));
        let page = Page::of_package(&build_package(&header, &footer));
        for (word, expected) in [("First", 4), ("Second", 4), ("Visible", 2), ("Hidden", 0)] {
            assert_eq!(
                page.texts.iter().filter(|run| run.0 == word).count(),
                expected,
                "{:?}",
                page.texts
            );
        }
    }

    #[test]
    fn fixed_text_box_keeps_accents_above_the_first_line() {
        let size = (140.0, 36.0);
        let first = r#"<w:r><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="32"/></w:rPr><w:t>ÅÉÖ</w:t></w:r>"#;
        let rows = paragraph("", first) + &paragraph("", &text("Pier"));
        let member = shape((0.0, 0.0), size, &rows)
            .replace(r#"bIns="0"/>"#, r#"bIns="0"><a:noAutofit/></wps:bodyPr>"#);
        let header = paragraph(
            "",
            &on_page((24.0, 19.0), size, &member).replace(GROUP, SHAPE),
        );
        let data = build_package(&header, "<w:p/>");
        let (doc, _) = DocxParser.parse(&data, &ConvertOptions::default()).unwrap();
        let output = crate::render::typst_gen::generate_typst(&doc).unwrap();
        let runs = crate::render::pdf::compiled_text_runs(&output.source, 0).unwrap();
        let word = runs.iter().find(|run| run.text == "ÅÉÖ").unwrap();
        assert!(!word.clipped_above, "{word:?}");
    }

    #[test]
    fn fixed_text_box_pinned_to_the_page_bottom_can_overflow() {
        let size = (150.0, 36.0);
        let footer = |anchor: &str, fixed: bool, lines: &[&str]| {
            let rows: String = lines.iter().map(|s| paragraph("", &text(s))).collect();
            let fit = if fixed { "<a:noAutofit/>" } else { "" };
            let member = shape((0.0, 0.0), size, &rows).replace(
                r#"bIns="0"/>"#,
                &format!(r#"bIns="50800" anchor="{anchor}">{fit}</wps:bodyPr>"#),
            );
            let drawing = on_page((24.0, 0.0), size, &member)
                .replace(GROUP, SHAPE)
                .replace(
                    "<wp:posOffset>0</wp:posOffset>",
                    "<wp:align>bottom</wp:align>",
                );
            let data = build_package("<w:p/>", &paragraph("", &drawing));
            let (doc, _) = DocxParser.parse(&data, &ConvertOptions::default()).unwrap();
            let output = crate::render::typst_gen::generate_typst(&doc).unwrap();
            crate::render::pdf::compiled_text_runs(&output.source, 0).unwrap()
        };
        let lines = ["Pier", "Port", "Quay", "Boat", "Dock", "End"];
        let first = |anchor, fixed, lines: &[&str]| {
            let runs = footer(anchor, fixed, lines);
            if fixed {
                assert!(runs.iter().all(|run| run.text != "End"), "{runs:?}");
            }
            runs.into_iter().find(|run| run.text == "Pier").unwrap()
        };
        let top = first("t", true, &lines);
        let bottom = first("b", true, &lines);
        assert!(is_near(bottom.baseline_pt, top.baseline_pt));
        assert!(is_near(bottom.clip_bottom_pt.unwrap(), 841.9 - 4.0));
        assert!(is_near(
            first("b", true, &lines[..1]).baseline_pt,
            first("b", false, &lines[..1]).baseline_pt,
        ));
    }

    #[test]
    fn fixed_text_box_in_a_story_ends_at_the_bottom_inset() {
        let rows = ["First", "Second", "Third", "Hidden"]
            .map(|s| paragraph("", &text(s)))
            .concat();
        let size = (140.0, 36.0);
        let member = shape((0.0, 0.0), size, &rows).replace(
            r#"bIns="0"/>"#,
            r#"bIns="127000"><a:noAutofit/></wps:bodyPr>"#,
        );
        let story = |y| paragraph("", &on_page((36.0, y), size, &member).replace(GROUP, SHAPE));
        let data = build_package(&story(20.0), &story(660.0));
        let (doc, _) = DocxParser.parse(&data, &ConvertOptions::default()).unwrap();
        let output = crate::render::typst_gen::generate_typst(&doc).unwrap();
        let runs = crate::render::pdf::compiled_text_runs(&output.source, 0).unwrap();
        assert!(!runs.iter().any(|run| run.text.contains("Hidden")));
        for edge in [46.0, 686.0] {
            assert!(
                runs.iter().any(|run| run.text == "First"
                    && run.clip_bottom_pt.is_some_and(|y| is_near(y, edge))),
                "{runs:?}"
            );
        }
    }

    #[test]
    fn each_visible_label_stays_with_its_shape_and_next_anchor() {
        let size = (240.0, 40.0);
        let label = |x, name| shape((x, 4.0), (100.0, 30.0), &paragraph("", &text(name)));
        let hidden = on_page(
            (10.0, 20.0),
            size,
            &plain_group(size, &label(6.0, "Hidden")),
        )
        .replace("<wp:docPr ", "<wp:docPr hidden=\"1\" ");
        let members = [label(10.0, "Morning"), label(126.0, "Evening")].concat();
        let group = on_page((40.0, 30.0), size, &plain_group(size, &members));
        let next = on_page((320.0, 30.0), (100.0, 30.0), &label(0.0, "Next")).replace(GROUP, SHAPE);
        let end = on_page(
            (432.0, 30.0),
            (120.0, 40.0),
            &plain_group((120.0, 40.0), &label(12.0, "Last")),
        );
        let header = paragraph("", &[group, hidden, next, end].concat());
        let page = Page::of_package(&build_package(&header, "<w:p/>"));
        for (name, x) in [
            ("Morning", 50.0),
            ("Evening", 166.0),
            ("Next", 320.0),
            ("Last", 444.0),
        ] {
            assert_eq!(
                page.texts.iter().filter(|run| run.0 == name).count(),
                1,
                "{:?}",
                page.texts
            );
            assert!(is_near(page.text(name).0, x), "{:?}", page.texts);
        }
        assert!(page.texts.iter().all(|run| run.0 != "Hidden"));
    }
}

mod inline_story_group {
    use super::super::story_picture_tests::{build_package, flow_page};
    use super::super::{Block, Color, ConvertOptions, DocxParser, Parser};
    use super::*;
    use crate::ir::HFInline;

    #[test]
    fn header_group_occupies_one_run_and_keeps_the_order_of_its_panels() {
        let data =
            include_bytes!("../../../../tests/fixtures/docx/issue-3175-inline-header-group.docx");
        let (doc, _) = DocxParser.parse(data, &ConvertOptions::default()).unwrap();
        let header = flow_page(&doc).header.as_ref().unwrap();
        assert!(header.shapes.is_empty());
        let [HFInline::Run(run)] = header.paragraphs[0].elements.as_slice() else {
            panic!("the three shapes need a single place on the line");
        };
        let frame = run.inline_box.as_ref().unwrap();
        assert_eq!((frame.width, frame.height), (196.0, 56.0));
        let panels: Vec<_> = frame
            .content
            .iter()
            .map(|part| {
                let Block::FloatingShape(panel) = part else {
                    panic!("expected a filled rectangle");
                };
                (
                    panel.offset_x,
                    panel.offset_y,
                    panel.width,
                    panel.height,
                    panel.shape.fill,
                )
            })
            .collect();
        assert_eq!(
            panels,
            [
                (0.0, 0.0, 196.0, 56.0, Some(Color::new(20, 47, 75))),
                (8.0, 8.0, 76.0, 40.0, Some(Color::new(80, 195, 172))),
                (94.0, 8.0, 94.0, 40.0, Some(Color::new(219, 129, 69))),
            ]
        );
    }

    #[test]
    fn footer_counts_effect_extents_once_and_places_both_pictures_from_the_baseline() {
        let size = (150.0, 48.0);
        let children = [
            picture((8.0, 5.0), (28.0, 16.0), ""),
            picture((70.0, 18.0), (44.0, 22.0), ""),
        ]
        .concat();
        let drawing = inline(size, [7.0, 6.0, 9.0, 4.0], &plain_group(size, &children));
        let footer = paragraph("", &[drawing, text("Next")].concat());
        let page = Page::of_package(&build_package("<w:p/>", &footer));
        let (next, baseline) = page.text("Next");
        // 72pt page margin, 7pt left effect, 150pt drawing, 9pt right effect.
        assert!(is_near(next, 238.0), "{next}");
        let placed = corners(&page, (72.0, baseline));
        let expected = [
            upright((15.0, -47.0), (43.0, -31.0)),
            upright((77.0, -34.0), (121.0, -12.0)),
        ];
        assert!(are_near(&placed, &expected), "{placed:?}");
    }

    #[test]
    fn transparent_groups_still_reserve_their_width_and_effect_margins() {
        let size = (88.0, 32.0);
        let clear = shape((8.0, 2.0), (68.0, 28.0), "").replace(
            r#"<a:solidFill><a:srgbClr val="D0D0D0"/></a:solidFill>"#,
            "<a:noFill/><a:ln><a:noFill/></a:ln>",
        );
        let group = inline(size, [4.0, 0.0, 6.0, 0.0], &plain_group(size, &clear));
        let header = paragraph("", &[group, text("After")].concat());
        let page = Page::of_package(&build_package(&header, "<w:p/>"));
        let (after, _) = page.text("After");
        // The 72pt margin precedes the entire 98pt inline frame.
        assert!(is_near(after, 170.0), "{after}");
    }

    fn label(name: &str, width: f64) -> String {
        let size = (width, 24.0);
        let child = shape((4.0, 1.0), (width - 8.0, 22.0), &paragraph("", &text(name)));
        inline(size, [0.0; 4], &plain_group(size, &child))
    }

    #[test]
    fn a_group_inside_a_story_table_cannot_take_the_next_paragraphs_label() {
        let cell = paragraph("", &label("Middle", 86.0));
        let table = format!(
            r#"<w:tbl><w:tblPr><w:tblW w:w="4400" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4400"/></w:tblGrid><w:tr><w:tc>{cell}</w:tc></w:tr></w:tbl>"#
        );
        let header = [
            paragraph("", &label("First", 60.0)),
            table,
            paragraph("", &[label("Last", 108.0), text("End")].concat()),
        ]
        .concat();
        let page = Page::of_package(&build_package(&header, "<w:p/>"));
        for name in ["First", "Middle", "Last", "End"] {
            assert_eq!(
                page.texts.iter().filter(|r| r.0 == name).count(),
                1,
                "{:?}",
                page.texts
            );
        }
        assert!(page.text("First").1 < page.text("Middle").1);
        assert!(page.text("Middle").1 < page.text("Last").1);
        assert!(is_near(page.text("End").0, 180.0));
    }

    #[test]
    fn a_field_instruction_does_not_print_or_replace_a_group_in_the_result() {
        let instruction = label("Ignore", 72.0);
        let result = label("Print", 96.0);
        let field = format!(
            r#"<w:r><w:fldChar w:fldCharType="begin"/><w:instrText> IF </w:instrText></w:r>{instruction}<w:r><w:fldChar w:fldCharType="separate"/></w:r>{result}<w:r><w:fldChar w:fldCharType="end"/></w:r>"#
        );
        let footer = paragraph("", &[text("Before"), field, label("Tail", 80.0)].concat());
        let page = Page::of_package(&build_package("<w:p/>", &footer));
        assert!(page.texts.iter().all(|r| r.0 != "Ignore"));
        assert!(page.text("Before").0 < page.text("Print").0);
        assert!(is_near(page.text("Tail").0 - page.text("Print").0, 96.0));
    }

    #[test]
    fn a_cached_page_field_cannot_donate_a_drawing_to_the_next_run() {
        let cached = label("Stored", 64.0);
        let field = format!(r#"<w:fldSimple w:instr=" PAGE ">{cached}</w:fldSimple>"#);
        let header = paragraph("", &[field, label("Current", 90.0)].concat());
        let page = Page::of_package(&build_package(&header, "<w:p/>"));
        assert!(page.texts.iter().any(|r| r.0 == "1"), "{:?}", page.texts);
        assert!(
            page.texts.iter().any(|r| r.0 == "Current"),
            "{:?}",
            page.texts
        );
        assert!(page.texts.iter().all(|r| r.0 != "Stored"));
    }

    #[test]
    fn nested_pictures_and_the_following_drawing_keep_their_own_offsets_and_descriptions() {
        let size = (156.0, 48.0);
        let nested = inner_group(
            &group_transform((36.0, 8.0), (80.0, 32.0), (4.0, 2.0), (40.0, 16.0)),
            &picture((10.0, 4.0), (12.0, 7.0), ""),
        );
        let group = inline(size, [0.0; 4], &plain_group(size, &nested))
            .replace("<wp:docPr ", r#"<wp:docPr descr="Route" "#);
        let logo = inline(
            (22.0, 22.0),
            [0.0; 4],
            &picture((0.0, 0.0), (22.0, 22.0), ""),
        )
        .replace(
            GROUP,
            "http://schemas.openxmlformats.org/drawingml/2006/picture",
        )
        .replace("<wp:docPr ", r#"<wp:docPr descr="Logo" "#);
        let header = paragraph("", &[group, logo, text("Key")].concat());
        let package = build_package(&header, "<w:p/>");
        let page = Page::of_package(&package);
        let (left, baseline) = page.text("Key");
        assert!(is_near(left, 250.0), "{left}");
        let placed = corners(&page, (72.0, baseline));
        assert!(
            are_near(
                &placed,
                &[
                    upright((48.0, -36.0), (72.0, -22.0)),
                    upright((156.0, -22.0), (178.0, 0.0)),
                ]
            ),
            "{placed:?}"
        );
        let (doc, _) = DocxParser
            .parse(&package, &ConvertOptions::default())
            .unwrap();
        let header = flow_page(&doc).header.as_ref().unwrap();
        let descriptions: Vec<_> = header.paragraphs[0]
            .elements
            .iter()
            .filter_map(|element| {
                let HFInline::Run(run) = element else {
                    return None;
                };
                let frame = run.inline_box.as_ref()?;
                let picture = match frame.content.as_slice() {
                    [Block::FloatingTextBox(child)] => child.content.first()?,
                    [block] => block,
                    _ => return None,
                };
                let Block::Image(image) = picture else {
                    return None;
                };
                image.description.alt_text.as_deref()
            })
            .collect();
        assert_eq!(descriptions, ["Route", "Logo"]);
    }
}

mod group_content_controls {
    use super::super::{
        ConvertOptions, DocxParser, Parser, hidden_drawing_tests, story_picture_tests,
    };
    use super::*;

    fn control(content: &str) -> String {
        format!(
            r#"<w:sdt><w:sdtPr><w:alias w:val="Metadata"/></w:sdtPr><w:sdtContent>{content}</w:sdtContent></w:sdt>"#
        )
    }

    #[test]
    fn a_block_control_keeps_its_label_in_the_correct_shape() {
        let page = Page::of_package(include_bytes!(
            "../../../../tests/fixtures/docx/issue-3178-group-content-controls.docx"
        ));
        assert_eq!(page.texts.len(), 2, "{:?}", page.texts);
        let gap = page.text("Evening").1 - page.text("Morning").1;
        assert!(is_near(gap, 68.0), "{:?}", page.texts);
    }

    #[test]
    fn nested_controls_keep_paragraphs_and_tables_in_order_in_a_header() {
        let first = paragraph("", &text("Map"));
        let table = format!(
            r#"<w:tbl><w:tblPr><w:tblW w:type="dxa" w:w="2400"/></w:tblPr><w:tblGrid><w:gridCol w:w="2400"/></w:tblGrid><w:tr><w:tc>{}</w:tc></w:tr></w:tbl>"#,
            paragraph("", &text("Key"))
        );
        let last = paragraph("", &control(&text("Scale")));
        let content = [first, control(&control(&table)), control(""), last].concat();
        let size = (120.0, 100.0);
        let member = shape((0.0, 0.0), size, &content);
        let drawing = anchored(
            (10.0, 0.0),
            size,
            "<wp:wrapNone/>",
            &plain_group(size, &member),
        );
        let header = paragraph("", &drawing);
        let page = Page::of_package(&story_picture_tests::build_package(&header, "<w:p/>"));
        assert_eq!(page.texts.iter().filter(|run| run.0 == "Key").count(), 1);
        assert!(page.texts.iter().all(|run| run.0 != "Metadata"));
        assert!(page.text("Map").1 < page.text("Key").1);
        assert!(page.text("Key").1 < page.text("Scale").1);
    }

    #[test]
    fn an_inline_group_in_a_cell_keeps_both_nested_labels() {
        let line = |word| control(&paragraph("", &text(word)));
        let content = control(&[line("North"), line("South")].concat());
        let size = (100.0, 50.0);
        let member = shape((0.0, 0.0), size, &content);
        let drawing = inline(size, [0.0; 4], &plain_group(size, &member));
        let page = Page::of(&format!(
            r#"<w:tbl><w:tblPr><w:tblW w:w="3000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid><w:tr><w:tc>{}</w:tc></w:tr></w:tbl>{}"#,
            paragraph("", &drawing),
            paragraph("", &text("End")),
        ));
        assert_eq!(page.texts.len(), 3, "{:?}", page.texts);
        assert!(page.text("North").1 < page.text("South").1);
        assert!(page.text("South").1 < page.text("End").1);
    }

    #[test]
    fn the_following_body_paragraph_keeps_its_page_break() {
        let size = (120.0, 40.0);
        let content = control(&paragraph("", &text("Monday")));
        let member = shape((0.0, 0.0), size, &content);
        let drawing = anchored(
            (10.0, 0.0),
            size,
            "<wp:wrapNone/>",
            &plain_group(size, &member),
        );
        let body = format!(
            "{}<w:p><w:pPr><w:pageBreakBefore/></w:pPr>{}</w:p>",
            paragraph("", &drawing),
            text("Tuesday")
        );
        let package = hidden_drawing_tests::build_package(&body, None);
        let (doc, _) = DocxParser
            .parse(&package, &ConvertOptions::default())
            .unwrap();
        let output = crate::render::typst_gen::generate_typst(&doc).unwrap();
        let second = crate::render::pdf::compiled_text_runs(&output.source, 1).unwrap();
        assert_eq!(second.len(), 1);
        assert_eq!(second[0].text, "Tuesday");
    }
}

struct Case {
    name: &'static str,
    extent: Point,
    effect: [f64; 4],
    group: String,
    room: Point,
    /// The corners of the pictures in Word, from the left end of the drawing and the
    /// baseline.
    pictures: Vec<[Point; 4]>,
}

#[rustfmt::skip]
fn cases() -> Vec<Case> {
    const TURNED: &str = r#"rot="5400000""#;
    const SLANTED: &str = r#"rot="1800000""#;
    let case = |name, extent, group, room, pictures| Case { name, extent, effect: [0.0; 4], group, room, pictures };
    let origin: Point = (0.0, 0.0);
    let small: Point = (40.0, 20.0);
    let wide: Point = (100.0, 60.0);
    let back = shape(origin, wide, "");
    vec![
        case("pictures and shapes", (160.0, 60.0), plain_group((160.0, 60.0), &format!("{}{}{}{}",
                shape(origin, (160.0, 60.0), ""), picture((5.0, 5.0), (60.0, 30.0), ""), picture((110.0, 10.0), (40.0, 40.0), ""), shape((70.0, 20.0), (30.0, 20.0), &paragraph("", &text("in"))))),
            (160.0, 60.0), vec![upright((5.0, -54.9), (65.0, -24.9)), upright((110.0, -49.9), (150.0, -9.9))]),
        case("an extent narrower than the group", (80.0, 60.0), plain_group((160.0, 60.0), &picture((10.0, 10.0), (80.0, 40.0), "")),
            (80.0, 60.0), vec![upright((10.0, -49.9), (90.0, -9.9))]),
        case("an extent larger than the group", (100.0, 100.0), plain_group((50.0, 25.0), &picture((10.0, 10.0), (20.0, 10.0), "")),
            (100.0, 100.0), vec![upright((10.0, -89.8), (30.0, -79.8))]),
        case("child coordinates of its own", (120.0, 60.0), group(&group_transform(origin, (120.0, 60.0), (100.0, 100.0), (60.0, 20.0)), &picture((110.0, 105.0), (40.0, 10.0), "")),
            (120.0, 60.0), vec![upright((20.0, -45.0), (100.0, -15.0))]),
        case("a nested group", (160.0, 60.0), plain_group((160.0, 60.0), &format!("{}{}", shape(origin, (160.0, 60.0), ""),
                inner_group(&group_transform((80.0, 10.0), (60.0, 40.0), (5.0, 5.0), (30.0, 40.0)), &format!("{}{}", shape((5.0, 5.0), (30.0, 40.0), ""), picture((10.0, 15.0), (20.0, 20.0), ""))))),
            (160.0, 60.0), vec![upright((90.0, -39.9), (130.0, -19.9))]),
        Case { effect: [5.0, 10.0, 15.0, 20.0], ..case("an effect extent", (80.0, 40.0), plain_group((80.0, 40.0), &picture((10.0, 10.0), small, "")),
            (100.0, 70.0), vec![upright((15.0, -49.8), (55.0, -29.8))]) },
        case("a quarter turn", wide, plain_group(wide, &format!("{back}{}", picture((20.0, 20.0), small, TURNED))),
            wide, vec![[(50.0, -49.9), (50.0, -9.9), (30.0, -9.9), (30.0, -49.9)]]),
        case("a mirrored picture turned by 30 degrees", wide, plain_group(wide, &format!("{back}{}", picture((20.0, 20.0), small, &format!(r#"{SLANTED} flipH="1""#)))),
            wide, vec![[(62.3, -28.5), (27.7, -48.5), (17.7, -31.2), (52.3, -11.2)]]),
        case("a cropped picture", wide, plain_group(wide, &format!("{back}{}", picture_with(&placed((20.0, 20.0), small, ""), r#"<a:srcRect l="50000"/>"#))),
            wide, vec![upright((20.0, -39.9), (60.0, -19.9))]),
        case("a quarter turn in a stretched group", (120.0, 40.0), group(&group_transform(origin, (120.0, 40.0), origin, (60.0, 40.0)), &picture((10.0, 10.0), small, TURNED)),
            (120.0, 40.0), vec![[(80.0, -39.8), (80.0, 0.2), (40.0, 0.2), (40.0, -39.8)]]),
        case("a turn by 30 degrees in a stretched group", (120.0, 40.0), group(&group_transform(origin, (120.0, 40.0), origin, (60.0, 40.0)), &picture((10.0, 10.0), small, SLANTED)),
            (120.0, 40.0), vec![[(30.4, -48.5), (99.6, -8.5), (89.6, 8.8), (20.4, -31.2)]]),
        case("a picture without a transform", (120.0, 60.0), plain_group((120.0, 60.0), &format!("{}{}", shape(origin, (120.0, 60.0), ""), picture_with("", ""))),
            (120.0, 60.0), Vec::new()),
        case("pictures over the edges", (80.0, 40.0), plain_group((80.0, 40.0), &format!("{}{}", picture((60.0, -10.0), small, ""), picture((-20.0, 30.0), small, ""))),
            (80.0, 40.0), vec![upright((60.0, -49.8), (100.0, -29.8)), upright((-20.0, -9.8), (20.0, 10.2))]),
    ]
}

#[test]
fn a_group_on_a_line_of_text_takes_its_extent_and_draws_its_pictures() {
    let mut differences: Vec<String> = Vec::new();
    for case in cases() {
        let drawing: String = inline(case.extent, case.effect, &case.group);
        let page = Page::of(&format!(
            "{}{}",
            paragraph("", &text("Above")),
            paragraph("", &format!("{drawing}{}", text("Beside"))),
        ));
        let (_, above) = page.text("Above");
        let (left, baseline) = page.text("Beside");
        let room: Point = (left - LEFT_PT, baseline - above - TEXT_DESCENT_PT);
        if !is_near(room.0, case.room.0) || !is_near(room.1, case.room.1) {
            differences.push(format!(
                "{}: room {room:.1?}, in Word {:?}",
                case.name, case.room
            ));
        }
        let found = corners(&page, (LEFT_PT, baseline));
        if !are_near(&found, &case.pictures) {
            differences.push(format!(
                "{}: {found:.1?}, in Word {:?}",
                case.name, case.pictures
            ));
        }
        // Word draws what stands over the edge of the group.
        if page.pictures.iter().any(|picture| picture.clip.is_some()) {
            differences.push(format!("{}: cut off", case.name));
        }
    }
    assert!(differences.is_empty(), "{differences:#?}");
}

#[test]
fn groups_alone_on_a_line_stand_side_by_side() {
    let first: String = inline(
        (60.0, 30.0),
        [0.0; 4],
        &plain_group((60.0, 30.0), &picture((0.0, 0.0), (60.0, 30.0), "")),
    );
    let second: String = inline(
        (40.0, 50.0),
        [0.0; 4],
        &plain_group((40.0, 50.0), &picture((0.0, 0.0), (40.0, 50.0), "")),
    );
    // A picture beside a group stands on the line of the group.
    let alone: String = first.replace(
        GROUP,
        "http://schemas.openxmlformats.org/drawingml/2006/picture",
    );
    let graphic_start: usize = alone.find("<wpg:wgp").unwrap();
    let graphic_end: usize = alone.find("</a:graphicData>").unwrap();
    let alone: String = format!(
        "{}{}{}",
        &alone[..graphic_start],
        picture((0.0, 0.0), (60.0, 30.0), ""),
        &alone[graphic_end..]
    );
    for left_drawing in [&first, &alone] {
        for (jc, start) in [("left", 0.0), ("center", (451.3 - 100.0) / 2.0)] {
            let page = Page::of(&format!(
                r#"{}<w:p><w:pPr><w:spacing w:before="0" w:after="0"/><w:jc w:val="{jc}"/></w:pPr>{left_drawing}{second}</w:p>{}"#,
                paragraph("", &text("Above")),
                paragraph("", &text("Below")),
            ));
            let bottom: f64 = page.text("Above").1 + TEXT_DESCENT_PT + 50.0;
            let below: f64 = page.text("Below").1;
            assert!(is_near(below - bottom, 9.3), "{jc}: {}", below - bottom);
            let found = corners(&page, (LEFT_PT + start, bottom));
            let expected = [
                upright((0.0, -30.0), (60.0, 0.0)),
                upright((60.0, -50.0), (100.0, 0.0)),
            ];
            assert!(are_near(&found, &expected), "{jc}: {found:.1?}");
        }
    }
}

/// Word keeps an exact line at its height and draws the whole group over the line above it.
/// It adds what a multiple gives the text of a line below the group.
#[test]
fn a_group_is_not_cut_off_by_an_exact_line() {
    let size: Point = (100.0, 60.0);
    let drawing: String = inline(
        size,
        [0.0; 4],
        &plain_group(size, &picture((5.0, 5.0), (60.0, 30.0), "")),
    );
    for (spacing, line_above, next_line) in [
        (r#"w:line="400" w:lineRule="exact""#, 16.0, 13.2),
        (r#"w:line="480" w:lineRule="auto""#, 60.0, 23.1),
    ] {
        let beside: String = text("Beside");
        for text_beside in [beside.as_str(), ""] {
            let page = Page::of(&format!(
                "{}{}{}",
                paragraph("", &text("Above")),
                paragraph(spacing, &format!("{drawing}{text_beside}")),
                paragraph("", &text("Below")),
            ));
            let line_top: f64 = page.text("Above").1 + TEXT_DESCENT_PT;
            let baseline: f64 = line_top + line_above;
            let case: String = format!("{spacing} with {text_beside:?}");
            // Without text on it, a line at a multiple ends below the drawing.
            let next: f64 = if text_beside.is_empty() && line_above == 60.0 {
                next_line - TEXT_DESCENT_PT
            } else {
                next_line
            };
            let below: f64 = page.text("Below").1 - baseline;
            assert!(is_near(below, next), "{case}: {below}, in Word {next}");
            let found = corners(&page, (LEFT_PT, baseline));
            assert!(
                are_near(&found, &[upright((5.0, -55.0), (65.0, -25.0))]),
                "{case}: {found:.1?}"
            );
            assert_eq!(page.pictures[0].clip, None, "{case}");
        }
    }
}

#[test]
fn an_anchored_group_draws_its_pictures_from_the_anchor() {
    let size: Point = (160.0, 60.0);
    let children: String = format!(
        "{}{}{}",
        shape((0.0, 0.0), size, ""),
        picture((5.0, 5.0), (60.0, 30.0), ""),
        picture((110.0, 10.0), (40.0, 40.0), r#"rot="1800000""#),
    );
    for wrap in ["<wp:wrapNone/>", r#"<wp:wrapSquare wrapText="bothSides"/>"#] {
        let page = Page::of(&format!(
            "{}{}",
            paragraph("", &text("Above")),
            paragraph(
                "",
                &format!(
                    "{}{}",
                    anchored((50.0, 10.0), size, wrap, &plain_group(size, &children)),
                    text("Anchor")
                )
            ),
        ));
        let line_top: f64 = page.text("Above").1 + TEXT_DESCENT_PT;
        assert!(
            is_near(page.text("Anchor").1, line_top + 9.3),
            "an anchored group takes no room on the line"
        );
        let found = corners(&page, (LEFT_PT + 50.0, line_top + 10.0));
        let expected = [
            upright((5.0, 5.0), (65.0, 35.0)),
            [(122.7, 2.7), (157.3, 22.7), (137.3, 57.3), (102.7, 37.3)],
        ];
        assert!(are_near(&found, &expected), "{wrap}: {found:.1?}");
    }
}

#[test]
fn a_group_in_a_cell_takes_its_room() {
    let size: Point = (100.0, 60.0);
    let drawing: String = inline(
        size,
        [0.0; 4],
        &plain_group(size, &picture((5.0, 5.0), (60.0, 30.0), "")),
    );
    let page = Page::of(&format!(
        r#"{}<w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>{}</w:tc><w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>{}</w:tc></w:tr></w:tbl>{}"#,
        paragraph("", &text("Above")),
        paragraph("", &drawing),
        paragraph("", &format!("{}{drawing}", text("Beside"))),
        paragraph("", &text("Below")),
    ));
    let (_, above) = page.text("Above");
    let (beside, baseline) = page.text("Beside");
    assert!(
        is_near(baseline, above + TEXT_DESCENT_PT + 60.0),
        "{baseline}"
    );
    let found = corners(&page, (LEFT_PT, baseline));
    let [alone, with_text] = found.as_slice() else {
        panic!("{found:.1?}");
    };
    // The text of a cell stands 5.4pt from its edge unless the table states a margin.
    let left: f64 = alone[0].0 - 5.0;
    assert!(is_near(alone[0].1, -55.0), "{alone:.1?}");
    assert!((0.0..=5.9).contains(&left), "{left}");
    assert!(is_near(with_text[0].1, -55.0), "{with_text:.1?}");
    assert!(with_text[0].0 + LEFT_PT > beside + 5.0, "{with_text:.1?}");
}
