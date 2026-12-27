//! A picture in a VML rectangle, rounded rectangle or oval is drawn like one in a
//! `v:shape` (issue #2962).

use super::image_tests::build_docx_with_custom_image_document;
use super::*;
use crate::parser::docx_math::tests::package;
use crate::parser::docx_story_parts::rewrite;
use crate::parser::docx_vml_pictures::with_shapes;

const PICTURE: &str = r#"<v:imagedata r:id="rIdImage1" o:title=""/>"#;
const SIZE: &str = "width:72pt;height:36pt";

fn document(body: &str) -> String {
    format!(
        r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
            xmlns:v="urn:schemas-microsoft-com:vml"
            xmlns:o="urn:schemas-microsoft-com:office:office"
            xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"
            xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
            xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
            xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"
            xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><w:body>{body}<w:sectPr/></w:body></w:document>"#
    )
}

fn parse_document(document_xml: &str) -> Vec<Block> {
    let data: Vec<u8> = build_docx_with_custom_image_document(document_xml);
    let (document, _warnings) = DocxParser.parse(&data, &ConvertOptions::default()).unwrap();
    match &document.pages[..] {
        [Page::Flow(page)] => page.content.clone(),
        _ => panic!("expected one flow page"),
    }
}

fn parse_body(body: &str) -> Vec<Block> {
    parse_document(&document(body))
}

fn paragraph(content: &str) -> String {
    format!("<w:p>{content}</w:p>")
}

fn text(text: &str) -> String {
    format!("<w:r><w:t>{text}</w:t></w:r>")
}

/// A `w:pict` with the VML element `name`, whose style is `style` and whose content is
/// `content`.
fn vml(name: &str, style: &str, content: &str) -> String {
    format!(r#"<w:pict><v:{name} style="{style}" stroked="f">{content}</v:{name}></w:pict>"#)
}

fn run(content: &str) -> String {
    format!("<w:r>{content}</w:r>")
}

fn text_box(content: &str) -> String {
    format!("<v:textbox><w:txbxContent>{content}</w:txbxContent></v:textbox>")
}

/// A DrawingML text box that holds `content`, with `fallback` in its `mc:Fallback`.
fn drawing_text_box(content: &str, fallback: &str) -> String {
    format!(
        r#"<w:r><mc:AlternateContent><mc:Choice Requires="wps"><w:drawing>
<wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="1828800" cy="914400"/><wp:docPr id="1" name="Box"/>
<a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">
<wps:wsp><wps:txbx><w:txbxContent>{content}</w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp>
</a:graphicData></a:graphic></wp:inline></w:drawing></mc:Choice>
<mc:Fallback>{fallback}</mc:Fallback></mc:AlternateContent></w:r>"#
    )
}

/// The size of every picture in `blocks`, in points, and every text, in order.
#[derive(Debug, Default, PartialEq)]
struct Content {
    pictures: Vec<(f64, f64)>,
    texts: Vec<String>,
}

fn content(blocks: &[Block]) -> Content {
    fn size(image: &ImageData) -> (f64, f64) {
        (image.width.unwrap(), image.height.unwrap())
    }
    fn collect(blocks: &[Block], content: &mut Content) {
        for block in blocks {
            match block {
                Block::Image(image) => content.pictures.push(size(image)),
                Block::InlineImages(images) => {
                    content.pictures.extend(images.iter().map(size));
                }
                Block::Table(table) => {
                    for cell in table.rows.iter().flat_map(|row| &row.cells) {
                        collect(&cell.content, content);
                    }
                }
                Block::FloatingTextBox(text_box) => collect(&text_box.content, content),
                Block::Paragraph(paragraph) => {
                    let text: String = paragraph.runs.iter().map(|run| &*run.text).collect();
                    if !text.is_empty() {
                        content.texts.push(text);
                    }
                    for inline_box in paragraph
                        .runs
                        .iter()
                        .filter_map(|run| run.inline_box.as_ref())
                    {
                        collect(&inline_box.content, content);
                    }
                }
                other => panic!("unexpected block {other:?}"),
            }
        }
    }
    let mut result = Content::default();
    collect(blocks, &mut result);
    result
}

fn expected(pictures: usize, texts: &[&str]) -> Content {
    Content {
        pictures: vec![(72.0, 36.0); pictures],
        texts: texts.iter().map(|text| text.to_string()).collect(),
    }
}

/// Four of the five pictures are in a `v:rect`, the third is in a `v:shape`.
#[test]
fn the_pictures_of_the_letter_are_drawn_at_their_sizes() {
    let letter: &[u8] =
        include_bytes!("../../../../tests/fixtures/docx/issue-2962-vml-rect-picture.docx");
    let (document, _warnings) = DocxParser
        .parse(letter, &ConvertOptions::default())
        .unwrap();
    assert_eq!(
        content(all_blocks(&document)).pictures,
        [
            (270.0, 90.0),
            (180.0, 60.0),
            (180.0, 60.0),
            (135.0, 45.0),
            (135.0, 45.0)
        ]
    );
}

/// The equation of an embedded object stands between its words (issue #2503).
#[test]
fn the_picture_of_an_object_stands_on_the_line_of_its_text() {
    /// The texts of the paragraph, with a picture as "#" and its mark as "|", and the
    /// pictures below them.
    fn line(blocks: &[Block]) -> (String, usize) {
        let line: String = blocks
            .iter()
            .filter_map(|block| match block {
                Block::Paragraph(paragraph) => Some(&paragraph.runs),
                _ => None,
            })
            .flatten()
            .map(|run| match &run.inline_box {
                Some(inline_box) if inline_box.is_paragraph_mark() => "|",
                Some(inline_box) => {
                    assert_eq!((inline_box.width, inline_box.height), (72.0, 36.0));
                    "#"
                }
                None => &*run.text,
            })
            .collect();
        let pictures: usize = blocks
            .iter()
            .filter(|block| matches!(block, Block::Image(_)))
            .count();
        (line, pictures)
    }
    let object =
        |name: &str, style: &str| run(&vml(name, style, PICTURE).replace("w:pict>", "w:object>"));
    let around = |content: &str| {
        parse_body(&paragraph(&format!(
            "{}{content}{}",
            text("Before"),
            text("after.")
        )))
    };
    for name in ["shape", "rect"] {
        assert_eq!(
            line(&around(&object(name, SIZE))),
            ("Before#after.".to_string(), 0),
            "{name}"
        );
    }
    assert_eq!(
        line(&around(&run(&vml("shape", SIZE, PICTURE)))),
        ("Before#after.".to_string(), 0),
        "w:pict"
    );
    // One that states its place, or no size, is not on the line.
    for style in [
        "position:absolute;margin-left:9pt;margin-top:0;width:72pt;height:36pt",
        "width:72pt",
    ] {
        assert_eq!(
            line(&around(&object("shape", style))),
            ("Beforeafter.".to_string(), 1),
            "{style}"
        );
    }
    assert_eq!(
        line(&parse_body(&paragraph(&object("shape", SIZE)))),
        ("#|".to_string(), 0),
        "alone in its paragraph"
    );
}

/// The name of a place and the body with a picture there.
type Place = (&'static str, fn(&str) -> String);

/// Some places of the body that a run with a picture can stand in.
#[test]
fn a_framed_picture_is_drawn_like_one_in_a_shape() {
    let places: [Place; 5] = [
        ("pict", |picture| paragraph(&run(picture))),
        ("object", |picture| {
            paragraph(&run(&picture.replace("w:pict>", "w:object>")))
        }),
        ("table cell", |picture| {
            format!(
                r#"<w:tbl><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc>{}</w:tc></w:tr></w:tbl>"#,
                paragraph(&run(picture))
            )
        }),
        ("text box", |picture| {
            paragraph(&drawing_text_box(&paragraph(&run(picture)), ""))
        }),
        ("insertion", |picture| {
            paragraph(&format!(r#"<w:ins w:id="1">{}</w:ins>"#, run(picture)))
        }),
    ];
    let styles: [&str; 3] = [
        SIZE,
        // Issue #2259: both are drawn in the flow so far.
        "position:absolute;margin-left:30pt;margin-top:20pt;width:72pt;height:36pt",
        "margin-left:12pt;width:72pt;height:36pt",
    ];
    for (place, markup) in places {
        for style in styles {
            let body = |name: &str| {
                let picture: String = markup(&vml(name, style, PICTURE));
                format!("{picture}{}", paragraph(&text("Below")))
            };
            let shape: Vec<Block> = parse_body(&body("shape"));
            assert_eq!(content(&shape), expected(1, &["Below"]), "{place}, {style}");
            for name in ["rect", "roundrect", "oval"] {
                assert_eq!(
                    format!("{:?}", parse_body(&body(name))),
                    format!("{shape:?}"),
                    "v:{name}, {place}, {style}"
                );
            }
        }
    }
}

/// XML that means the same as a `v:rect` with a picture in it.
#[test]
fn a_framed_picture_is_found_in_any_spelling() {
    let plain: String = document(&paragraph(&run(&vml("rect", SIZE, PICTURE))));
    let spellings: [(&str, String); 4] = [
        ("byte order mark", format!("\u{FEFF}{plain}")),
        (
            "end tag",
            plain.replace(r#"o:title=""/>"#, r#"o:title=""></v:imagedata>"#),
        ),
        (
            "another prefix",
            plain
                .replace("v:", "vml:")
                .replace("xmlns:v=", "xmlns:vml="),
        ),
        (
            "default namespace",
            plain
                .replace("<v:rect", r#"<rect xmlns="urn:schemas-microsoft-com:vml""#)
                .replace("</v:rect", "</rect")
                .replace("<v:imagedata", "<imagedata"),
        ),
    ];
    for (spelling, xml) in spellings {
        assert_ne!(xml, plain, "{spelling}");
        assert_eq!(
            content(&parse_document(&xml)),
            expected(1, &[]),
            "{spelling}"
        );
    }
}

/// The text box of a rectangle keeps its text, and a rectangle without a picture draws
/// nothing, whether or not one beside it has a picture.
#[test]
fn a_framed_picture_leaves_the_rest_as_it_is() {
    let box_text: String = text_box(&paragraph(&text("Boxed")));
    let with_text = |picture: &str| {
        let rect: String = vml("rect", SIZE, &format!("{picture}{box_text}"));
        parse_body(&format!(
            "{}{}",
            paragraph(&run(&rect)),
            paragraph(&text("Below"))
        ))
    };
    assert_eq!(content(&with_text("")), expected(0, &["Boxed", "Below"]));
    assert_eq!(
        content(&with_text(PICTURE)),
        expected(1, &["Boxed", "Below"])
    );

    let empty = r#"<w:pict><v:rect style="width:9pt;height:9pt"/></w:pict>"#;
    let filled: String = vml("rect", "width:9pt;height:9pt", "<v:fill/>");
    let body: String = [empty, &filled, &vml("rect", SIZE, PICTURE), empty, &filled]
        .map(run)
        .concat();
    assert_eq!(content(&parse_body(&paragraph(&body))), expected(1, &[]));
}

/// The picture of a frame can follow a text box with a frame of its own. Word could not
/// export the probes with a picture and a text box in one `v:rect`, so this only checks
/// that nothing is lost or mixed up.
#[test]
fn a_frame_in_the_text_box_of_a_frame_keeps_its_own_picture() {
    let inner: String = vml("oval", "width:20pt;height:10pt", PICTURE);
    let outer: String = format!(
        "{}{PICTURE}",
        text_box(&paragraph(&format!("{}{}", text("Boxed"), run(&inner))))
    );
    let blocks = parse_body(&format!(
        "{}{}",
        paragraph(&run(&vml("rect", SIZE, &outer))),
        paragraph(&text("Below"))
    ));
    let content: Content = content(&blocks);
    assert_eq!(content.pictures, [(72.0, 36.0), (20.0, 10.0)]);
    assert_eq!(content.texts, ["Boxed", "Below"]);
}

/// `mc:Fallback` holds the picture again. docx-rs passes over it in a run only.
#[test]
fn the_fallback_of_a_picture_is_not_drawn() {
    let picture: String = vml("rect", SIZE, PICTURE);
    let alternate = |choice: &str, fallback: &str| {
        format!(
            r#"<mc:AlternateContent><mc:Choice Requires="v">{choice}</mc:Choice><mc:Fallback>{fallback}</mc:Fallback></mc:AlternateContent>"#
        )
    };
    for content_xml in [
        run(&alternate(&picture, &picture)),
        alternate(&run(&picture), &run(&picture)),
    ] {
        assert_eq!(
            content(&parse_body(&paragraph(&content_xml))),
            expected(1, &[]),
            "{content_xml}"
        );
    }
}

/// Word draws the picture in place of the line that `o:hr` stands for.
#[test]
fn the_picture_of_a_horizontal_rule_replaces_the_rule() {
    let rule = |content: &str| {
        paragraph(&run(&format!(
            r#"<w:pict><v:rect style="{SIZE}" o:hrpct="0" o:hr="t">{content}</v:rect></w:pict>"#
        )))
    };
    let blocks: Vec<Block> = parse_body(&format!("{}{}", rule(PICTURE), rule("")));
    assert_eq!(content(&blocks), expected(1, &[]));
    let rules: Vec<bool> = blocks
        .iter()
        .filter_map(|block| match block {
            Block::Paragraph(paragraph) => Some(paragraph.style.horizontal_rule.is_some()),
            _ => None,
        })
        .collect();
    assert_eq!(rules, [false, true], "{blocks:?}");
}

/// The size of an element in a `v:group` is not in points.
#[test]
fn a_frame_in_a_group_is_not_drawn_with_the_units_of_the_group() {
    let group: String = vml(
        "group",
        SIZE,
        &format!(r#"<v:rect style="width:4800;height:2400">{PICTURE}</v:rect>"#),
    );
    assert_eq!(
        content(&parse_body(&paragraph(&run(&group)))),
        expected(0, &[])
    );
}

/// The text boxes of the raw XML are matched with the shapes of docx-rs by their order.
#[test]
fn the_text_of_a_text_box_stays_in_place_beside_a_picture() {
    let boxed = |name: &str| run(&vml("shape", SIZE, &text_box(&paragraph(&text(name)))));
    let picture: String = run(&vml("rect", SIZE, PICTURE));
    let object: String = picture.replace("w:pict>", "w:object>");
    let beside = |first: &str| {
        format!(
            "{}{}{}{}",
            paragraph(first),
            paragraph(&text("Between")),
            paragraph(&boxed("Boxed")),
            paragraph(&text("Below"))
        )
    };
    let copy: String = vml("shape", SIZE, &text_box(&paragraph(&text("Copy"))));
    let cases: [(&str, String, usize); 6] = [
        ("pict", picture.clone(), 1),
        ("object", object.clone(), 1),
        (
            "object with a shape",
            object.replace("v:rect", "v:shape"),
            1,
        ),
        (
            "shape without content",
            r#"<w:r><w:pict><v:shape style="width:9pt;height:9pt"/></w:pict></w:r>"#.to_string(),
            0,
        ),
        (
            "copy of a text box in the fallback",
            format!("{}{object}", drawing_text_box("<w:p/>", &copy)),
            1,
        ),
        (
            "deleted text box",
            format!(r#"<w:del w:id="1">{}</w:del>{object}"#, boxed("Deleted")),
            1,
        ),
    ];
    for (case, first, pictures) in cases {
        assert_eq!(
            content(&parse_body(&beside(&first))),
            expected(pictures, &["Between", "Boxed", "Below"]),
            "{case}"
        );
    }
    // docx-rs discards a fallback in a run only, so the shape of this one is drawn.
    let between_runs: String = format!(
        r#"<mc:AlternateContent xmlns:new="urn:new"><mc:Choice Requires="new"/><mc:Fallback>{}</mc:Fallback></mc:AlternateContent>"#,
        boxed("Older")
    );
    assert_eq!(
        content(&parse_body(&beside(&between_runs))),
        expected(0, &["Older", "Between", "Boxed", "Below"])
    );
}

/// docx-rs ends a `v:shape` at the first end tag of any other, so the text box of one
/// gets no further `v:shape`.
#[test]
fn a_frame_in_the_text_box_of_a_shape_does_not_end_the_shape() {
    let inner: String = run(&vml("rect", "width:20pt;height:10pt", PICTURE));
    let shape: String = vml(
        "shape",
        SIZE,
        &text_box(&format!(
            "{}{}",
            paragraph(&format!("{}{inner}{}", text("One "), text("line"))),
            paragraph(&text("Two"))
        )),
    );
    let blocks = parse_body(&format!(
        "{}{}",
        paragraph(&run(&shape)),
        paragraph(&text("Below"))
    ));
    assert_eq!(content(&blocks).texts, ["One line", "Two", "Below"]);
}

/// Not every part draws the pictures of a `v:shape` yet, but all are read the same way.
#[test]
fn every_story_part_gets_the_shapes() {
    let picture: String = format!(
        r#"<w:p><w:r><w:pict xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office"><v:rect style="{SIZE}">{PICTURE}</v:rect></w:pict></w:r></w:p>"#
    );
    let parts: [(&str, &str, &str); 4] = [
        ("header1", "header", "w:hdr"),
        ("footer1", "footer", "w:ftr"),
        ("footnotes", "footnotes", "w:footnotes"),
        ("endnotes", "endnotes", "w:endnotes"),
    ];
    let data: Vec<u8> = package(
        &picture,
        &parts.map(|(name, kind, root)| (name, kind, root, picture.as_str())),
    );
    let (rewritten, _equations) = rewrite(&data).unwrap();
    let mut archive = crate::parser::open_zip(&rewritten).unwrap();
    for name in ["document"].into_iter().chain(parts.map(|(name, ..)| name)) {
        let mut xml = String::new();
        let mut part = archive.by_name(&format!("word/{name}.xml")).unwrap();
        std::io::Read::read_to_string(&mut part, &mut xml).unwrap();
        let shape: String = format!(r#"<v:shape style="{SIZE}">{PICTURE}</v:shape><v:rect"#);
        assert!(xml.contains(&shape), "{name}: {xml}");
    }
}

#[test]
fn a_part_without_a_framed_picture_is_not_rewritten() {
    for body in [
        paragraph(&text("Text")),
        paragraph(&run(&vml("shape", SIZE, PICTURE))),
        paragraph(&run(&vml("rect", SIZE, ""))),
        "<w:p><v:rect><v:imagedata/></w:p>".to_string(),
    ] {
        assert_eq!(with_shapes(&document(&body)), None, "{body}");
    }
}
