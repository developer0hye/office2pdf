//! The descriptions of pictures, drawings and equations reach a tagged PDF, and a picture
//! without one does not stop the export (issue #3017).
#![cfg(not(target_arch = "wasm32"))] // needs the system fonts
use std::io::{Cursor, Write};

use super::*;
use crate::config::PdfStandard;
use crate::error::ConvertWarning;

const RELATIONSHIPS: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

/// The drawing extension of a picture that its author marked as decorative.
const DECORATIVE: &str = r#"<a:extLst><a:ext uri="{C183D7F6-B498-43B3-948B-1728B52AA6E4}"><adec:decorative xmlns:adec="http://schemas.microsoft.com/office/drawing/2017/decorative" val="1"/></a:ext></a:extLst>"#;

const CHART: &str = r#"<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><c:chart><c:plotArea><c:barChart><c:barDir val="col"/><c:grouping val="clustered"/><c:ser><c:idx val="0"/><c:cat><c:strRef><c:strCache><c:pt idx="0"><c:v>Q1</c:v></c:pt></c:strCache></c:strRef></c:cat><c:val><c:numRef><c:numCache><c:pt idx="0"><c:v>100</c:v></c:pt></c:numCache></c:numRef></c:val></c:ser></c:barChart></c:plotArea></c:chart></c:chartSpace>"#;

/// A picture of one pixel.
fn pixel(color: [u8; 3]) -> Vec<u8> {
    let mut data = Cursor::new(Vec::new());
    image::RgbImage::from_pixel(1, 1, image::Rgb(color))
        .write_to(&mut data, image::ImageFormat::Png)
        .unwrap();
    data.into_inner()
}

fn relationships(entries: &[(&str, &str, &str)]) -> String {
    let entries: String = entries
        .iter()
        .map(|(id, kind, target)| {
            format!(r#"<Relationship Id="{id}" Type="{RELATIONSHIPS}/{kind}" Target="{target}"/>"#)
        })
        .collect();
    format!(
        r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">{entries}</Relationships>"#
    )
}

/// A package with `parts` and a red and a blue picture in the folder `media`.
fn package(main: (&str, &str), media: &str, parts: &[(&str, String)]) -> Vec<u8> {
    let (main_path, main_type) = main;
    let mut zip = zip::ZipWriter::new(Cursor::new(Vec::new()));
    let mut put = |path: &str, data: &[u8]| {
        zip.start_file(path, zip::write::SimpleFileOptions::default())
            .unwrap();
        zip.write_all(data).unwrap();
    };
    let types: String = format!(
        r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/><Override PartName="/{main_path}" ContentType="application/vnd.openxmlformats-officedocument.{main_type}.main+xml"/></Types>"#
    );
    put("[Content_Types].xml", types.as_bytes());
    put(
        "_rels/.rels",
        relationships(&[("rId1", "officeDocument", main_path)]).as_bytes(),
    );
    put(&format!("{media}/red.png"), &pixel([255, 0, 0]));
    put(&format!("{media}/blue.png"), &pixel([0, 0, 255]));
    for (path, xml) in parts {
        put(path, xml.as_bytes());
    }
    zip.finish().unwrap().into_inner()
}

fn accessible() -> ConvertOptions {
    ConvertOptions {
        pdf_ua: true,
        fallback_title: Some("Descriptions".to_string()),
        ..Default::default()
    }
}

/// The descriptions in the structure tree of `pdf`, in the order of the file.
fn descriptions(pdf: &[u8]) -> Vec<String> {
    let mut found: Vec<String> = Vec::new();
    for start in memory_positions(pdf, b"/Alt") {
        let value: &[u8] = &pdf[start + 4..];
        match value[0] {
            b'(' => {
                let mut text = String::new();
                let mut depth: i32 = 0;
                let mut bytes = value[1..].iter().map(|&byte| char::from(byte));
                while let Some(character) = bytes.next() {
                    match character {
                        '\\' => text.extend(bytes.next()),
                        ')' if depth == 0 => break,
                        _ => {
                            depth += i32::from(character == '(') - i32::from(character == ')');
                            text.push(character);
                        }
                    }
                }
                found.push(text);
            }
            b'<' => {
                let digits: Vec<u8> = value[1..]
                    .iter()
                    .copied()
                    .take_while(|byte| *byte != b'>')
                    .collect();
                let units: Vec<u16> = digits
                    .chunks(4)
                    .map(|unit| {
                        u16::from_str_radix(std::str::from_utf8(unit).unwrap(), 16).unwrap()
                    })
                    .collect();
                found.push(String::from_utf16(&units[1..]).unwrap());
            }
            _ => {}
        }
    }
    found
}

fn memory_positions(data: &[u8], needle: &[u8]) -> Vec<usize> {
    data.windows(needle.len())
        .enumerate()
        .filter(|(_, window)| *window == needle)
        .map(|(index, _)| index)
        .collect()
}

/// The descriptions in the PDF, sorted, and the warnings about pictures without one.
fn convert_described(
    data: &[u8],
    format: Format,
    options: &ConvertOptions,
) -> (Vec<String>, Vec<String>) {
    let result = convert_bytes(data, format, options).unwrap();
    let mut described: Vec<String> = descriptions(&result.pdf);
    described.sort();
    let warnings: Vec<String> = result
        .warnings
        .iter()
        .filter(|warning| matches!(warning, ConvertWarning::PartialElement { .. }))
        .map(ToString::to_string)
        .collect();
    (described, warnings)
}

/// The markup of `data`, and the place of every text on its first page.
fn layout(
    data: &[u8],
    parser: &dyn parser::Parser,
    options: &ConvertOptions,
) -> (String, Vec<(String, f64, f64)>) {
    let (document, _) = parser.parse(data, options).unwrap();
    let output = render::typst_gen::generate_typst_with_options(&document, options).unwrap();
    let texts =
        render::pdf::compiled_text_runs_with_images(&output.source, &output.images, 0).unwrap();
    let texts = texts
        .into_iter()
        .map(|run| (run.text, run.left_pt, run.baseline_pt))
        .collect();
    (output.source, texts)
}

/// Check that descriptions move nothing, and that they are not in the markup of an output
/// without tags.
fn assert_same_layout(data: &[u8], parser: &dyn parser::Parser, described: usize) {
    let (plain_source, plain) = layout(data, parser, &ConvertOptions::default());
    let (tagged_source, tagged) = layout(data, parser, &accessible());
    assert!(!plain.is_empty());
    assert_eq!(plain, tagged);
    assert_eq!(tagged_source.matches("#described(\"").count(), described);
    for sign in ["alt:", "described", "artifact"] {
        assert!(!plain_source.contains(sign), "{sign}: {plain_source}");
    }
}

fn sorted(texts: &[&str]) -> Vec<String> {
    let mut texts: Vec<String> = texts.iter().map(|text| text.to_string()).collect();
    texts.sort();
    texts
}

/// The attributes and the extensions of the properties of a drawing.
#[derive(Clone, Copy, Default)]
struct Properties {
    attributes: &'static str,
    extensions: &'static str,
}

fn stated(attributes: &'static str) -> Properties {
    Properties {
        attributes,
        extensions: "",
    }
}

fn decorative(attributes: &'static str) -> Properties {
    Properties {
        attributes,
        extensions: DECORATIVE,
    }
}

mod word {
    use super::*;

    const NAMESPACES: &str = r#"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" xmlns:wpg="http://schemas.microsoft.com/office/word/2010/wordprocessingGroup" xmlns:v="urn:schemas-microsoft-com:vml" xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships""#;

    fn document(body: &str, header: &str) -> Vec<u8> {
        let page: &str = r#"<w:sectPr><w:headerReference w:type="default" r:id="rIdHeader"/><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="708" w:footer="708" w:gutter="0"/></w:sectPr>"#;
        let picture_relationships = [
            ("rIdRed", "image", "media/red.png"),
            ("rIdBlue", "image", "media/blue.png"),
        ];
        let mut document_relationships = picture_relationships.to_vec();
        document_relationships.extend([
            ("rIdHeader", "header", "header1.xml"),
            ("rIdChart", "chart", "charts/chart1.xml"),
            ("rIdChart2", "chart", "charts/chart2.xml"),
            ("rIdData", "diagramData", "diagrams/data1.xml"),
            ("rIdDrawing", "diagramDrawing", "diagrams/drawing1.xml"),
            ("rIdNotes", "footnotes", "footnotes.xml"),
        ]);
        package(
            ("word/document.xml", "wordprocessingml.document"),
            "word/media",
            &[
                (
                    "word/document.xml",
                    format!("<w:document {NAMESPACES}><w:body>{body}{page}</w:body></w:document>"),
                ),
                (
                    "word/header1.xml",
                    format!("<w:hdr {NAMESPACES}><w:p>{header}</w:p></w:hdr>"),
                ),
                (
                    "word/_rels/document.xml.rels",
                    relationships(&document_relationships),
                ),
                (
                    "word/_rels/header1.xml.rels",
                    relationships(&picture_relationships),
                ),
                ("word/charts/chart1.xml", CHART.to_string()),
                ("word/charts/chart2.xml", CHART.to_string()),
                ("word/diagrams/data1.xml", DIAGRAM_DATA.to_string()),
                ("word/diagrams/drawing1.xml", DIAGRAM_DRAWING.to_string()),
                (
                    "word/footnotes.xml",
                    format!(
                        r#"<w:footnotes {NAMESPACES}><w:footnote w:id="2">{}</w:footnote></w:footnotes>"#,
                        paragraph(&inline(
                            stated(r#"name="P6" descr="In a note""#),
                            &picture("rIdRed")
                        ))
                    ),
                ),
                (
                    "word/_rels/footnotes.xml.rels",
                    relationships(&picture_relationships),
                ),
            ],
        )
    }

    fn paragraph(content: &str) -> String {
        format!("<w:p>{content}</w:p>")
    }

    /// The properties of a drawing, whose name says that it is the one of the document.
    fn doc_pr(properties: Properties) -> String {
        format!(
            r#"<wp:docPr id="1" {}>{}</wp:docPr>"#,
            properties.attributes, properties.extensions
        )
    }

    fn inline(properties: Properties, graphic: &str) -> String {
        format!(
            r#"<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="635000" cy="635000"/>{}<a:graphic>{graphic}</a:graphic></wp:inline></w:drawing></w:r>"#,
            doc_pr(properties)
        )
    }

    fn anchored(properties: Properties, graphic: &str) -> String {
        format!(
            r#"<w:r><w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="1" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="column"><wp:posOffset>2540000</wp:posOffset></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>12700</wp:posOffset></wp:positionV><wp:extent cx="635000" cy="635000"/><wp:wrapNone/>{}<a:graphic>{graphic}</a:graphic></wp:anchor></w:drawing></w:r>"#,
            doc_pr(properties)
        )
    }

    /// The picture's own properties hold the file it came from, which Word does not show.
    fn picture(relationship: &str) -> String {
        format!(
            r#"<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="0" name="red.png" descr="C:\red.png"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="{relationship}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="635000" cy="635000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData>"#
        )
    }

    const CHART_GRAPHIC: &str = r#"<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart r:id="rIdChart"/></a:graphicData>"#;
    const DIAGRAM_GRAPHIC: &str = r#"<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/diagram"><dgm:relIds xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram" r:dm="rIdData"/></a:graphicData>"#;
    const DIAGRAM_DATA: &str = r#"<dgm:dataModel xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram"><dgm:extLst><a:ext xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" uri="{C62137D5-CB1D-491B-B009-E17868A290BF}"><dsp:dataModelExt xmlns:dsp="http://schemas.microsoft.com/office/drawing/2008/diagram" relId="rIdDrawing"/></a:ext></dgm:extLst></dgm:dataModel>"#;
    /// The shapes that Word stores of a diagram: one with a text.
    const DIAGRAM_DRAWING: &str = r#"<dsp:drawing xmlns:dsp="http://schemas.microsoft.com/office/drawing/2008/diagram" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><dsp:spTree><dsp:sp><dsp:nvSpPr><dsp:cNvPr id="0" name=""/><dsp:cNvSpPr/></dsp:nvSpPr><dsp:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="635000" cy="635000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></dsp:spPr><dsp:txBody><a:bodyPr/><a:p><a:r><a:rPr sz="1000"/><a:t>Step</a:t></a:r></a:p></dsp:txBody></dsp:sp></dsp:spTree></dsp:drawing>"#;
    const SHAPE: &str = r#"<wps:wsp><wps:cNvSpPr/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="635000" cy="635000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></wps:spPr><wps:bodyPr/></wps:wsp>"#;

    fn shape() -> String {
        format!(
            r#"<a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">{SHAPE}</a:graphicData>"#
        )
    }

    fn group(children: &str) -> String {
        format!(
            r#"<a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingGroup"><wpg:wgp><wpg:cNvGrpSpPr/><wpg:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="635000" cy="635000"/><a:chOff x="0" y="0"/><a:chExt cx="635000" cy="635000"/></a:xfrm></wpg:grpSpPr>{children}</wpg:wgp></a:graphicData>"#
        )
    }

    /// A picture of a group, whose own properties are the only place for its description.
    fn grouped_picture(attributes: &str) -> String {
        picture("rIdRed")
            .replace(r#"name="red.png" descr="C:\red.png""#, attributes)
            .replace("</a:graphicData>", "")
            .split_once("<pic:pic>")
            .map(|(_, picture)| format!("<pic:pic>{picture}"))
            .unwrap()
    }

    fn equation(omml: &str) -> String {
        format!("<m:oMath>{omml}</m:oMath>")
    }

    #[test]
    fn what_a_document_says_of_its_drawings_reaches_the_pdf() {
        let table: String = format!(
            r#"<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>{}{}</w:tc></w:tr></w:tbl>"#,
            paragraph(&inline(
                stated(r#"name="P3" descr="In a cell""#),
                &picture("rIdRed")
            )),
            paragraph(&anchored(
                stated(r#"name="P4" descr="Over a cell""#),
                &picture("rIdRed")
            )),
        );
        let vml: &str = r##"<w:r><w:pict><v:shape id="_x0000_i1025" style="width:50pt;height:50pt" alt="Old picture"><v:imagedata r:id="rIdRed"/></v:shape></w:pict></w:r>"##;
        let body: String = [
            paragraph(&inline(
                stated(r#"name="P1" descr="A &quot;red&quot; square""#),
                &picture("rIdRed"),
            )),
            paragraph(
                &("<w:r><w:t>Text </w:t></w:r>".to_string()
                    + &inline(stated(r#"name="P1" descr="In a line""#), &picture("rIdRed"))),
            ),
            paragraph(&anchored(
                stated(r#"name="P2" descr="Beside the text""#),
                &picture("rIdRed"),
            )),
            table,
            paragraph(&inline(
                stated(r#"name="Chart 1" descr="Sales rise""#),
                CHART_GRAPHIC,
            )),
            paragraph(&anchored(
                stated(r#"name="Chart 2" descr="Sales fall""#),
                &CHART_GRAPHIC.replace("rIdChart", "rIdChart2"),
            )),
            paragraph(&anchored(
                stated(r#"name="Shape 1" descr="A red area""#),
                &shape(),
            )),
            paragraph(&anchored(
                stated(r#"name="Group 1" descr="Two areas""#),
                &group(&SHAPE.repeat(2)),
            )),
            paragraph(&inline(
                stated(r#"name="Diagram 1" descr="One step""#),
                DIAGRAM_GRAPHIC,
            )),
            paragraph(&anchored(
                stated(r#"name="Diagram 2" descr="Another step""#),
                DIAGRAM_GRAPHIC,
            )),
            // One text for the parts that say nothing themselves.
            paragraph(&inline(
                stated(r#"name="Group 2" descr="Three squares""#),
                &group(
                    &[
                        grouped_picture(r#"name="A" descr="The first square""#),
                        grouped_picture(r#"name="B""#),
                        grouped_picture(r#"name="C""#),
                    ]
                    .concat(),
                ),
            )),
            // Word 2007 showed a title beside the description, and some files have only that.
            paragraph(&inline(
                stated(r#"name="P5" title="Only a title""#),
                &picture("rIdRed"),
            )),
            paragraph(vml),
            paragraph(r#"<w:r><w:t>Text</w:t></w:r><w:r><w:footnoteReference w:id="2"/></w:r>"#),
        ]
        .concat();
        let (described, warnings) =
            convert_described(&document(&body, ""), Format::Docx, &accessible());
        assert_eq!(
            described,
            sorted(&[
                "A \"red\" square",
                "In a line",
                "Beside the text",
                "In a cell",
                "Over a cell",
                "Sales rise",
                "Sales fall",
                "In a note",
                "A red area",
                "Two areas",
                "One step",
                "Another step",
                "The first square",
                "Three squares",
                "Only a title",
                "Old picture",
            ])
        );
        assert_eq!(warnings, Vec::<String>::new());
    }

    #[test]
    fn descriptions_move_nothing_in_a_document() {
        let text = |text: &str| paragraph(&format!("<w:r><w:t>{text}</w:t></w:r>"));
        let letter: &str = "<m:r><m:t>x</m:t></m:r>";
        let body: String = [
            text("Above"),
            paragraph(&inline(
                stated(r#"name="Chart 1" descr="Sales rise""#),
                CHART_GRAPHIC,
            )),
            text("Between"),
            paragraph(&inline(
                stated(r#"name="Diagram 1" descr="One step""#),
                DIAGRAM_GRAPHIC,
            )),
            paragraph(&anchored(
                stated(r#"name="Diagram 2" descr="Another step""#),
                DIAGRAM_GRAPHIC,
            )),
            paragraph(&anchored(
                stated(r#"name="Shape 1" descr="A red area""#),
                &shape(),
            )),
            paragraph(&inline(decorative(r#"name="P1""#), &picture("rIdRed"))),
            paragraph(&("<w:r><w:t>Text </w:t></w:r>".to_string() + &equation(letter))),
            paragraph(&format!("<m:oMathPara>{}</m:oMathPara>", equation(letter))),
            text("Below"),
        ]
        .concat();
        assert_same_layout(&document(&body, ""), &parser::docx::DocxParser, 4);
    }

    /// The generator sets a page in another way when its markup has right-to-left letters.
    #[test]
    fn the_letters_of_a_description_do_not_count_as_text_of_the_page() {
        let body: String = paragraph(&inline(
            stated(
                "name=\"P1\" descr=\"\u{5e9}\u{5dc}\u{5d5}\u{5dd} &quot;\\&quot; &#10;\u{1f600}\"",
            ),
            &picture("rIdRed"),
        ));
        let data: Vec<u8> = document(&body, "");
        let (source, _) = layout(&data, &parser::docx::DocxParser, &accessible());
        assert!(
            source.contains(r#"alt: "\u{5e9}\u{5dc}\u{5d5}\u{5dd} \"\\\" \u{a}\u{1f600}""#),
            "{source}"
        );
        assert_eq!(
            convert_described(&data, Format::Docx, &accessible()),
            (
                vec!["\u{5e9}\u{5dc}\u{5d5}\u{5dd} \"\\\" \n\u{1f600}".to_string()],
                vec![]
            )
        );
    }

    #[test]
    fn a_picture_without_a_description_gets_its_name_and_a_warning() {
        let body: String = [
            paragraph(&inline(stated(r#"name="Tide table""#), &picture("rIdRed"))),
            paragraph(&anchored(
                stated(r#"name="  " descr="  ""#),
                &picture("rIdBlue"),
            )),
        ]
        .concat();
        let data: Vec<u8> = document(&body, "");
        let expected = [
            "[DOCX] partial rendering of picture \"Tide table\": the document has no description of it, the PDF has its name",
            "[DOCX] partial rendering of picture: the document has no description of it, the PDF has \"Picture\"",
        ];
        // The accessible levels of PDF/A have the same rule as PDF/UA.
        let accessible_archive = ConvertOptions {
            pdf_standard: Some(PdfStandard::PdfA2a),
            ..Default::default()
        };
        for options in [accessible(), accessible_archive] {
            let (described, warnings) = convert_described(&data, Format::Docx, &options);
            assert_eq!(described, ["Picture", "Tide table"]);
            assert_eq!(warnings, expected);
        }
        // Tags alone do not require a description, so there is nothing to make up.
        let tagged = ConvertOptions {
            tagged: true,
            ..Default::default()
        };
        for options in [tagged, ConvertOptions::default()] {
            let (described, warnings) = convert_described(&data, Format::Docx, &options);
            assert_eq!(described, Vec::<String>::new());
            assert_eq!(warnings, Vec::<String>::new());
        }
    }

    #[test]
    fn a_stated_description_is_written_with_tags_only() {
        let body: String = paragraph(&inline(
            stated(r#"name="P1" descr="A red square""#),
            &picture("rIdRed"),
        ));
        let data: Vec<u8> = document(&body, "");
        for (tagged, expected) in [(true, vec!["A red square".to_string()]), (false, vec![])] {
            let options = ConvertOptions {
                tagged,
                ..Default::default()
            };
            assert_eq!(
                convert_described(&data, Format::Docx, &options),
                (expected, vec![]),
                "tagged: {tagged}"
            );
        }
    }

    #[test]
    fn a_decorative_picture_has_no_description() {
        let body: String = [
            paragraph(&inline(decorative(r#"name="P1""#), &picture("rIdRed"))),
            // Word clears the text when the mark is set, but a file can have both.
            paragraph(&anchored(
                decorative(r#"name="P2" descr="A red square""#),
                &picture("rIdRed"),
            )),
            paragraph(&inline(decorative(r#"name="Chart 1""#), CHART_GRAPHIC)),
        ]
        .concat();
        assert_eq!(
            convert_described(&document(&body, ""), Format::Docx, &accessible()),
            (vec![], vec![])
        );
        // The mark can also state that a picture is not decorative.
        let not_decorative: String =
            document_with_mark_off(&inline(decorative(r#"name="P1""#), &picture("rIdRed")));
        let (described, warnings) =
            convert_described(&document(&not_decorative, ""), Format::Docx, &accessible());
        assert_eq!(described, ["P1"]);
        assert_eq!(warnings.len(), 1);
    }

    fn document_with_mark_off(run: &str) -> String {
        paragraph(&run.replace(r#"val="1"/></a:ext>"#, r#"val="0"/></a:ext>"#))
    }

    /// A header is an artifact on every page, so nothing in it needs a description or has
    /// one read out again and again.
    #[test]
    fn a_header_describes_nothing() {
        let header: String = inline(
            stated(r#"name="Logo" descr="The logo""#),
            &picture("rIdRed"),
        ) + &inline(stated(r#"name="Second logo""#), &picture("rIdBlue"))
            + &anchored(stated(r#"name="Third logo""#), &picture("rIdBlue"))
            + &equation("<m:r><m:t>x</m:t></m:r>");
        let body: String = paragraph("<w:r><w:t>Text</w:t></w:r>");
        assert_eq!(
            convert_described(&document(&body, &header), Format::Docx, &accessible()),
            (vec![], vec![])
        );
    }

    #[test]
    fn an_equation_is_described_by_its_text() {
        let letter = |text: &str| format!("<m:r><m:t>{text}</m:t></m:r>");
        let fraction: String = format!(
            "<m:f><m:num>{}</m:num><m:den>{}</m:den></m:f>",
            letter("a+b"),
            letter("2")
        );
        let cell: String = format!(
            r#"<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>{}</w:tc></w:tr></w:tbl>"#,
            paragraph(&equation(&letter("z")))
        );
        let body: String = [
            // Beside text, alone on a line, two that share a line, and exactly spaced.
            paragraph(
                &("<w:r><w:t>Text </w:t></w:r>".to_string() + &equation(&fraction)),
            ),
            paragraph(&format!(
                "<m:oMathPara>{}</m:oMathPara>",
                equation(&letter("E=m"))
            )),
            paragraph(&(equation(&letter("x")) + &equation(&letter("=y")))),
            paragraph(
                &(r#"<w:pPr><w:spacing w:line="240" w:lineRule="exact"/></w:pPr><w:r><w:t>Text </w:t></w:r>"#
                    .to_string()
                    + &equation(&letter("&lt;w"))),
            ),
            cell,
            // An equation of nothing but an empty fraction shows two blanks.
            paragraph(&equation("<m:sSup><m:e/><m:sup/></m:sSup>")),
        ]
        .concat();
        assert_eq!(
            convert_described(&document(&body, ""), Format::Docx, &accessible()),
            (
                sorted(&["(a+b)/2", "E=m", "x =y", "<w", "z", "Equation"]),
                vec![]
            )
        );
    }
}

mod slides {
    use super::*;

    const NAMESPACES: &str = r#"xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships""#;
    const TREE: &str = r#"<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>"#;
    const FRAME: &str = r#"<a:off x="635000" y="635000"/><a:ext cx="1270000" cy="1270000"/>"#;

    /// A deck whose layout and master have pictures of their own.
    fn deck(slides: &[String], layout: &str, master: &str) -> Vec<u8> {
        let part = |root: &str, background: &str, shapes: &str, rest: &str| {
            format!(
                "<p:{root} {NAMESPACES}><p:cSld>{background}<p:spTree>{TREE}{shapes}</p:spTree></p:cSld>{rest}</p:{root}>"
            )
        };
        let pictures = [
            ("rIdRed", "image", "../media/red.png"),
            ("rIdBlue", "image", "../media/blue.png"),
        ];
        let mut slide_relationships = pictures.to_vec();
        slide_relationships.extend([
            (
                "rIdLayout",
                "slideLayout",
                "../slideLayouts/slideLayout1.xml",
            ),
            ("rIdChart", "chart", "../charts/chart1.xml"),
            ("rIdData", "diagramData", "../diagrams/data1.xml"),
        ]);
        let mut layout_relationships = pictures.to_vec();
        layout_relationships.push((
            "rIdMaster",
            "slideMaster",
            "../slideMasters/slideMaster1.xml",
        ));
        let names: Vec<(String, String, String)> = (1..=slides.len())
            .map(|number| {
                (
                    format!("rId{number}"),
                    format!("slides/slide{number}.xml"),
                    format!(r#"<p:sldId id="{}" r:id="rId{number}"/>"#, 255 + number),
                )
            })
            .collect();
        let slide_ids: String = names.iter().map(|(_, _, id)| id.as_str()).collect();
        let presentation_relationships: Vec<(&str, &str, &str)> = names
            .iter()
            .map(|(id, target, _)| (id.as_str(), "slide", target.as_str()))
            .collect();
        let picture_background: &str = r#"<p:bg><p:bgPr><a:blipFill><a:blip r:embed="rIdBlue"/><a:stretch><a:fillRect/></a:stretch></a:blipFill><a:effectLst/></p:bgPr></p:bg>"#;
        let color_map: &str = r#"<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>"#;
        let diagram: &str = r#"<dgm:dataModel xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><dgm:ptLst><dgm:pt modelId="0" type="doc"/><dgm:pt modelId="1" type="node"><dgm:t><a:bodyPr/><a:p><a:r><a:t>Step</a:t></a:r></a:p></dgm:t></dgm:pt></dgm:ptLst><dgm:cxnLst><dgm:cxn modelId="2" srcId="0" destId="1" srcOrd="0" destOrd="0"/></dgm:cxnLst></dgm:dataModel>"#;
        let mut parts: Vec<(String, String)> = vec![
            (
                "ppt/presentation.xml".to_string(),
                format!(
                    r#"<p:presentation {NAMESPACES}><p:sldSz cx="9144000" cy="6858000"/><p:sldIdLst>{slide_ids}</p:sldIdLst></p:presentation>"#
                ),
            ),
            (
                "ppt/_rels/presentation.xml.rels".to_string(),
                relationships(&presentation_relationships),
            ),
            (
                "ppt/slideLayouts/slideLayout1.xml".to_string(),
                part("sldLayout", "", layout, ""),
            ),
            (
                "ppt/slideLayouts/_rels/slideLayout1.xml.rels".to_string(),
                relationships(&layout_relationships),
            ),
            (
                "ppt/slideMasters/slideMaster1.xml".to_string(),
                part("sldMaster", picture_background, master, color_map),
            ),
            (
                "ppt/slideMasters/_rels/slideMaster1.xml.rels".to_string(),
                relationships(&pictures),
            ),
            ("ppt/charts/chart1.xml".to_string(), CHART.to_string()),
            ("ppt/diagrams/data1.xml".to_string(), diagram.to_string()),
        ];
        for (index, shapes) in slides.iter().enumerate() {
            let number: usize = index + 1;
            parts.push((
                format!("ppt/slides/slide{number}.xml"),
                part("sld", "", shapes, ""),
            ));
            parts.push((
                format!("ppt/slides/_rels/slide{number}.xml.rels"),
                relationships(&slide_relationships),
            ));
        }
        let parts: Vec<(&str, String)> = parts
            .iter()
            .map(|(path, xml)| (path.as_str(), xml.clone()))
            .collect();
        package(
            ("ppt/presentation.xml", "presentationml.presentation"),
            "ppt/media",
            &parts,
        )
    }

    fn c_nv_pr(properties: Properties) -> String {
        format!(
            r#"<p:cNvPr id="2" {}>{}</p:cNvPr>"#,
            properties.attributes, properties.extensions
        )
    }

    fn picture(properties: Properties) -> String {
        format!(
            r#"<p:pic><p:nvPicPr>{}<p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="rIdRed"/><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr><a:xfrm>{FRAME}</a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>"#,
            c_nv_pr(properties)
        )
    }

    fn graphic_frame(properties: Properties, graphic: &str) -> String {
        format!(
            r#"<p:graphicFrame><p:nvGraphicFramePr>{}<p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm>{FRAME}</p:xfrm><a:graphic>{graphic}</a:graphic></p:graphicFrame>"#,
            c_nv_pr(properties)
        )
    }

    fn line(properties: Properties) -> String {
        format!(
            r#"<p:cxnSp><p:nvCxnSpPr>{}<p:cNvCxnSpPr/><p:nvPr/></p:nvCxnSpPr><p:spPr><a:xfrm>{FRAME}</a:xfrm><a:prstGeom prst="line"><a:avLst/></a:prstGeom><a:ln w="12700"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:ln></p:spPr></p:cxnSp>"#,
            c_nv_pr(properties)
        )
    }

    fn text_box(properties: Properties, text: &str) -> String {
        format!(
            r#"<p:sp><p:nvSpPr>{}<p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm>{FRAME}</a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"/><a:t>{text}</a:t></a:r></a:p></p:txBody></p:sp>"#,
            c_nv_pr(properties)
        )
    }

    /// A shape that a picture fills.
    fn picture_shape(properties: Properties, text: &str) -> String {
        let fill: &str = r#"<a:blipFill><a:blip r:embed="rIdRed"/><a:stretch><a:fillRect/></a:stretch></a:blipFill>"#;
        let geometry: &str = r#"<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>"#;
        text_box(properties, text).replace(geometry, &format!("{geometry}{fill}"))
    }

    fn group(properties: Properties, shapes: &str) -> String {
        format!(
            r#"<p:grpSp><p:nvGrpSpPr>{}<p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm>{FRAME}<a:chOff x="635000" y="635000"/><a:chExt cx="1270000" cy="1270000"/></a:xfrm></p:grpSpPr>{shapes}</p:grpSp>"#,
            c_nv_pr(properties)
        )
    }

    /// The preview picture of an embedded object, whose own properties are blank.
    fn embedded_object() -> String {
        format!(
            r#"<a:graphicData uri="http://schemas.openxmlformats.org/presentationml/2006/ole"><p:oleObj name="Worksheet" r:id="rId7" imgW="2540000" imgH="1016000" progId="Excel.Sheet.12"><p:embed/>{}</p:oleObj></a:graphicData>"#,
            picture(stated(r#"name="""#))
        )
    }

    const CHART_GRAPHIC: &str = r#"<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart r:id="rIdChart"/></a:graphicData>"#;
    const DIAGRAM_GRAPHIC: &str = r#"<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/diagram"><dgm:relIds r:dm="rIdData" r:lo="rId97" r:qs="rId98" r:cs="rId99"/></a:graphicData>"#;

    #[test]
    fn what_a_deck_says_of_its_drawings_reaches_the_pdf() {
        let slide: String = [
            picture(stated(r#"name="Picture 1" descr="On the slide""#)),
            line(stated(r#"name="Line 1" descr="From here to there""#)),
            graphic_frame(
                stated(r#"name="Object 1" descr="An embedded table""#),
                &embedded_object(),
            ),
            graphic_frame(
                stated(r#"name="Chart 1" descr="Sales rise""#),
                CHART_GRAPHIC,
            ),
            graphic_frame(
                stated(r#"name="Diagram 1" descr="One step""#),
                DIAGRAM_GRAPHIC,
            ),
            // One text for all parts of a group, so none of them is missing one.
            group(
                stated(r#"name="Group 1" descr="Two squares""#),
                &(picture(stated(r#"name="A""#)) + &picture(stated(r#"name="B""#))),
            ),
            picture_shape(stated(r#"name="Tile" descr="A red tile""#), ""),
            picture_shape(stated(r#"name="Note" descr="Red paper""#), "Text"),
            // A picture that says something of its own keeps it.
            group(
                stated(r#"name="Group 2""#),
                &picture(stated(r#"name="C" descr="In a group""#)),
            ),
            // The text of a group is read, and what the group says too.
            group(
                stated(r#"name="Group 3" descr="Two notes""#),
                &(text_box(stated(r#"name="D""#), "First")
                    + &text_box(stated(r#"name="E""#), "Second")),
            ),
        ]
        .concat();
        let data: Vec<u8> = deck(
            &[slide],
            &picture(stated(r#"name="Banner" descr="On the layout""#)),
            &picture(stated(r#"name="Logo" descr="On the master""#)),
        );
        assert_eq!(
            convert_described(&data, Format::Pptx, &accessible()),
            (
                sorted(&[
                    "On the slide",
                    "From here to there",
                    "An embedded table",
                    "Sales rise",
                    "One step",
                    "Two squares",
                    "A red tile",
                    "Red paper",
                    "In a group",
                    "Two notes",
                    "On the layout",
                    "On the master",
                ]),
                vec![]
            )
        );
    }

    #[test]
    fn descriptions_move_nothing_on_a_slide() {
        let slide: String = [
            graphic_frame(
                stated(r#"name="Chart 1" descr="Sales rise""#),
                CHART_GRAPHIC,
            ),
            graphic_frame(
                stated(r#"name="Diagram 1" descr="One step""#),
                DIAGRAM_GRAPHIC,
            ),
            group(
                stated(r#"name="Group 3" descr="Two notes""#),
                &(text_box(stated(r#"name="D""#), "First")
                    + &text_box(stated(r#"name="E""#), "Second")),
            ),
        ]
        .concat();
        assert_same_layout(&deck(&[slide], "", ""), &parser::pptx::PptxParser, 3);
    }

    #[test]
    fn a_picture_on_many_slides_is_reported_once() {
        let slides: Vec<String> = (0..5)
            .map(|_| text_box(stated(r#"name="Title""#), "Text"))
            .collect();
        let master: String = picture(stated(r#"name="Logo""#));
        let (described, warnings) =
            convert_described(&deck(&slides, "", &master), Format::Pptx, &accessible());
        assert_eq!(described, ["Logo"; 5]);
        assert_eq!(
            warnings,
            [
                "[PPTX] partial rendering of picture \"Logo\" on page 1, page 2, page 3 and 2 more: the document has no description of it, the PDF has its name"
            ]
        );
    }

    /// The deck has a picture behind its slides too, which nobody could describe.
    #[test]
    fn decoration_is_passed_over() {
        let slide: String = [
            picture(decorative(r#"name="Picture 1""#)),
            line(decorative(r#"name="Line 1" descr="From here to there""#)),
            group(
                decorative(r#"name="Group 1""#),
                &(picture(stated(r#"name="A""#)) + &picture(stated(r#"name="B""#))),
            ),
            graphic_frame(decorative(r#"name="Chart 1""#), CHART_GRAPHIC),
            // A picture that fills a shape with text is paper for the text.
            picture_shape(stated(r#"name="Note""#), "Text"),
        ]
        .concat();
        assert_eq!(
            convert_described(&deck(&[slide], "", ""), Format::Pptx, &accessible()),
            (vec![], vec![])
        );
    }
}

mod worksheets {
    use super::*;

    const DRAWING_NAMESPACES: &str = r#"xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships""#;

    fn workbook(anchors: &str) -> Vec<u8> {
        workbook_with(r#"<c r="A1"><v>1</v></c>"#, anchors, "")
    }

    fn workbook_with(cells: &str, anchors: &str, extensions: &str) -> Vec<u8> {
        let main: &str = r#"xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships""#;
        package(
            ("xl/workbook.xml", "spreadsheetml.sheet"),
            "xl/media",
            &[
                (
                    "xl/workbook.xml",
                    format!(
                        r#"<workbook {main}><sheets><sheet name="Harbour" sheetId="1" r:id="rId1"/></sheets></workbook>"#
                    ),
                ),
                (
                    "xl/_rels/workbook.xml.rels",
                    relationships(&[("rId1", "worksheet", "worksheets/sheet1.xml")]),
                ),
                (
                    "xl/worksheets/sheet1.xml",
                    format!(
                        r#"<worksheet {main}><sheetData><row r="1">{cells}</row></sheetData><drawing r:id="rId1"/>{extensions}</worksheet>"#
                    ),
                ),
                (
                    "xl/worksheets/_rels/sheet1.xml.rels",
                    relationships(&[("rId1", "drawing", "../drawings/drawing1.xml")]),
                ),
                (
                    "xl/drawings/drawing1.xml",
                    format!("<xdr:wsDr {DRAWING_NAMESPACES}>{anchors}</xdr:wsDr>"),
                ),
                (
                    "xl/drawings/_rels/drawing1.xml.rels",
                    relationships(&[
                        ("rIdRed", "image", "../media/red.png"),
                        ("rIdChart", "chart", "../charts/chart1.xml"),
                    ]),
                ),
                ("xl/charts/chart1.xml", CHART.to_string()),
            ],
        )
    }

    fn anchor(row: u32, drawing: &str) -> String {
        format!(
            "<xdr:twoCellAnchor><xdr:from><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>{row}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>3</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>{}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>{drawing}<xdr:clientData/></xdr:twoCellAnchor>",
            row + 5
        )
    }

    fn c_nv_pr(properties: Properties) -> String {
        format!(
            r#"<xdr:cNvPr id="2" {}>{}</xdr:cNvPr>"#,
            properties.attributes, properties.extensions
        )
    }

    fn picture(properties: Properties) -> String {
        format!(
            r#"<xdr:pic><xdr:nvPicPr>{}<xdr:cNvPicPr/></xdr:nvPicPr><xdr:blipFill><a:blip r:embed="rIdRed"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill><xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="635000" cy="635000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic>"#,
            c_nv_pr(properties)
        )
    }

    fn chart(properties: Properties) -> String {
        format!(
            r#"<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr>{}<xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart r:id="rIdChart"/></a:graphicData></a:graphic></xdr:graphicFrame>"#,
            c_nv_pr(properties)
        )
    }

    fn line(properties: Properties) -> String {
        format!(
            r#"<xdr:cxnSp macro=""><xdr:nvCxnSpPr>{}<xdr:cNvCxnSpPr/></xdr:nvCxnSpPr><xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="635000" cy="635000"/></a:xfrm><a:prstGeom prst="line"><a:avLst/></a:prstGeom><a:ln w="12700"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:ln></xdr:spPr></xdr:cxnSp>"#,
            c_nv_pr(properties)
        )
    }

    #[test]
    fn what_a_workbook_says_of_its_drawings_reaches_the_pdf() {
        let anchors: String = [
            anchor(
                2,
                &picture(stated(r#"name="Picture 1" descr="A red square""#)),
            ),
            anchor(8, &chart(stated(r#"name="Chart 1" descr="Sales rise""#))),
            anchor(14, &line(stated(r#"name="Line 1" descr="A bend""#))),
        ]
        .concat();
        assert_eq!(
            convert_described(&workbook(&anchors), Format::Xlsx, &accessible()),
            (sorted(&["A red square", "Sales rise", "A bend"]), vec![])
        );
    }

    #[test]
    fn descriptions_move_nothing_on_a_sheet() {
        let anchors: String = anchor(2, &chart(stated(r#"name="Chart 1" descr="Sales rise""#)))
            + &anchor(14, &line(stated(r#"name="Line 1" descr="A bend""#)));
        assert_same_layout(&workbook(&anchors), &parser::xlsx::XlsxParser, 2);
    }

    /// A workbook has no place to describe a sparkline, so its author would learn nothing
    /// from a warning.
    #[test]
    fn a_sparkline_gets_a_neutral_text() {
        let cells: &str =
            r#"<c r="A1"><v>1</v></c><c r="B1"><v>3</v></c><c r="C1"><v>2</v></c><c r="D1"/>"#;
        let sparkline: &str = r#"<extLst><ext uri="{05C60535-1F16-4fd2-B633-F4F36F0B64E0}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><x14:sparklineGroups xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"><x14:sparklineGroup><x14:colorSeries rgb="FF376092"/><x14:sparklines><x14:sparkline><xm:f>Harbour!A1:C1</xm:f><xm:sqref>D1</xm:sqref></x14:sparkline></x14:sparklines></x14:sparklineGroup></x14:sparklineGroups></ext></extLst>"#;
        assert_eq!(
            convert_described(
                &workbook_with(cells, "", sparkline),
                Format::Xlsx,
                &accessible()
            ),
            (vec!["Sparkline".to_string()], vec![])
        );
    }

    #[test]
    fn a_picture_without_a_description_is_reported_with_its_sheet() {
        // The chart before it has a description, which belongs to the chart alone.
        let anchors: String = [
            anchor(2, &chart(stated(r#"name="Chart 1" descr="Sales rise""#))),
            anchor(8, &picture(stated(r#"name="Picture 1""#))),
            anchor(14, &picture(decorative(r#"name="Picture 2""#))),
        ]
        .concat();
        let data: Vec<u8> = workbook(&anchors);
        let expected = (
            sorted(&["Picture 1", "Sales rise"]),
            vec![
                "[XLSX] partial rendering of picture \"Picture 1\" on sheet \"Harbour\": the document has no description of it, the PDF has its name"
                    .to_string(),
            ],
        );
        assert_eq!(
            convert_described(&data, Format::Xlsx, &accessible()),
            expected
        );
        #[cfg(feature = "pdf-ops")]
        {
            let streaming = ConvertOptions {
                streaming: true,
                ..accessible()
            };
            assert_eq!(convert_described(&data, Format::Xlsx, &streaming), expected);
        }
    }
}
