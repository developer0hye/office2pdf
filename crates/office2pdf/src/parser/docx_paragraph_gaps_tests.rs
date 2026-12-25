use std::io::{Cursor, Write};

use crate::config::ConvertOptions;
use crate::ir::{Block, Document, Page, Paragraph, ParagraphStyle};
use crate::parser::Parser;
use crate::parser::docx::DocxParser;

const WML: &str = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

/// Parse a document with the content `body` of `w:body`, `styles` of `w:styles` and
/// `compat` of `w:settings/w:compat`. Its lists have the numbers 1 and 2, and it has a
/// header `rId1` with the content `header`.
fn parse(body: &str, header: &str, styles: &str, compat: &str) -> Document {
    const TYPE: &str = "application/vnd.openxmlformats-officedocument.wordprocessingml";
    const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    const PACKAGE: &str = "http://schemas.openxmlformats.org/package/2006";
    let numbering: String = (1..=2)
        .map(|id| format!(r#"<w:abstractNum w:abstractNumId="{id}"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl></w:abstractNum>"#))
        .chain((1..=2).map(|id| format!(r#"<w:num w:numId="{id}"><w:abstractNumId w:val="{id}"/></w:num>"#)))
        .collect();
    let parts = [
        (
            "document",
            "document.main",
            "document",
            format!("<w:body>{body}</w:body>"),
        ),
        ("header", "header", "hdr", header.to_string()),
        ("styles", "styles", "styles", styles.to_string()),
        (
            "settings",
            "settings",
            "settings",
            format!("<w:compat>{compat}</w:compat>"),
        ),
        ("numbering", "numbering", "numbering", numbering),
    ];
    let mut types = String::new();
    let mut relationships = String::new();
    let mut files: Vec<(String, String)> = Vec::new();
    for (index, (name, kind, root, content)) in parts.into_iter().enumerate() {
        types.push_str(&format!(
            r#"<Override PartName="/word/{name}.xml" ContentType="{TYPE}.{kind}+xml"/>"#
        ));
        if index > 0 {
            relationships.push_str(&format!(
                r#"<Relationship Id="rId{index}" Type="{REL}/{name}" Target="{name}.xml"/>"#
            ));
        }
        files.push((
            format!("word/{name}.xml"),
            format!(r#"<w:{root} xmlns:w="{WML}" xmlns:r="{REL}">{content}</w:{root}>"#),
        ));
    }
    files.push((
        "[Content_Types].xml".to_string(),
        format!(
            r#"<Types xmlns="{PACKAGE}/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>{types}</Types>"#
        ),
    ));
    files.push((
        "_rels/.rels".to_string(),
        format!(
            r#"<Relationships xmlns="{PACKAGE}/relationships"><Relationship Id="rId1" Type="{REL}/officeDocument" Target="word/document.xml"/></Relationships>"#
        ),
    ));
    files.push((
        "word/_rels/document.xml.rels".to_string(),
        format!(
            r#"<Relationships xmlns="{PACKAGE}/relationships">{relationships}</Relationships>"#
        ),
    ));
    let mut zip = zip::ZipWriter::new(Cursor::new(Vec::new()));
    for (name, xml) in files {
        zip.start_file(name, zip::write::SimpleFileOptions::default())
            .unwrap();
        zip.write_all(xml.as_bytes()).unwrap();
    }
    let package: Vec<u8> = zip.finish().unwrap().into_inner();
    DocxParser
        .parse(&package, &ConvertOptions::default())
        .unwrap()
        .0
}

fn paragraph(text: &str, properties: &str) -> String {
    format!("<w:p><w:pPr>{properties}</w:pPr><w:r><w:t>{text}</w:t></w:r></w:p>")
}

fn table(cells: &[String]) -> String {
    let rows = cells.iter().map(|cell| {
        format!(
            r#"<w:tr><w:tc><w:tcPr><w:tcW w:w="6000" w:type="dxa"/></w:tcPr>{cell}</w:tc></w:tr>"#
        )
    });
    format!(
        r#"<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="6000"/></w:tblGrid>{}</w:tbl>"#,
        rows.collect::<String>()
    )
}

fn visit<'a>(blocks: &'a [Block], seen: &mut Vec<&'a Paragraph>) {
    for block in blocks {
        match block {
            Block::Paragraph(paragraph) => seen.push(paragraph),
            Block::List(list) => {
                seen.extend(list.items.iter().flat_map(|item| &item.content));
            }
            Block::Table(table) => {
                for cell in table.rows.iter().flat_map(|row| &row.cells) {
                    visit(&cell.content, seen);
                }
            }
            _ => {}
        }
    }
}

fn gaps(style: &ParagraphStyle) -> String {
    format!(
        "{} {}",
        style.space_before.unwrap_or(0.0),
        style.space_after.unwrap_or(0.0)
    )
}

/// `text before after` in points for every paragraph with text in the body.
fn body_gaps(document: &Document) -> Vec<String> {
    let mut paragraphs: Vec<&Paragraph> = Vec::new();
    for page in &document.pages {
        let (Page::Flow(page) | Page::FlowContinuous(page)) = page else {
            panic!("a DOCX body is a flow page");
        };
        visit(&page.content, &mut paragraphs);
    }
    paragraphs
        .into_iter()
        .filter_map(|paragraph| {
            let text: String = paragraph.runs.iter().map(|run| run.text.as_str()).collect();
            (!text.trim().is_empty()).then(|| format!("{text} {}", gaps(&paragraph.style)))
        })
        .collect()
}

const ADDS_UP: &str = "<w:doNotUseHTMLParagraphAutoSpacing/>";
const BOTH: &str = r#"<w:spacing w:before="200" w:after="200"/>"#;

/// Native Word: with this compatibility setting the gap between two paragraphs is the
/// sum of both spaces; the renderer takes the larger one of what is stated here.
#[test]
fn a_document_can_add_the_gaps_of_its_paragraphs_up() {
    let item = format!(r#"<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>{BOTH}"#);
    let body: String = [
        paragraph("a", BOTH),
        paragraph("b", r#"<w:spacing w:before="0" w:after="100"/>"#),
        paragraph("c", BOTH),
        table(&[
            paragraph("cell", BOTH) + &paragraph("cell", BOTH),
            paragraph("row", BOTH),
        ]),
        paragraph("below", BOTH),
        paragraph("item", &item),
        paragraph("item", &item),
        "<w:p><w:r><w:br w:type=\"page\"/></w:r></w:p>".to_string(),
        paragraph("last", BOTH),
        r#"<w:sectPr><w:headerReference w:type="default" r:id="rId1"/></w:sectPr>"#.to_string(),
    ]
    .concat();
    let header: String = paragraph("h", BOTH) + &paragraph("h", BOTH);
    let document: Document = parse(&body, &header, "", ADDS_UP);
    assert_eq!(
        body_gaps(&document),
        [
            "a 10 10",
            "b 10 5",
            "c 15 10",
            "cell 10 10",
            "cell 20 10",
            "row 10 10",
            "below 10 10",
            "item 20 10",
            "item 20 10",
            "last 10 10",
        ]
    );
    let Some(Page::Flow(page)) = document.pages.first() else {
        panic!("a DOCX body is a flow page");
    };
    let header = page.header.as_ref().expect("the section has a header");
    assert_eq!(
        header
            .paragraphs
            .iter()
            .map(|paragraph| gaps(&paragraph.style))
            .collect::<Vec<_>>(),
        ["10 10", "20 10"]
    );
}

/// Native Word: 5pt below a dropped 10pt gap, where the larger one would leave nothing.
#[test]
fn a_dropped_gap_does_not_overlap_the_next_one_where_gaps_add_up() {
    let styles = r#"<w:style w:type="paragraph" w:styleId="Item"><w:name w:val="Item"/><w:pPr><w:contextualSpacing/></w:pPr></w:style>"#;
    let item = format!(r#"<w:pStyle w:val="Item"/>{BOTH}<w:contextualSpacing/>"#);
    let last = r#"<w:pStyle w:val="Item"/><w:spacing w:before="100" w:after="0"/><w:contextualSpacing w:val="0"/>"#;
    let body: String = paragraph("a", &item) + &paragraph("b", &item) + &paragraph("c", last);
    assert_eq!(
        body_gaps(&parse(&body, "", styles, ADDS_UP)),
        ["a 10 0", "b 0 0", "c 5 0"]
    );
    assert_eq!(
        body_gaps(&parse(&body, "", styles, "")),
        ["a 10 0", "b 0 0", "c 0 0"]
    );
}

#[test]
fn gaps_stay_as_stated_without_the_setting() {
    let body: String = paragraph("a", BOTH) + &paragraph("b", BOTH);
    let off = r#"<w:doNotUseHTMLParagraphAutoSpacing w:val="0"/>"#;
    for compat in [
        "",
        off,
        "<w:other><w:doNotUseHTMLParagraphAutoSpacing/></w:other>",
    ] {
        assert_eq!(
            body_gaps(&parse(&body, "", "", compat)),
            ["a 10 10", "b 10 10"],
            "{compat}"
        );
    }
}
