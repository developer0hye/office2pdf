use std::io::{Cursor, Write};

use super::*;
use crate::config::ConvertOptions;
use crate::ir::{Block, Page, Paragraph as IrParagraph};
use crate::parser::Parser;
use crate::parser::docx::DocxParser;

const WML: &str = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const AUTO: &str =
    r#"<w:spacing w:before="100" w:beforeAutospacing="1" w:after="100" w:afterAutospacing="1"/>"#;

fn package(body: &str, styles: &str, compat: &str) -> Vec<u8> {
    const TYPE: &str = "application/vnd.openxmlformats-officedocument.wordprocessingml";
    const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    let parts = [
        ("document", "document.main", format!("<w:body>{body}</w:body>")),
        ("styles", "styles", styles.to_string()),
        ("settings", "settings", format!("<w:compat>{compat}</w:compat>")),
        (
            "numbering",
            "numbering",
            (1..=2)
                .map(|id| format!(r#"<w:abstractNum w:abstractNumId="{id}"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl></w:abstractNum>"#))
                .chain((1..=2).map(|id| format!(r#"<w:num w:numId="{id}"><w:abstractNumId w:val="{id}"/></w:num>"#)))
                .collect(),
        ),
    ];
    let mut types = String::new();
    let mut relationships = String::new();
    let mut files: Vec<(String, String)> = Vec::new();
    for (name, kind, content) in parts {
        types.push_str(&format!(
            r#"<Override PartName="/word/{name}.xml" ContentType="{TYPE}.{kind}+xml"/>"#
        ));
        if name != "document" {
            relationships.push_str(&format!(
                r#"<Relationship Id="{name}" Type="{REL}/{name}" Target="{name}.xml"/>"#
            ));
        }
        files.push((
            format!("word/{name}.xml"),
            format!(r#"<w:{name} xmlns:w="{WML}">{content}</w:{name}>"#),
        ));
    }
    const PACKAGE: &str = "http://schemas.openxmlformats.org/package/2006";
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
    zip.finish().unwrap().into_inner()
}

fn paragraph(text: &str, properties: &str) -> String {
    format!("<w:p><w:pPr>{properties}</w:pPr><w:r><w:t>{text}</w:t></w:r></w:p>")
}

fn item(list: u32) -> String {
    format!(r#"<w:numPr><w:ilvl w:val="0"/><w:numId w:val="{list}"/></w:numPr>"#)
}

fn table(style: &str, cells: &[String]) -> String {
    let rows = cells.iter().map(|cell| {
        format!(
            r#"<w:tr><w:tc><w:tcPr><w:tcW w:w="6000" w:type="dxa"/></w:tcPr>{cell}</w:tc></w:tr>"#
        )
    });
    format!(
        r#"<w:tbl><w:tblPr>{style}</w:tblPr><w:tblGrid><w:gridCol w:w="6000"/></w:tblGrid>{}</w:tbl>"#,
        rows.collect::<String>()
    )
}

fn visit<'a>(blocks: &'a [Block], seen: &mut Vec<&'a IrParagraph>) {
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

/// `text before after` in points for every paragraph with text.
fn spacing(body: &str, styles: &str, compat: &str) -> Vec<String> {
    let (document, _) = DocxParser
        .parse(&package(body, styles, compat), &ConvertOptions::default())
        .unwrap();
    let mut paragraphs: Vec<&IrParagraph> = Vec::new();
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
            (!text.trim().is_empty()).then(|| {
                format!(
                    "{text} {} {}",
                    paragraph.style.space_before.unwrap_or(0.0),
                    paragraph.style.space_after.unwrap_or(0.0)
                )
            })
        })
        .collect()
}

/// Native Word: 14pt on each side with the flag, whatever value stands beside it.
#[test]
fn an_automatic_margin_is_14pt() {
    let only = |sides: &str| format!("<w:spacing {sides}/>");
    let body: String = [
        paragraph("first", AUTO),
        paragraph("stated", AUTO),
        paragraph("bare", &only(r#"w:beforeAutospacing="1" w:afterAutospacing="on""#)),
        paragraph(
            "larger",
            &only(r#"w:before="400" w:beforeLines="100" w:beforeAutospacing="1" w:after="400" w:afterAutospacing="1""#),
        ),
        paragraph("before", &only(r#"w:before="200" w:beforeAutospacing="1" w:after="200" w:afterAutospacing="0""#)),
        paragraph("after", &only(r#"w:before="200" w:after="200" w:afterAutospacing="true""#)),
        // The spacing of the letters of the paragraph mark is another one.
        paragraph("letters", &format!(r#"<w:rPr><w:spacing w:val="20"/></w:rPr>{AUTO}"#)),
        paragraph("fixed", &only(r#"w:before="200" w:after="200""#)),
    ]
    .concat();
    assert_eq!(
        spacing(&body, "", ""),
        [
            "first 0 14",
            "stated 14 14",
            "bare 14 14",
            "larger 14 14",
            "before 14 10",
            "after 10 14",
            "letters 14 14",
            "fixed 10 10",
        ]
    );
}

/// Native Word: items of one list stand together, whatever their neighbour states.
#[test]
fn items_of_a_list_have_no_automatic_margin_between_them() {
    let style = format!(
        r#"<w:style w:type="paragraph" w:styleId="Item"><w:name w:val="Item"/><w:pPr>{}</w:pPr></w:style>"#,
        item(1)
    );
    let styled = |properties: &str| format!(r#"<w:pStyle w:val="Item"/>{properties}{AUTO}"#);
    let body: String = [
        paragraph("text", AUTO),
        paragraph("a", &(item(1) + AUTO)),
        paragraph("b", &(item(1) + AUTO)),
        paragraph("c", &styled("")),
        paragraph("other", &(item(2) + AUTO)),
        paragraph(
            "fixed",
            &(item(2) + r#"<w:spacing w:before="200" w:after="200"/>"#),
        ),
        paragraph("last", &(item(2) + AUTO)),
        paragraph("none", &styled(&item(0))),
        paragraph("none", &styled(&item(0))),
    ]
    .concat();
    assert_eq!(
        spacing(&body, &style, ""),
        [
            "text 0 14",
            "a 14 0",
            "b 0 0",
            "c 0 14",
            "other 14 0",
            "fixed 10 10",
            "last 0 14",
            "none 14 14",
            "none 14 14",
        ]
    );
}

/// Native Word: no automatic margin above the first paragraph of a cell or below the
/// last one, but below a list item. The paragraph after a table has its own.
#[test]
fn a_cell_starts_and_ends_without_an_automatic_margin() {
    let body: String = [
        table(
            "",
            &[
                paragraph("a", AUTO) + &paragraph("b", AUTO) + &paragraph("c", AUTO),
                paragraph("only", AUTO),
                paragraph("item", &(item(1) + AUTO)),
            ],
        ),
        paragraph("below", AUTO),
    ]
    .concat();
    assert_eq!(
        spacing(&body, "", ""),
        [
            "a 0 14",
            "b 14 14",
            "c 14 0",
            "only 0 0",
            "1.\titem 0 14",
            "below 14 14"
        ]
    );
}

/// Native Word: the first paragraph of a page has no automatic margin above it.
#[test]
fn a_page_starts_without_an_automatic_margin() {
    const PAGE_BREAK: &str = r#"<w:r><w:br w:type="page"/></w:r>"#;
    const CHAPTER: &str = r#"<w:pStyle w:val="Chapter"/>"#;
    let styles: String = format!(
        r#"<w:style w:type="paragraph" w:styleId="Chapter"><w:name w:val="Chapter"/><w:pPr><w:pageBreakBefore/>{AUTO}</w:pPr></w:style>"#
    );
    let section = |kind: &str| {
        format!(
            r#"{AUTO}<w:sectPr><w:type w:val="{kind}"/><w:pgSz w:w="11906" w:h="16838"/></w:sectPr>"#
        )
    };
    let body: String = [
        paragraph("a", AUTO),
        format!("<w:p>{PAGE_BREAK}</w:p>"),
        paragraph("after a break", AUTO),
        paragraph("breaks", &format!("<w:pageBreakBefore/>{AUTO}")),
        paragraph("chapter", CHAPTER),
        paragraph(
            "chapter on this page",
            &format!(r#"{CHAPTER}<w:pageBreakBefore w:val="0"/>"#),
        ),
        paragraph("ends", &section("continuous")),
        paragraph("goes on", &section("continuous")),
        paragraph("next page", AUTO),
        r#"<w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr>"#.to_string(),
    ]
    .concat();
    assert_eq!(
        spacing(&body, &styles, ""),
        [
            "a 0 14",
            "after a break 0 14",
            "breaks 0 14",
            "chapter 0 14",
            "chapter on this page 14 14",
            "ends 14 14",
            "goes on 14 14",
            "next page 0 14",
        ]
    );
}

/// Native Word: the flag is inherited apart from the value, so a style or a paragraph
/// that only states a value keeps the automatic margin, and one that clears the flag
/// has the inherited value again.
#[test]
fn the_flag_is_inherited_apart_from_the_value() {
    const VALUE: &str = r#"<w:spacing w:before="200" w:after="200"/>"#;
    const CLEARED: &str = r#"<w:spacing w:beforeAutospacing="0" w:afterAutospacing="0"/>"#;
    let style = |id: &str, based_on: &str, properties: &str| {
        format!(
            r#"<w:style w:type="paragraph" w:styleId="{id}"><w:name w:val="{id}"/><w:basedOn w:val="{based_on}"/><w:pPr>{properties}</w:pPr></w:style>"#
        )
    };
    let styles: String = [
        style("Web", "", AUTO),
        style("Value", "Web", VALUE),
        style("Cleared", "Value", CLEARED),
        format!(
            r#"<w:style w:type="table" w:styleId="Rows"><w:name w:val="Rows"/><w:pPr>{AUTO}</w:pPr></w:style>"#
        ),
    ]
    .concat();
    let styled = |text: &str, id: &str, properties: &str| {
        paragraph(text, &format!(r#"<w:pStyle w:val="{id}"/>{properties}"#))
    };
    let body: String = [
        paragraph("plain", r#"<w:spacing w:before="0" w:after="0"/>"#),
        styled("web", "Web", ""),
        styled("value", "Value", ""),
        styled("own value", "Web", VALUE),
        styled("own clear", "Web", CLEARED),
        styled("cleared", "Cleared", ""),
        table(
            r#"<w:tblStyle w:val="Rows"/>"#,
            &["<w:p><w:r><w:t>1</w:t></w:r></w:p><w:p><w:r><w:t>2</w:t></w:r></w:p>".to_string()],
        ),
    ]
    .concat();
    assert_eq!(
        spacing(&body, &styles, ""),
        [
            "plain 0 0",
            "web 14 14",
            "value 14 14",
            "own value 14 14",
            "own clear 5 5",
            "cleared 10 10",
            "1 0 14",
            "2 14 0",
        ]
    );
}

/// Native Word: with this compatibility setting the stated values count, and they add up.
#[test]
fn a_document_can_turn_automatic_margins_off() {
    let body: String = paragraph("a", AUTO) + &paragraph("b", AUTO);
    let compat = "<w:doNotUseHTMLParagraphAutoSpacing/>";
    assert_eq!(spacing(&body, "", compat), ["a 5 5", "b 10 5"]);
    let compat = r#"<w:doNotUseHTMLParagraphAutoSpacing w:val="0"/>"#;
    assert_eq!(spacing(&body, "", compat), ["a 0 14", "b 14 14"]);
}

/// Everything else in a part stays as it is.
#[test]
fn only_the_spacing_of_a_part_changes() {
    let part = "\u{FEFF}<body><p a=\"1\"/><p><pPr><rPr><spacing val=\"4\"/></rPr></pPr><r><t>&amp;</t></r></p>\
                <p><pPr><spacing line=\"300\" before=\"100\" beforeAutospacing=\"1\"/></pPr></p></body>";
    let sheet = StyleSheet {
        defaults: Properties {
            after: Some(true),
            ..Properties::default()
        },
        ..StyleSheet::default()
    };
    assert_eq!(
        state_in_part(part, &sheet).unwrap(),
        "\u{FEFF}<body><p a=\"1\"><pPr><spacing after=\"280\"/></pPr></p>\
         <p><pPr><spacing after=\"280\"/><rPr><spacing val=\"4\"/></rPr></pPr><r><t>&amp;</t></r></p>\
         <p><pPr><spacing before=\"280\" after=\"280\" line=\"300\"/></pPr></p></body>"
    );
    assert_eq!(
        state_in_part("<body><p/></body>", &StyleSheet::default()),
        None
    );
    assert_eq!(state_in_part("<body><p></body>", &sheet), None);
}
