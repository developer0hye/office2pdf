//! Which paragraphs `w:bidi` makes right-to-left (issue #2940). The expected directions are
//! those of Word for Mac 16.118.1 for the same paragraphs.

use super::super::contexts::{BidiStyles, scan_story_bidi_paragraphs};
use super::horizontal_rule_tests::build_docx_with_header_and_footer;
use super::*;

const NAMESPACE: &str = r#"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main""#;
/// `Rtl` turns the flag on, `Kid` takes it from there, and `Off` turns it off again.
const STYLES: &str = r#"<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style><w:style w:type="paragraph" w:styleId="Rtl"><w:name w:val="Rtl"/><w:pPr><w:bidi/></w:pPr></w:style><w:style w:type="paragraph" w:styleId="Kid"><w:name w:val="Kid"/><w:basedOn w:val="Rtl"/></w:style><w:style w:type="paragraph" w:styleId="Off"><w:name w:val="Off"/><w:basedOn w:val="Rtl"/><w:pPr><w:bidi w:val="0"/></w:pPr></w:style>"#;
/// Paragraph properties beside the name of the paragraph that has them.
const CASES: [(&str, &str); 10] = [
    ("none", ""),
    ("on", "<w:bidi/>"),
    ("zero", r#"<w:bidi w:val="0"/>"#),
    ("false", r#"<w:bidi w:val="false"/>"#),
    ("true", r#"<w:bidi w:val="true"/>"#),
    ("style", r#"<w:pStyle w:val="Rtl"/>"#),
    ("kid", r#"<w:pStyle w:val="Kid"/>"#),
    (
        "style-zero",
        r#"<w:pStyle w:val="Rtl"/><w:bidi w:val="0"/>"#,
    ),
    ("off", r#"<w:pStyle w:val="Off"/>"#),
    ("off-on", r#"<w:pStyle w:val="Off"/><w:bidi/>"#),
];
const RIGHT_TO_LEFT: [&str; 5] = ["on", "true", "style", "kid", "off-on"];

fn paragraph(text: &str, properties: &str) -> String {
    format!("<w:p><w:pPr>{properties}</w:pPr><w:r><w:t>{text}</w:t></w:r></w:p>")
}

fn cases() -> String {
    CASES
        .map(|(text, properties)| paragraph(text, properties))
        .concat()
}

/// A stylesheet with `defaults` as the document's own paragraph properties.
fn styles(defaults: &str) -> String {
    format!(
        "<w:styles {NAMESPACE}><w:docDefaults><w:pPrDefault><w:pPr>{defaults}</w:pPr></w:pPrDefault></w:docDefaults>{STYLES}</w:styles>"
    )
}

/// The text of the right-to-left paragraphs of a document with `body`.
fn right_to_left(body: &str, styles_xml: &str) -> Vec<String> {
    let document: String =
        format!("<w:document {NAMESPACE}><w:body>{body}<w:sectPr/></w:body></w:document>");
    let data: Vec<u8> = build_docx_with_styles_xml(&document, styles_xml);
    let (parsed, _) = DocxParser.parse(&data, &ConvertOptions::default()).unwrap();
    let mut texts: Vec<String> = Vec::new();
    for page in &parsed.pages {
        let Page::Flow(page) = page else { continue };
        collect_right_to_left(&page.content, &mut texts);
    }
    texts
}

fn collect_right_to_left(blocks: &[Block], texts: &mut Vec<String>) {
    for block in blocks {
        match block {
            Block::Paragraph(paragraph)
                if paragraph.style.direction == Some(TextDirection::Rtl) =>
            {
                texts.push(paragraph.runs.iter().map(|run| run.text.as_str()).collect());
            }
            Block::Table(table) => {
                for cell in table.rows.iter().flat_map(|row| &row.cells) {
                    collect_right_to_left(&cell.content, texts);
                }
            }
            _ => {}
        }
    }
}

#[test]
fn the_flag_of_a_body_paragraph_has_a_value_and_comes_from_its_style() {
    assert_eq!(right_to_left(&cases(), &styles("")), RIGHT_TO_LEFT);
}

#[test]
fn the_flag_of_a_table_cell_paragraph_has_a_value_and_comes_from_its_style() {
    let table: String = format!(
        r#"<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:tcPr/>{}</w:tc></w:tr></w:tbl>"#,
        cases()
    );
    assert_eq!(right_to_left(&table, &styles("")), RIGHT_TO_LEFT);
}

#[test]
fn a_document_default_makes_each_silent_paragraph_right_to_left() {
    assert_eq!(
        right_to_left(&cases(), &styles("<w:bidi/>")),
        ["none", "on", "true", "style", "kid", "off-on"]
    );
}

/// The section's own flag sits inside the paragraph that ends the section.
#[test]
fn a_right_to_left_section_leaves_its_last_paragraph_alone() {
    let body: String = [
        paragraph("section", "<w:sectPr><w:bidi/></w:sectPr>"),
        paragraph("after", ""),
    ]
    .concat();
    assert!(right_to_left(&body, &styles("")).is_empty());
}

#[test]
fn header_and_footer_paragraphs_follow_the_same_rule() {
    let table: String = format!(
        "<w:tbl><w:tblPr/><w:tblGrid><w:gridCol/></w:tblGrid><w:tr><w:tc>{}</w:tc></w:tr></w:tbl>",
        paragraph("cell", "<w:bidi/>")
    );
    let story: String = format!("<w:p/>{table}{}", cases());
    let part = |root: &str| format!("<w:{root} {NAMESPACE}>{story}</w:{root}>");
    let styles: String = styles("");
    let header: Vec<bool> =
        scan_story_bidi_paragraphs(&part("hdr"), &BidiStyles::scan(Some(&styles)));
    let texts: Vec<&str> = std::iter::once("")
        .chain(CASES.map(|(text, _)| text))
        .zip(&header)
        .filter_map(|(text, is_right_to_left)| is_right_to_left.then_some(text))
        .collect();
    assert_eq!(header.len(), CASES.len() + 1);
    assert_eq!(texts, RIGHT_TO_LEFT);

    let on: String = paragraph("on", "<w:bidi/>") + &paragraph("off", r#"<w:bidi w:val="0"/>"#);
    let data: Vec<u8> = build_docx_with_header_and_footer(&on, &on);
    let (parsed, _) = DocxParser.parse(&data, &ConvertOptions::default()).unwrap();
    let Page::Flow(page) = &parsed.pages[0] else {
        panic!("a flow page");
    };
    for story in [&page.header, &page.footer] {
        let directions: Vec<Option<TextDirection>> = story
            .as_ref()
            .unwrap()
            .paragraphs
            .iter()
            .map(|paragraph| paragraph.style.direction)
            .collect();
        assert_eq!(directions, [Some(TextDirection::Rtl), None]);
    }
}
