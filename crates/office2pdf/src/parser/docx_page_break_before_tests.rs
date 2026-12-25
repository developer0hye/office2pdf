//! `w:pageBreakBefore`, stated by a paragraph or by its style (issue #2903). The expected pages
//! are those of Word for Mac 16.118 for the same bodies.

use super::*;

/// `Break` turns the property on, `Kid` takes it from there, and `Off` turns it off again.
const STYLES: &str = r#"<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style><w:style w:type="paragraph" w:styleId="Break"><w:name w:val="Break"/><w:basedOn w:val="Normal"/><w:pPr><w:pageBreakBefore/></w:pPr></w:style><w:style w:type="paragraph" w:styleId="Kid"><w:name w:val="Kid"/><w:basedOn w:val="Break"/><w:pPr><w:keepNext/></w:pPr></w:style><w:style w:type="paragraph" w:styleId="Off"><w:name w:val="Off"/><w:basedOn w:val="Break"/><w:pPr><w:pageBreakBefore w:val="0"/></w:pPr></w:style></w:styles>"#;

const PAGE_SETUP: &str = r#"<w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="708" w:footer="708" w:gutter="0"/>"#;
const PAGE_BREAK: &str = r#"<w:p><w:r><w:br w:type="page"/></w:r></w:p>"#;

fn paragraph(text: &str, properties: &str) -> String {
    format!("<w:p><w:pPr>{properties}</w:pPr><w:r><w:t>{text}</w:t></w:r></w:p>")
}

fn plain(text: &str) -> String {
    paragraph(text, "")
}

fn styled(text: &str, style: &str) -> String {
    paragraph(text, &format!(r#"<w:pStyle w:val="{style}"/>"#))
}

/// The last paragraph of a section that starts with `section_type`.
fn section_end(text: &str, section_type: &str) -> String {
    paragraph(
        text,
        &format!(r#"<w:sectPr><w:type w:val="{section_type}"/>{PAGE_SETUP}</w:sectPr>"#),
    )
}

/// The words of each page of a document with `body`.
fn pages(body: &str) -> Vec<String> {
    let document: String = format!(
        r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><w:body>{body}<w:sectPr>{PAGE_SETUP}</w:sectPr></w:body></w:document>"#
    );
    let data: Vec<u8> = build_docx_with_styles_xml(&document, STYLES);
    let (parsed, _) = DocxParser.parse(&data, &ConvertOptions::default()).unwrap();
    let source: String = crate::render::typst_gen::generate_typst(&parsed)
        .unwrap()
        .source;
    (0..)
        .map_while(|page| crate::render::pdf::compiled_text_runs(&source, page).ok())
        .map(|runs| {
            let words: Vec<&str> = runs.iter().map(|run| run.text.trim()).collect();
            words.join(" ")
        })
        .collect()
}

#[test]
fn a_style_starts_a_page_unless_the_paragraph_or_a_nearer_style_says_no() {
    let body: String = [
        styled("first", "Break"),
        plain("a"),
        styled("kid", "Kid"),
        styled("off", "Off"),
        paragraph(
            "direct-off",
            r#"<w:pStyle w:val="Break"/><w:pageBreakBefore w:val="false"/>"#,
        ),
        styled("two", "Break"),
        styled("three", "Break"),
        styled("", "Break"),
        plain("after-empty"),
        paragraph("direct", "<w:pageBreakBefore/>"),
        styled("undefined", "Nope"),
    ]
    .concat();
    assert_eq!(
        pages(&body),
        [
            "first a",
            "kid off direct-off",
            "two",
            "three",
            "after-empty",
            "direct undefined"
        ]
    );
}

#[test]
fn a_paragraph_at_a_page_top_starts_no_further_page() {
    let body: String = [
        plain("a"),
        PAGE_BREAK.to_string(),
        styled("after-break", "Break"),
        section_end("b", "nextPage"),
        styled("section-top", "Break"),
        section_end("c", "nextPage"),
        plain("d"),
        PAGE_BREAK.to_string(),
        plain("e"),
        styled("below", "Break"),
    ]
    .concat();
    assert_eq!(
        pages(&body),
        ["a", "after-break b", "section-top c", "d", "e", "below"]
    );
}

#[test]
fn a_continuous_section_can_open_with_a_new_page() {
    let body: String = [
        section_end("a", "nextPage"),
        styled("b", "Break"),
        section_end("c", "continuous"),
        plain("d"),
    ]
    .concat();
    assert_eq!(pages(&body), ["a", "b c", "d"]);
}

#[test]
fn a_content_control_follows_the_body_around_it() {
    let control =
        |content: &str| format!("<w:sdt><w:sdtPr/><w:sdtContent>{content}</w:sdtContent></w:sdt>");
    let body: String = [
        control(&(styled("first", "Break") + &plain("a"))),
        control(&(styled("b", "Break") + &styled("c", "Break"))),
        PAGE_BREAK.to_string(),
        control(&styled("d", "Break")),
    ]
    .concat();
    assert_eq!(pages(&body), ["first a", "b", "c", "d"]);
}

/// Before, a paragraph with the property of its own in a text box failed the conversion.
#[test]
fn a_text_box_and_a_later_cell_stay_on_their_page() {
    let boxed = |content: &str| {
        format!(
            r#"<w:p><w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="2000000" cy="1200000"/><wp:docPr id="1" name="Box"/><a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp><wps:cNvSpPr txBox="1"/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="2000000" cy="1200000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></wps:spPr><wps:txbx><w:txbxContent>{content}</w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>"#
        )
    };
    let cell = |content: &str| {
        format!(r#"<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>{content}</w:tc>"#)
    };
    let table: String = format!(
        r#"<w:tbl><w:tblPr><w:tblW w:w="8000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid><w:tr>{}{}</w:tr></w:tbl>"#,
        cell(&(plain("cell") + &styled("second", "Break"))),
        cell(&styled("right", "Break"))
    );
    let body: String = [
        plain("a"),
        boxed(
            &(plain("box")
                + &paragraph("direct", "<w:pageBreakBefore/>")
                + &styled("styled", "Break")),
        ),
        table,
        styled("b", "Break"),
    ]
    .concat();
    let pages: Vec<String> = pages(&body);
    assert_eq!(pages.len(), 2, "{pages:?}");
    for word in ["a", "box", "direct", "styled", "cell", "second", "right"] {
        assert!(pages[0].contains(word), "{word} is not in {pages:?}");
    }
    assert_eq!(pages[1], "b");
}
