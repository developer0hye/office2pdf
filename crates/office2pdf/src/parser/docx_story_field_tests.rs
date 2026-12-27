//! Fields inside the fields of a header or footer (issue #3026).

use super::*;

fn mark(kind: &str) -> String {
    format!(r#"<w:r><w:fldChar w:fldCharType="{kind}"/></w:r>"#)
}

fn code(instruction: &str) -> String {
    format!(r#"<w:r><w:instrText xml:space="preserve">{instruction}</w:instrText></w:r>"#)
}

fn text(text: &str) -> String {
    format!(r#"<w:r><w:t xml:space="preserve">{text}</w:t></w:r>"#)
}

/// A field with its stored result.
fn field(instruction: &str, result: &str) -> String {
    [
        mark("begin"),
        instruction.to_string(),
        mark("separate"),
        result.to_string(),
        mark("end"),
    ]
    .concat()
}

/// What the header paragraph prints whose picture stands among `runs` at `[picture]`.
fn printed(runs: &str) -> String {
    let picture = docx_rs::Pic::new(&super::image_tests::make_test_bmp()).size(12_700, 12_700);
    let header = docx_rs::Header::new()
        .add_paragraph(docx_rs::Paragraph::new().add_run(docx_rs::Run::new().add_image(picture)));
    let mut package = Cursor::new(Vec::new());
    docx_rs::Docx::new()
        .header(header)
        .add_paragraph(docx_rs::Paragraph::new())
        .build()
        .pack(&mut package)
        .unwrap();
    let data = rewrite_docx_part(&package.into_inner(), "word/header1.xml", |xml| {
        let start = xml.find("<w:r>").unwrap();
        let end = xml.rfind("</w:r>").unwrap() + "</w:r>".len();
        let runs = runs.replace("[picture]", &xml[start..end]);
        format!("{}{runs}{}", &xml[..start], &xml[end..])
    });
    let (document, _) = DocxParser.parse(&data, &ConvertOptions::default()).unwrap();
    let (Page::Flow(page) | Page::FlowContinuous(page)) = &document.pages[0] else {
        panic!("a DOCX body is a flow page");
    };
    page.header.as_ref().unwrap().paragraphs[0]
        .elements
        .iter()
        .map(|inline| match inline {
            HFInline::Run(run) if run.inline_box.is_some() => "[picture]".to_string(),
            HFInline::Run(run) => run.text.clone(),
            HFInline::PageNumber(_) => "[page]".to_string(),
            HFInline::TotalPages(_) => "[pages]".to_string(),
            other => format!("{other:?}"),
        })
        .collect()
}

/// Word for Mac 16.118 prints none of it, on any page, where the field has no result.
#[test]
fn an_instruction_is_not_printed_whatever_it_holds() {
    let page: String = field(&code(" PAGE "), &text("3"));
    let pages: String = field(&code(" NUMPAGES "), &text("5"));
    let choice: String = [
        mark("begin"),
        code(" IF "),
        page,
        code(" = "),
        pages,
        text("only at the end"),
        "[picture]".to_string(),
        code(r#" "" "#),
        mark("end"),
    ]
    .concat();
    assert_eq!(printed(&(text("a") + &choice + &text("b"))), "ab");
}

#[test]
fn a_result_is_printed_with_the_fields_and_pictures_it_holds() {
    let page: String = field(&code(" PAGE "), &text("3"));
    let result: String = [text("Page "), page.clone(), "[picture]".to_string()].concat();
    let instruction: String = [code(" IF "), page.clone(), code(r#" > 0 "x" "#)].concat();
    assert_eq!(
        printed(&(field(&instruction, &result) + &text("."))),
        "Page [page][picture]."
    );
    // The number of the inner field is part of the sum, not printed beside it.
    let sum: String = [code(" = "), page, code(" - 1 ")].concat();
    assert_eq!(printed(&field(&sum, &text("2"))), "2");
}

/// The first word names the field, wherever Word ends a run.
#[test]
fn a_later_word_of_an_instruction_does_not_name_the_field() {
    let reference: String = code(" REF ") + &code("Page ");
    assert_eq!(printed(&field(&reference, &text("Pier 4"))), "Pier 4");
    assert_eq!(
        printed(&field(&(code(" ") + &code("page ")), &text("3"))),
        "[page]"
    );
}

/// A field without an end keeps what it holds.
#[test]
fn an_unclosed_field_prints_its_result() {
    let open: String = [
        mark("begin"),
        code(" REF Quay "),
        mark("separate"),
        text("Pier 4"),
    ]
    .concat();
    assert_eq!(printed(&open), "Pier 4");
}
