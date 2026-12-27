use super::*;

const NAMESPACE: &str = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

fn part(content: &str) -> String {
    format!(r#"<w:document xmlns:w="{NAMESPACE}">{content}</w:document>"#)
}

/// How far the first run of `properties` is raised, as docx-rs hands it on.
fn raise_of(properties: &str) -> Option<f64> {
    let xml: String = part(&format!(
        "<w:body><w:p><w:r><w:rPr>{properties}</w:rPr><w:t>text</w:t></w:r></w:p></w:body>"
    ));
    let marked: String = mark(&xml).unwrap_or(xml);
    let run: String = marked
        .split_once("<w:rPr>")
        .and_then(|(_, rest)| rest.split_once("</w:rPr>"))
        .map(|(properties, _)| properties.to_string())
        .unwrap();
    let paragraph: String = format!("<w:p><w:r><w:rPr>{run}</w:rPr><w:t>text</w:t></w:r></w:p>");
    let data: Vec<u8> = crate::parser::docx_math::tests::package(&paragraph, &[]);
    let docx = docx_rs::read_docx(&data).unwrap();
    let docx_rs::DocumentChild::Paragraph(paragraph) = &docx.document.children[0] else {
        panic!("the document starts with the paragraph");
    };
    let docx_rs::ParagraphChild::Run(run) = &paragraph.children[0] else {
        panic!("the paragraph holds the run");
    };
    of_run(&serde_json::to_value(&run.run_property).unwrap())
}

#[test]
fn a_position_reaches_the_properties_of_its_run() {
    for (value, expected_pt) in [("10", 5.0), ("-9", -4.5), ("0", 0.0), ("99999", 1584.0)] {
        assert_eq!(
            raise_of(&format!(r#"<w:position w:val="{value}"/>"#)),
            Some(expected_pt),
            "{value}"
        );
    }
    assert_eq!(raise_of("<w:b/>"), None);
    assert_eq!(raise_of(r#"<w:position w:val="up"/>"#), None);
}

/// A run that Word fits into a width is no raised one, and its width does not hide the
/// position before it.
#[test]
fn a_fitted_width_is_no_position() {
    let fitted: &str = r#"<w:fitText w:val="840" w:id="1266434317"/>"#;
    assert_eq!(raise_of(fitted), None);
    assert_eq!(
        raise_of(&format!(r#"<w:position w:val="6"/>{fitted}"#)),
        Some(3.0)
    );
}

#[test]
fn only_the_positions_of_word_in_force_are_marked() {
    assert_eq!(mark(&part("<w:position-like/>")), None);
    let before_the_change: String = part(
        r#"<w:rPr><w:rPrChange w:id="1"><w:rPr><w:position w:val="8"/></w:rPr></w:rPrChange></w:rPr>"#,
    );
    assert_eq!(mark(&before_the_change), None);
    let of_a_drawing: String = part(r#"<x:position xmlns:x="urn:x" w:val="8"></x:position>"#);
    assert_eq!(mark(&of_a_drawing), None);
}
