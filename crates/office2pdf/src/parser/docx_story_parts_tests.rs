use crate::ir::{Block, HFInline, Page, Run};
use crate::parser::docx_math::tests::{package, parse};

/// A run with a word, a hyphen that does not break, a check box and a word.
const RUN: &str = r#"<w:r><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="30"/></w:rPr><w:t>on</w:t><w:noBreakHyphen/><w:t>off</w:t><w:sym w:font="Wingdings" w:char="F0A8"/><w:t>yes</w:t></w:r>"#;

/// The texts of `runs` with their fonts, neighbours of one font together.
fn texts<'a>(runs: impl IntoIterator<Item = &'a Run>) -> Vec<(String, String)> {
    let mut texts: Vec<(String, String)> = Vec::new();
    for run in runs {
        assert_eq!(run.style.font_size, Some(15.0), "{run:?}");
        let font: String = run.style.font_family.clone().unwrap_or_default();
        match texts.last_mut() {
            Some((last_font, text)) if *last_font == font => text.push_str(&run.text),
            _ => texts.push((font, run.text.clone())),
        }
    }
    texts
}

fn expected() -> Vec<(String, String)> {
    [
        ("Arial", "on-\u{2060}off"),
        ("Wingdings", "\u{F0A8}"),
        ("Arial", "yes"),
    ]
    .map(|(font, text)| (font.to_string(), text.to_string()))
    .to_vec()
}

#[test]
fn hyphens_and_symbols_reach_every_place_that_text_does() {
    let body: String = format!(
        concat!(
            "<w:p>{run}</w:p>",
            r#"<w:p><w:hyperlink w:anchor="there">{run}</w:hyperlink></w:p>"#,
            "<w:tbl><w:tblGrid><w:gridCol w:w=\"4000\"/></w:tblGrid>",
            "<w:tr><w:tc><w:p>{run}</w:p></w:tc></w:tr></w:tbl>",
            r#"<w:p><w:r><w:rPr><w:sz w:val="30"/></w:rPr><w:footnoteReference w:id="2"/></w:r></w:p>"#,
            r#"<w:sectPr><w:headerReference w:type="default" r:id="header1"/></w:sectPr>"#,
        ),
        run = RUN
    );
    let document = parse(&package(
        &body,
        &[
            ("header1", "header", "w:hdr", &format!("<w:p>{RUN}</w:p>")),
            (
                "footnotes",
                "footnotes",
                "w:footnotes",
                &format!(r#"<w:footnote w:id="2"><w:p>{RUN}</w:p></w:footnote>"#),
            ),
        ],
    ));

    let Page::Flow(page) = &document.pages[0] else {
        panic!("a DOCX section is a flow page");
    };
    let mut places: Vec<Vec<(String, String)>> = Vec::new();
    for block in &page.content {
        match block {
            Block::Paragraph(paragraph) => {
                let note: Option<&Vec<Run>> = paragraph
                    .runs
                    .iter()
                    .find_map(|run| Some(&run.footnote.as_ref()?.content));
                places.push(texts(note.unwrap_or(&paragraph.runs)));
            }
            Block::Table(table) => {
                let Block::Paragraph(paragraph) = &table.rows[0].cells[0].content[0] else {
                    panic!("the cell holds a paragraph");
                };
                places.push(texts(&paragraph.runs));
            }
            _ => {}
        }
    }
    let header = page.header.as_ref().expect("the section has a header");
    places.push(texts(header.paragraphs[0].elements.iter().filter_map(
        |element| match element {
            HFInline::Run(run) => Some(run),
            _ => None,
        },
    )));
    assert_eq!(places, vec![expected(); 5]);
}
