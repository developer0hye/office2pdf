use super::{link_style_ids, without_link_styles};
use crate::config::ConvertOptions;
use crate::ir::{Block, Color, Page, Run};
use crate::parser::Parser;
use crate::parser::docx::DocxParser;

const FIXTURE: &[u8] =
    include_bytes!("../../../../tests/fixtures/docx/issue-2983-contents-links.docx");

/// Colour and underline of the first run of each paragraph, as Word 16.118 for Mac prints
/// them.
#[test]
fn links_in_contents_look_like_their_entry_and_other_links_like_links() {
    let (document, _) = DocxParser
        .parse(FIXTURE, &ConvertOptions::default())
        .unwrap();
    let Page::Flow(page) = &document.pages[0] else {
        panic!("a DOCX section is a flow page");
    };
    let runs: Vec<&Run> = page
        .content
        .iter()
        .filter_map(|block| match block {
            Block::Paragraph(paragraph) => paragraph.runs.iter().find(|run| !run.text.is_empty()),
            _ => None,
        })
        .collect();
    let green = Some(Color::new(0, 0x66, 0x33));
    let blue = Some(Color::new(0x05, 0x63, 0xC1));
    for (text, color, is_underlined) in [
        ("Tides of the outer harbour", green, false),
        ("Pilots", green, false),
        ("Night berths", Some(Color::new(0xC0, 0, 0)), false),
        ("Chart of the quays", None, false),
        ("Harbour office", blue, true),
        ("Rules for visitors", blue, true),
    ] {
        let run = runs
            .iter()
            .find(|run| run.text.starts_with(text))
            .unwrap_or_else(|| panic!("no {text:?}"));
        assert_eq!(run.style.color, color, "{text:?}");
        assert_eq!(run.style.underline == Some(true), is_underlined, "{text:?}");
    }
}

#[test]
fn link_styles_are_known_by_their_built_in_name() {
    let styles = concat!(
        r#"<w:styles><w:style w:type="character" w:styleId="Hiperveza"><w:name w:val="Hyperlink"/></w:style>"#,
        r#"<w:style w:type="character" w:styleId="Child"><w:name w:val="Link child"/><w:basedOn w:val="Hiperveza"/></w:style>"#,
        r#"<w:style w:type="character" w:styleId="Seen"><w:name w:val="FollowedHyperlink"/></w:style></w:styles>"#,
    );
    assert_eq!(link_style_ids(styles), ["Hiperveza", "Seen"]);
}

/// `Hyperlink` goes in a link inside a contents field only. Measured in Word 16.118 for
/// Mac: `true` where it prints the text like the rest of the paragraph.
#[test]
fn the_link_style_goes_in_links_of_contents_only() {
    const RUN: &str =
        r#"<w:r><w:rPr><w:rStyle w:val="Hyperlink"/><w:b/></w:rPr><w:t>x</w:t></w:r>"#;
    let character = |kind: &str| format!(r#"<w:r><w:fldChar w:fldCharType="{kind}"/></w:r>"#);
    let field = |instruction: &str, result: &str| {
        format!(
            "<w:p>{}<w:r><w:instrText> {instruction} </w:instrText></w:r>{}</w:p><w:p>{result}{}</w:p>",
            character("begin"),
            character("separate"),
            character("end"),
        )
    };
    let link = format!(r#"<w:hyperlink w:anchor="_Toc1">{RUN}</w:hyperlink>"#);
    for (xml, is_plain) in [
        (field(r#"TOC \o &quot;1-3&quot; \h \z \u"#, &link), true),
        (field(r#"TOC \o "1-3""#, &link), true),
        (field(r#"TOC \h \z \c "Figure""#, &link), true),
        (field("TOC", &field(r#"HYPERLINK \l "_Toc1""#, RUN)), true),
        (field("TOC", RUN), false),
        (field(r#"INDEX \e "x""#, &link), false),
        (link.clone(), false),
        (format!("{}{link}", field("TOC", "")), false),
        (
            field("TOC", &link.replace("\"Hyperlink\"", "\"LinkChild\"")),
            false,
        ),
    ] {
        let document = format!("<w:document><w:body>{xml}</w:body></w:document>");
        let rewritten = without_link_styles(&document, &["Hyperlink".to_string()]);
        let expected = is_plain.then(|| document.replace(r#"<w:rStyle w:val="Hyperlink"/>"#, ""));
        assert_eq!(rewritten, expected, "{xml}");
    }
}
