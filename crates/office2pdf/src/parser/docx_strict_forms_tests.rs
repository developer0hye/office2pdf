use std::collections::HashMap;
use std::io::Read;

use super::with_transitional_types;
use crate::parser::docx_math::tests::parse;
use crate::parser::{open_zip, replace_zip_parts};

/// The namespaces and relationship types of a Transitional package, and those of a Strict one.
const STRICT_NAMES: [(&str, &str); 2] = [
    (
        "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
        "http://purl.oclc.org/ooxml/wordprocessingml/main",
    ),
    (
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
        "http://purl.oclc.org/ooxml/officeDocument/relationships",
    ),
];

/// The package `data` with the first string of each pair replaced by the second one.
fn replaced(data: &[u8], pairs: &[(&str, &str)]) -> Vec<u8> {
    let mut archive = open_zip(data).unwrap();
    let mut parts: HashMap<String, Vec<u8>> = HashMap::new();
    for index in 0..archive.len() {
        let mut entry = archive.by_index(index).unwrap();
        let name: String = entry.name().unwrap().into_owned();
        if name.ends_with(".xml") || name.ends_with(".rels") {
            let mut xml = String::new();
            entry.read_to_string(&mut xml).unwrap();
            for (from, to) in pairs {
                xml = xml.replace(from, to);
            }
            parts.insert(name, xml.into_bytes());
        }
    }
    replace_zip_parts(&mut archive, &parts).unwrap()
}

fn typst(data: &[u8]) -> String {
    crate::render::typst_gen::generate_typst(&parse(data))
        .unwrap()
        .source
}

/// A page with everything that is found through a relationship: styles, numbering, a header
/// and a footer, a picture in the body and in the header, and a link.
fn package_of_many_parts() -> Vec<u8> {
    use docx_rs::*;

    let text = |text: &str| Run::new().add_text(text);
    // A bitmap of one pixel.
    let mut bitmap: [u8; 58] = [0; 58];
    bitmap[..2].copy_from_slice(b"BM");
    for (at, value) in [
        (2, 58),
        (10, 54),
        (14, 40),
        (18, 1),
        (22, 1),
        (26, 1),
        (28, 24),
    ] {
        bitmap[at] = value;
    }
    let picture = || Run::new().add_image(Pic::new(&bitmap).size(95_250, 95_250));
    let item = |words: &str| {
        Paragraph::new()
            .add_run(text(words))
            .numbering(NumberingId::new(1), IndentLevel::new(0))
    };
    let level = Level::new(
        0,
        Start::new(3),
        NumberFormat::new("upperRoman"),
        LevelText::new("%1)"),
        LevelJc::new("left"),
    );
    let styles = Styles::new()
        .default_fonts(RunFonts::new().ascii("Georgia").hi_ansi("Georgia"))
        .default_size(26)
        .add_style(
            Style::new("Caption", StyleType::Paragraph)
                .name("Caption")
                .bold()
                .size(18),
        );
    let header = Paragraph::new().add_run(text("Report header"));
    let footer = Paragraph::new().add_run(text("Report footer"));
    // The target is what the type of a relationship can be, too.
    let link = Hyperlink::new(
        "http://purl.oclc.org/ooxml/officeDocument/relationships/styles",
        HyperlinkType::External,
    );
    let docx = Docx::new()
        .styles(styles)
        .add_abstract_numbering(AbstractNumbering::new(0).add_level(level))
        .add_numbering(Numbering::new(1, 0))
        .header(Header::new().add_paragraph(header.add_run(picture())))
        .footer(Footer::new().add_paragraph(footer))
        .add_paragraph(item("First item"))
        .add_paragraph(item("Second item"))
        .add_paragraph(
            Paragraph::new()
                .style("Caption")
                .add_run(text("Figure "))
                .add_run(picture())
                .add_hyperlink(link.add_run(text("Schema"))),
        );
    let mut cursor = std::io::Cursor::new(Vec::new());
    docx.build().pack(&mut cursor).unwrap();
    cursor.into_inner()
}

#[test]
fn a_strict_package_reads_like_its_transitional_twin() {
    let package: Vec<u8> = package_of_many_parts();
    let expected: String = typst(&package);
    for needle in [
        "Georgia",
        "start: 3",
        "Report header",
        "Report footer",
        "officeDocument/relationships/styles",
    ] {
        assert!(expected.contains(needle), "{needle} is not in {expected}");
    }
    assert_eq!(expected.matches("image(").count(), 2, "{expected}");

    assert_eq!(typst(&replaced(&package, &STRICT_NAMES)), expected);
}

#[test]
fn only_the_types_of_relationships_are_renamed() {
    const STRICT: &str = "http://purl.oclc.org/ooxml/officeDocument/relationships";
    const TRANSITIONAL: &str =
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    let part = |types: &str| {
        format!(
            "\u{FEFF}<Relationships><Relationship Id=\"a\" Type=\"{types}/styles\" Target=\"styles.xml\"/>\
             <Relationship Type = '{types}/hyperlink' Id='b' Target='{STRICT}/styles'/></Relationships>"
        )
    };
    assert_eq!(
        with_transitional_types(&part(STRICT)),
        Some(part(TRANSITIONAL))
    );
    assert_eq!(with_transitional_types(&part(TRANSITIONAL)), None);
}

/// The font and the size of the text of this package are in the theme and the styles.
#[test]
fn the_text_of_a_strict_document_has_the_font_of_its_styles() {
    let source: String = typst(include_bytes!(
        "../../../../tests/fixtures/docx/libreoffice/tdf79272_strictDxa.docx"
    ));
    assert!(source.contains("Calibri"), "{source}");
    assert!(source.contains("size: 11pt"), "{source}");
}
