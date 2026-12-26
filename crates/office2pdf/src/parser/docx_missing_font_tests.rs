//! The font table of a package on its way to the drawn text (issue #2363).

use super::*;
use crate::ir::DeclaredFontClass;

const NAMESPACE: &str = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

/// A document with `body` whose font table has `entries`.
fn package(body: &str, entries: &str) -> Vec<u8> {
    let document: String =
        format!(r#"<w:document xmlns:w="{NAMESPACE}"><w:body>{body}</w:body></w:document>"#);
    let styles: String = format!(r#"<w:styles xmlns:w="{NAMESPACE}"/>"#);
    let data: Vec<u8> = build_docx_with_styles_xml(&document, &styles);
    let mut zip = zip::ZipWriter::new_append(Cursor::new(data)).unwrap();
    zip.start_file(
        "word/fontTable.xml",
        zip::write::SimpleFileOptions::default(),
    )
    .unwrap();
    std::io::Write::write_all(
        &mut zip,
        format!(r#"<w:fonts xmlns:w="{NAMESPACE}">{entries}</w:fonts>"#).as_bytes(),
    )
    .unwrap();
    zip.finish().unwrap().into_inner()
}

const FONT_TABLE: &str = r#"<w:font w:name="Zq Text"><w:charset w:val="00"/><w:family w:val="swiss"/></w:font><w:font w:name="Zq Book"><w:altName w:val="Georgia"/><w:family w:val="roman"/></w:font>"#;

#[test]
fn the_font_table_reaches_the_styles_of_the_document() {
    let data: Vec<u8> = package("<w:p/>", FONT_TABLE);
    let (document, _) = DocxParser.parse(&data, &ConvertOptions::default()).unwrap();
    let styles = &document.styles;
    assert_eq!(
        styles.declared_font_classes,
        [
            ("zq text".to_string(), DeclaredFontClass::SansSerif),
            ("zq book".to_string(), DeclaredFontClass::Serif)
        ]
        .into()
    );
    assert_eq!(
        styles.alternate_font_names,
        [("zq book".to_string(), "Georgia".to_string())].into()
    );
}

/// Native Word: text in a font the host lacks has the lines of the font that stands in
/// for it: Cambria, Calibri or the alternate name.
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn a_missing_font_has_the_lines_of_its_stand_in() {
    let paragraph = |font: &str| {
        let line = |text: &str| {
            format!(
                r#"<w:r><w:rPr><w:rFonts w:ascii="{font}" w:hAnsi="{font}"/><w:sz w:val="48"/></w:rPr><w:t>{text}</w:t></w:r>"#
            )
        };
        format!(
            "<w:p>{}<w:r><w:br/></w:r>{}</w:p>",
            line("one"),
            line("two")
        )
    };
    let line_pitch_pt = |font: &str| -> f64 {
        let data: Vec<u8> = package(&paragraph(font), FONT_TABLE);
        let (document, _) = DocxParser.parse(&data, &ConvertOptions::default()).unwrap();
        let source: String = crate::render::typst_gen::generate_typst(&document)
            .unwrap()
            .source;
        let runs = crate::render::pdf::compiled_text_runs(&source, 0).unwrap();
        let baseline = |text: &str| -> f64 {
            runs.iter()
                .find(|run| run.text.trim() == text)
                .unwrap_or_else(|| panic!("{text} is not drawn in {font}"))
                .baseline_pt
        };
        baseline("two") - baseline("one")
    };
    let context = crate::render::font_context::resolve_font_search_context(&[]);
    for (missing, stand_in) in [
        ("Zq Unlisted", "Cambria"),
        ("Zq Text", "Calibri"),
        ("Zq Book", "Georgia"),
    ] {
        // Without the face itself there is nothing to compare with.
        if !context.has_family(stand_in) {
            continue;
        }
        let (actual, expected) = (line_pitch_pt(missing), line_pitch_pt(stand_in));
        assert!(
            (actual - expected).abs() < 0.01,
            "{missing}: {actual}pt, {stand_in}: {expected}pt"
        );
    }
}
