//! The weight of a heading on the page (issue #2176). Typst sets the content of a
//! heading in bold on its own, so the parsed runs alone do not show it.

use super::*;

const STYLES: &str = r#"<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:docDefaults><w:rPrDefault><w:rPr>
    <w:rFonts w:ascii="Libertinus Serif" w:hAnsi="Libertinus Serif"/><w:sz w:val="22"/>
  </w:rPr></w:rPrDefault></w:docDefaults>
  <w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>
  <w:style w:type="paragraph" w:styleId="Plain"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/>
    <w:pPr><w:outlineLvl w:val="0"/></w:pPr></w:style>
  <w:style w:type="paragraph" w:styleId="Off"><w:name w:val="heading 2"/><w:basedOn w:val="Normal"/>
    <w:pPr><w:outlineLvl w:val="1"/></w:pPr><w:rPr><w:b w:val="0"/><w:sz w:val="32"/></w:rPr></w:style>
  <w:style w:type="paragraph" w:styleId="Bold"><w:name w:val="heading 3"/><w:basedOn w:val="Normal"/>
    <w:pPr><w:outlineLvl w:val="2"/></w:pPr><w:rPr><w:b/></w:rPr></w:style>
</w:styles>"#;

fn paragraph(properties: &str, runs: &[(&str, &str)]) -> String {
    let runs: String = runs
        .iter()
        .map(|(run_properties, text)| {
            format!("<w:r><w:rPr>{run_properties}</w:rPr><w:t>{text}</w:t></w:r>")
        })
        .collect();
    format!("<w:p><w:pPr>{properties}</w:pPr>{runs}</w:p>")
}

/// The words of the first page with their weight and size.
fn words(body: &str) -> Vec<(String, u16, f64)> {
    let data = page_feature_tests::build_docx_with_raw_styles(STYLES, body);
    let (document, _) = DocxParser.parse(&data, &ConvertOptions::default()).unwrap();
    let source = crate::render::typst_gen::generate_typst(&document).unwrap();
    crate::render::pdf::compiled_text_runs(&source.source, 0)
        .unwrap()
        .iter()
        .map(|run| {
            let size = (run.font_size_pt * 100.0).round() / 100.0;
            (run.text.trim().to_string(), run.font_weight, size)
        })
        .collect()
}

#[test]
fn a_heading_is_as_bold_as_its_style_and_runs_say() {
    let bold = "<w:b/>";
    let off = r#"<w:b w:val="0"/>"#;
    let body = [
        paragraph(r#"<w:pStyle w:val="Plain"/>"#, &[("", "plain")]),
        paragraph(r#"<w:pStyle w:val="Off"/>"#, &[("", "off")]),
        paragraph(r#"<w:pStyle w:val="Bold"/>"#, &[("", "bold")]),
        paragraph(
            r#"<w:pStyle w:val="Plain"/>"#,
            &[("", "one"), (bold, "two"), ("", "three")],
        ),
        paragraph(
            r#"<w:pStyle w:val="Bold"/>"#,
            &[("", "four"), (off, "five")],
        ),
        paragraph(r#"<w:outlineLvl w:val="0"/>"#, &[("", "body")]),
    ]
    .concat();
    let expected = [
        ("plain", 400, 11.0),
        ("off", 400, 16.0),
        ("bold", 700, 11.0),
        ("one", 400, 11.0),
        ("two", 700, 11.0),
        ("three", 400, 11.0),
        ("four", 700, 11.0),
        ("five", 400, 11.0),
        ("body", 400, 11.0),
    ];
    assert_eq!(
        words(&body),
        expected.map(|(text, weight, size)| (text.to_string(), weight, size))
    );
}

/// Headings that are written in other ways than a plain line of the body.
#[test]
fn a_plain_heading_is_plain_wherever_it_stands() {
    let heading = |properties: &str| {
        paragraph(
            &format!(r#"<w:pStyle w:val="Plain"/>{properties}"#),
            &[("", "words")],
        )
    };
    let cell = format!(
        r#"<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid><w:tr><w:tc><w:tcPr/>{}</w:tc></w:tr></w:tbl><w:p/>"#,
        heading("")
    );
    let border =
        r#"<w:pBdr><w:bottom w:val="single" w:sz="4" w:space="1" w:color="auto"/></w:pBdr>"#;
    for (place, body) in [
        ("centred", heading(r#"<w:jc w:val="center"/>"#)),
        ("first line", heading(r#"<w:ind w:firstLine="480"/>"#)),
        (
            "hanging",
            heading(r#"<w:ind w:left="480" w:hanging="480"/>"#),
        ),
        ("border", heading(border)),
        (
            "shading",
            heading(r#"<w:shd w:val="clear" w:color="auto" w:fill="DDDDDD"/>"#),
        ),
        ("cell", cell),
    ] {
        assert_eq!(words(&body), [("words".to_string(), 400, 11.0)], "{place}");
    }
}
