//! Where a line ends after a hyphen of the text, the next one starts without a second
//! hyphen in every part of a document (issue #2409). Word 16.118 for Mac.

use super::*;

const FIXTURE: &[u8] =
    include_bytes!("../../../../tests/fixtures/docx/issue-2409-hard-hyphens.docx");
const NAMESPACES: &str = r#"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape""#;
/// The places of the words of [`document`].
const PLACES: [&str; 8] = [
    "heading", "item", "cell", "box", "link", "note", "header", "footer",
];

/// The text runs of the first page: text, left edge and baseline.
fn placed_text(data: &[u8]) -> Vec<(String, f64, f64)> {
    let (document, _) = DocxParser.parse(data, &ConvertOptions::default()).unwrap();
    let source = crate::render::typst_gen::generate_typst(&document).unwrap();
    crate::render::pdf::compiled_text_runs(&source.source, 0)
        .unwrap()
        .into_iter()
        .map(|run| (run.text.trim().to_string(), run.left_pt, run.baseline_pt))
        .collect()
}

/// A word that is wider than any column of [`document`], but neither of its halves is.
fn word(place: &str) -> String {
    format!("međunarodnopravno{place}-gospodarstveno{place}")
}

fn run(place: &str) -> String {
    format!(
        r#"<w:r><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="20"/></w:rPr><w:t>{}</w:t></w:r>"#,
        word(place)
    )
}

fn paragraph(properties: &str, place: &str) -> String {
    format!("<w:p><w:pPr>{properties}</w:pPr>{}</w:p>", run(place))
}

/// A package in `language` with a word of [`PLACES`] in each of these places. The page
/// has room for 180pt of text.
fn document(language: &str) -> Vec<u8> {
    let word_type = "application/vnd.openxmlformats-officedocument.wordprocessingml";
    let relation = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    let package = "http://schemas.openxmlformats.org/package/2006";
    let parts = ["styles", "numbering", "footnotes", "header", "footer"];
    let overrides: String = parts
        .map(|part| {
            format!(
                r#"<Override PartName="/word/{part}.xml" ContentType="{word_type}.{part}+xml"/>"#
            )
        })
        .concat();
    let relationships: String = parts
        .map(|part| {
            format!(r#"<Relationship Id="{part}" Type="{relation}/{part}" Target="{part}.xml"/>"#)
        })
        .concat();

    let list = r#"<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>"#;
    let cell = format!(
        r#"<w:tbl><w:tblPr><w:tblW w:w="3600" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid><w:gridCol w:w="3600"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="3600" w:type="dxa"/></w:tcPr>{}</w:tc></w:tr></w:tbl>"#,
        paragraph("", "cell")
    );
    let text_box = format!(
        r#"<w:p><w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="2286000" cy="762000"/><wp:docPr id="1" name="Box"/><a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp><wps:cNvSpPr txBox="1"/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="2286000" cy="762000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></wps:spPr><wps:txbx><w:txbxContent>{}</w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>"#,
        paragraph("", "box")
    );
    let link = format!(
        r#"<w:p><w:hyperlink r:id="link">{}</w:hyperlink></w:p>"#,
        run("link")
    );
    let body: String = [
        paragraph(r#"<w:pStyle w:val="Heading1"/>"#, "heading"),
        paragraph(list, "item"),
        cell,
        text_box,
        link,
        r#"<w:p><w:r><w:footnoteReference w:id="1"/></w:r></w:p>"#.to_string(),
    ]
    .concat();
    let contents: [(&str, String); 9] = [
        (
            "[Content_Types].xml",
            format!(
                r#"<Types xmlns="{package}/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="{word_type}.document.main+xml"/>{overrides}</Types>"#
            ),
        ),
        (
            "_rels/.rels",
            format!(
                r#"<Relationships xmlns="{package}/relationships"><Relationship Id="rId1" Type="{relation}/officeDocument" Target="word/document.xml"/></Relationships>"#
            ),
        ),
        (
            "word/_rels/document.xml.rels",
            format!(
                r#"<Relationships xmlns="{package}/relationships">{relationships}<Relationship Id="link" Type="{relation}/hyperlink" Target="https://example.com/" TargetMode="External"/></Relationships>"#
            ),
        ),
        (
            "word/styles.xml",
            format!(
                r#"<w:styles {NAMESPACES}><w:docDefaults><w:rPrDefault><w:rPr><w:lang w:val="{language}"/></w:rPr></w:rPrDefault></w:docDefaults><w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:pPr><w:outlineLvl w:val="0"/></w:pPr></w:style></w:styles>"#
            ),
        ),
        (
            "word/numbering.xml",
            format!(
                r#"<w:numbering {NAMESPACES}><w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/><w:pPr><w:ind w:left="360" w:hanging="360"/></w:pPr></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>"#
            ),
        ),
        (
            "word/footnotes.xml",
            format!(
                r#"<w:footnotes {NAMESPACES}><w:footnote w:type="separator" w:id="0"><w:p><w:r><w:separator/></w:r></w:p></w:footnote><w:footnote w:id="1">{}</w:footnote></w:footnotes>"#,
                paragraph("", "note")
            ),
        ),
        (
            "word/header.xml",
            format!("<w:hdr {NAMESPACES}>{}</w:hdr>", paragraph("", "header")),
        ),
        (
            "word/footer.xml",
            format!("<w:ftr {NAMESPACES}>{}</w:ftr>", paragraph("", "footer")),
        ),
        (
            "word/document.xml",
            format!(
                r#"<w:document {NAMESPACES}><w:body>{body}<w:sectPr><w:headerReference w:type="default" r:id="header"/><w:footerReference w:type="default" r:id="footer"/><w:pgSz w:w="4800" w:h="16838"/><w:pgMar w:top="1440" w:right="600" w:bottom="1440" w:left="600" w:header="720" w:footer="720"/></w:sectPr></w:body></w:document>"#
            ),
        ),
    ];
    let mut zip = zip::ZipWriter::new(Cursor::new(Vec::new()));
    for (name, content) in contents {
        zip.start_file(name, zip::write::SimpleFileOptions::default())
            .unwrap();
        std::io::Write::write_all(&mut zip, content.as_bytes()).unwrap();
    }
    zip.finish().unwrap().into_inner()
}

#[test]
fn no_part_of_a_document_repeats_a_hyphen() {
    let text = placed_text(&document("hr-HR"));
    for place in PLACES {
        let word: String = word(place);
        let (first, second) = word.split_once('-').unwrap();
        assert!(
            text.iter().any(|(text, ..)| *text == format!("{first}-")),
            "a line of the {place} ends after the hyphen: {text:?}"
        );
        assert!(
            text.iter().any(|(text, ..)| text == second),
            "the next line of the {place} has no hyphen: {text:?}"
        );
    }
    assert_eq!(text, placed_text(&document("en-US")));
}

/// Seven languages, a heading, a list, a table, and justified and centred text.
#[test]
fn no_line_of_the_fixture_starts_with_a_hyphen() {
    let text = placed_text(FIXTURE);
    let ends: usize = text.iter().filter(|(text, ..)| text.ends_with('-')).count();
    assert!(ends >= 10, "lines end after a hyphen: {text:?}");
    let starts: Vec<&str> = text
        .iter()
        .map(|(text, ..)| text.as_str())
        .filter(|text| text.starts_with('-'))
        .collect();
    assert_eq!(starts, Vec::<&str>::new());
}
