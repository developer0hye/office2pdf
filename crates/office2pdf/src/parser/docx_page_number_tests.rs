//! The page numbers and page counts headers and footers print where a section
//! restarts its numbers (`w:pgNumType`), compared with Word for Mac 16.118.1
//! (issues #2912 and #2913).

use super::*;

pub(super) const NAMESPACES: &str = r#"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships""#;
pub(super) const PAGE_BREAK: &str = r#"<w:p><w:r><w:br w:type="page"/></w:r></w:p>"#;

pub(super) fn text(text: &str) -> String {
    format!(r#"<w:p><w:r><w:t>{text}</w:t></w:r></w:p>"#)
}

pub(super) fn field(code: &str) -> String {
    format!(
        r#"<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> {code} </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>?</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>"#
    )
}

/// `PAGE/NUMPAGES`, after `label`.
fn page_line(label: &str) -> String {
    format!(
        r#"<w:p><w:r><w:t>{label}</w:t></w:r>{}<w:r><w:t>/</w:t></w:r>{}</w:p>"#,
        field("PAGE"),
        field("NUMPAGES")
    )
}

/// The properties of a section of type `start`, with `numbering` as the
/// attributes of its `w:pgNumType`.
fn section(start: &str, numbering: &str, references: &str) -> String {
    let numbering: String = if numbering.is_empty() {
        String::new()
    } else {
        format!("<w:pgNumType {numbering}/>")
    };
    format!(
        r#"<w:sectPr>{references}<w:type w:val="{start}"/><w:pgSz w:w="11906" w:h="8000"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="708" w:footer="708" w:gutter="0"/>{numbering}</w:sectPr>"#
    )
}

/// A document of two sections, each given as its type, `w:pgNumType`
/// attributes and number of pages. Both print the header `H` and the footer
/// `F`; `in_table` puts the header's fields in a table.
fn two_sections(
    first: (&str, &str, usize),
    second: (&str, &str, usize),
    in_table: bool,
) -> Vec<u8> {
    const REFERENCES: &str = r#"<w:headerReference w:type="default" r:id="rId1"/><w:footerReference w:type="default" r:id="rId2"/>"#;
    let pages = |label: &str, count: usize| -> String {
        (1..=count)
            .map(|page| text(&format!("{label}{page}")))
            .collect::<Vec<_>>()
            .join(PAGE_BREAK)
    };
    let mark: String = format!(
        "<w:p><w:pPr>{}</w:pPr></w:p>",
        section(first.0, first.1, REFERENCES)
    );
    let document: String = format!(
        "<w:document {NAMESPACES}><w:body>{}{mark}{}{}</w:body></w:document>",
        pages("a", first.2),
        pages("b", second.2),
        section(second.0, second.1, "")
    );
    let header_line: String = if in_table {
        format!(
            r#"<w:tbl><w:tblPr><w:tblW w:w="9000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="9000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="9000" w:type="dxa"/></w:tcPr>{}</w:tc></w:tr></w:tbl><w:p/>"#,
            page_line("H")
        )
    } else {
        page_line("H")
    };
    let header: String = format!("<w:hdr {NAMESPACES}>{header_line}</w:hdr>");
    let footer: String = format!("<w:ftr {NAMESPACES}>{}</w:ftr>", page_line("F"));
    const RELATIONSHIPS: &str =
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    let relationships: String = format!(
        r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{RELATIONSHIPS}/header" Target="header1.xml"/><Relationship Id="rId2" Type="{RELATIONSHIPS}/footer" Target="footer1.xml"/></Relationships>"#
    );
    let mut zip = zip::ZipWriter::new(Cursor::new(Vec::new()));
    for (name, content) in [
        (
            "[Content_Types].xml",
            r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/><Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/></Types>"#,
        ),
        (
            "_rels/.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>"#,
        ),
        ("word/_rels/document.xml.rels", relationships.as_str()),
        ("word/document.xml", document.as_str()),
        ("word/header1.xml", header.as_str()),
        ("word/footer1.xml", footer.as_str()),
    ] {
        zip.start_file(name, zip::write::SimpleFileOptions::default())
            .unwrap();
        std::io::Write::write_all(&mut zip, content.as_bytes()).unwrap();
    }
    zip.finish().unwrap().into_inner()
}

/// The text of each page, without spaces, from the top down.
pub(super) fn page_texts(data: &[u8], page_count: usize) -> Vec<String> {
    let (document, _warnings) = DocxParser
        .parse(data, &ConvertOptions::default())
        .expect("document parses");
    let source: String = crate::render::typst_gen::generate_typst(&document)
        .expect("codegen succeeds")
        .source;
    (0..page_count)
        .map(|page| {
            let mut runs = crate::render::pdf::compiled_text_runs(&source, page).unwrap();
            runs.sort_by(|a, b| {
                (a.baseline_pt, a.left_pt)
                    .partial_cmp(&(b.baseline_pt, b.left_pt))
                    .unwrap()
            });
            runs.iter()
                .map(|run| run.text.trim())
                .collect::<Vec<_>>()
                .concat()
        })
        .collect()
}

/// The two sections and each page's text in Word.
type Case = (
    (&'static str, &'static str, usize),
    (&'static str, &'static str, usize),
    &'static [&'static str],
);

#[test]
fn headers_and_footers_print_the_number_of_a_restarted_page() {
    let cases: [Case; 9] = [
        // A section that restarts, at, below and above the number it would have.
        (
            ("nextPage", "", 1),
            ("nextPage", r#"w:start="1""#, 2),
            &["H1/3a1F1/3", "H1/3b1F1/3", "H2/3b2F2/3"],
        ),
        (
            ("nextPage", "", 2),
            ("nextPage", r#"w:start="1""#, 2),
            &["H1/4a1F1/4", "H2/4a2F2/4", "H1/4b1F1/4", "H2/4b2F2/4"],
        ),
        (
            ("nextPage", "", 1),
            ("nextPage", r#"w:start="4""#, 2),
            &["H1/3a1F1/3", "H4/3b1F4/3", "H5/3b2F5/3"],
        ),
        // The first section of the document, also from 0.
        (
            ("nextPage", r#"w:start="2""#, 2),
            ("nextPage", "", 1),
            &["H2/3a1F2/3", "H3/3a2F3/3", "H4/3b1F4/3"],
        ),
        (
            ("nextPage", r#"w:start="0""#, 1),
            ("nextPage", "", 1),
            &["H0/2a1F0/2", "H1/2b1F1/2"],
        ),
        // A continuous section's restart shows from the next page on.
        (
            ("nextPage", "", 1),
            ("continuous", r#"w:start="1""#, 2),
            &["H1/2a1b1F1/2", "H2/2b2F2/2"],
        ),
        (
            ("nextPage", "", 1),
            ("continuous", r#"w:start="2""#, 2),
            &["H1/2a1b1F1/2", "H3/2b2F3/2"],
        ),
        // A section that states no format counts in decimal.
        (
            ("nextPage", r#"w:fmt="lowerRoman""#, 2),
            ("nextPage", "", 1),
            &["Hi/3a1Fi/3", "Hii/3a2Fii/3", "H3/3b1F3/3"],
        ),
        (
            ("nextPage", r#"w:fmt="lowerRoman""#, 2),
            ("nextPage", r#"w:start="1""#, 1),
            &["Hi/3a1Fi/3", "Hii/3a2Fii/3", "H1/3b1F1/3"],
        ),
    ];
    for (first, second, expected) in cases {
        for in_table in [false, true] {
            assert_eq!(
                page_texts(&two_sections(first, second, in_table), expected.len()),
                expected,
                "{first:?} then {second:?}, header fields in a table: {in_table}"
            );
        }
    }
}

/// Without a restart, the fields read Typst's own page counter.
#[test]
fn a_document_that_restarts_nothing_has_no_page_number_helper() {
    let source = |numbering: &'static str| -> String {
        let data: Vec<u8> = two_sections(("nextPage", "", 1), ("nextPage", numbering, 1), false);
        let (document, _warnings) = DocxParser
            .parse(&data, &ConvertOptions::default())
            .expect("document parses");
        crate::render::typst_gen::generate_typst(&document)
            .expect("codegen succeeds")
            .source
    };
    assert!(source(r#"w:start="1""#).contains("o2p-page-number"));
    let plain: String = source(r#"w:fmt="lowerRoman""#);
    assert!(!plain.contains("o2p-page-number"), "{plain}");
    assert!(plain.contains(r#"counter(page).display("i")"#), "{plain}");
}
