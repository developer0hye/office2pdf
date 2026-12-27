//! Which note a `w:footnoteReference` or `w:endnoteReference` prints, and
//! where (issue #2136).

use super::*;

/// A document of `body` with the footnotes and endnotes 1 to 4, "foot1" to
/// "foot4" and "end1" to "end4". Note 5 is empty, 0 is a separator, and 6 is "foot & <6>" or
/// "end & <6>".
fn document(body: &str) -> Vec<u8> {
    use std::io::Write;
    use zip::{ZipWriter, write::SimpleFileOptions};

    let word = "application/vnd.openxmlformats-officedocument.wordprocessingml";
    let relation = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    let package = "http://schemas.openxmlformats.org/package/2006";
    let namespaces = format!(
        r#"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="{relation}" xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math""#
    );
    let notes = |kind: &str| -> String {
        let notes: String = (1..=4)
            .map(|id| {
                format!(
                    r#"<w:{kind}note w:id="{id}"><w:p><w:r><w:{kind}noteRef/><w:t>{kind}{id}</w:t></w:r></w:p></w:{kind}note>"#
                )
            })
            .collect();
        format!(
            r#"<w:{kind}notes {namespaces}><w:{kind}note w:type="separator" w:id="0"><w:p><w:r><w:t>separator</w:t></w:r></w:p></w:{kind}note>{notes}<w:{kind}note w:id="5"><w:p><w:r><w:{kind}noteRef/></w:r></w:p></w:{kind}note><w:{kind}note w:id="6"><w:p><w:r><w:t>{kind} &amp; &lt;6&#62;</w:t></w:r></w:p></w:{kind}note></w:{kind}notes>"#
        )
    };
    let parts: [(&str, String); 6] = [
        (
            "[Content_Types].xml",
            format!(
                r#"<Types xmlns="{package}/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="{word}.document.main+xml"/><Override PartName="/word/footnotes.xml" ContentType="{word}.footnotes+xml"/><Override PartName="/word/endnotes.xml" ContentType="{word}.endnotes+xml"/></Types>"#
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
                r#"<Relationships xmlns="{package}/relationships"><Relationship Id="rId1" Type="{relation}/footnotes" Target="footnotes.xml"/><Relationship Id="rId2" Type="{relation}/endnotes" Target="endnotes.xml"/></Relationships>"#
            ),
        ),
        ("word/footnotes.xml", notes("foot")),
        ("word/endnotes.xml", notes("end")),
        (
            "word/document.xml",
            format!("<w:document {namespaces}><w:body>{body}<w:sectPr/></w:body></w:document>"),
        ),
    ];
    let mut zip = ZipWriter::new(Cursor::new(Vec::new()));
    for (name, content) in parts {
        zip.start_file(name, SimpleFileOptions::default()).unwrap();
        zip.write_all(content.as_bytes()).unwrap();
    }
    zip.finish().unwrap().into_inner()
}

/// The text of the paragraphs in `blocks`, each note without its number in brackets, behind
/// a mark of its own, and each equation as `(equation)` at its place.
fn text_of(blocks: &[Block]) -> String {
    let paragraph_text = |paragraph: &Paragraph| -> String {
        paragraph
            .runs
            .iter()
            .map(|run| match &run.footnote {
                Some(note) => {
                    let text: String = note.content.iter().map(|run| run.text.as_str()).collect();
                    let text: String = text.replace(NOTE_NUMBER_CHAR, "");
                    match &note.mark {
                        FootnoteMark::Custom(mark) => format!("{mark}[{text}]"),
                        _ => format!("[{text}]"),
                    }
                }
                None if run.inline_box.is_some() => "(equation)".to_string(),
                None => run.text.clone(),
            })
            .collect()
    };
    blocks
        .iter()
        .map(|block| match block {
            Block::Paragraph(paragraph) => paragraph_text(paragraph),
            Block::List(list) => list
                .items
                .iter()
                .flat_map(|item| &item.content)
                .map(paragraph_text)
                .collect(),
            Block::Table(table) => table
                .rows
                .iter()
                .flat_map(|row| &row.cells)
                .map(|cell| text_of(&cell.content))
                .collect(),
            _ => "?".to_string(),
        })
        .collect::<Vec<_>>()
        .join("|")
}

fn body_text(body: &str) -> String {
    let (document, _) = DocxParser
        .parse(&document(body), &ConvertOptions::default())
        .unwrap();
    let Page::Flow(page) = &document.pages[0] else {
        panic!("a DOCX body is a flow page");
    };
    text_of(&page.content)
}

fn text(content: &str) -> String {
    format!(r#"<w:r><w:t xml:space="preserve">{content}</w:t></w:r>"#)
}

/// A reference run as Word writes it.
fn styled(kind: &str, id: usize) -> String {
    let style: &str = if kind == "foot" {
        "Footnote"
    } else {
        "Endnote"
    };
    format!(
        r#"<w:r><w:rPr><w:rStyle w:val="{style}Reference"/></w:rPr><w:{kind}noteReference w:id="{id}"/></w:r>"#
    )
}

/// A reference run without a character style.
fn unstyled(kind: &str, id: usize) -> String {
    format!(
        r#"<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:{kind}noteReference w:id="{id}"/></w:r>"#
    )
}

fn paragraph(content: &str) -> String {
    format!("<w:p>{content}</w:p>")
}

/// Native Word: a reference prints its note whatever the style of its run.
#[test]
fn a_reference_without_a_style_prints_its_note() {
    for (content, expected) in [
        (text("a") + &unstyled("foot", 1) + &text("b"), "a[foot1]b"),
        (text("a") + &unstyled("end", 3) + &text("b"), "a[end3]b"),
        (text("a") + &styled("foot", 2) + &text("b"), "a[foot2]b"),
        (
            text("a") + r#"<w:r><w:footnoteReference w:id="1"/></w:r>"#,
            "a[foot1]",
        ),
        (unstyled("foot", 1) + &unstyled("foot", 2), "[foot1][foot2]"),
        // A reference beside text of its own run.
        (
            r#"<w:r><w:t>a</w:t><w:footnoteReference w:id="1"/></w:r>"#.into(),
            "a[foot1]",
        ),
        (
            r#"<w:r><w:footnoteReference w:id="1"/><w:t>a</w:t></w:r>"#.into(),
            "[foot1]a",
        ),
        (
            r#"<w:r><w:t xml:space="preserve">a </w:t><w:footnoteReference w:id="1"/><w:t xml:space="preserve"> b</w:t><w:endnoteReference w:id="2"/><w:t>c</w:t></w:r>"#.into(),
            "a [foot1] b[end2]c",
        ),
        // Tabs and line breaks count for the place of a reference.
        (
            r#"<w:r><w:t>a</w:t><w:tab/><w:footnoteReference w:id="1"/><w:br/><w:t>b</w:t></w:r>"#.into(),
            "a\t[foot1]\nb",
        ),
        (
            r#"<w:hyperlink w:anchor="x"><w:r><w:t>a</w:t><w:footnoteReference w:id="1"/><w:t>b</w:t></w:r></w:hyperlink>"#.into(),
            "a[foot1]b",
        ),
        (
            format!(
                r#"<w:hyperlink w:anchor="x">{}{}</w:hyperlink>"#,
                text("a"),
                unstyled("foot", 4)
            ),
            "a[foot4]",
        ),
        (
            format!(
                r#"<w:ins w:id="9" w:author="x">{}</w:ins>"#,
                unstyled("foot", 4)
            ),
            "[foot4]",
        ),
    ] {
        assert_eq!(body_text(&paragraph(&content)), expected, "{content}");
    }
    let cell = format!(
        "<w:tbl><w:tblPr/><w:tblGrid><w:gridCol/></w:tblGrid><w:tr><w:tc>{}</w:tc></w:tr></w:tbl><w:p/>",
        paragraph(&(text("a") + &unstyled("foot", 1)))
    );
    assert_eq!(body_text(&cell), "a[foot1]|");
}

/// Characters that XML writes as a reference (issue #3013).
#[test]
fn a_note_keeps_its_escaped_characters() {
    for (kind, expected) in [("foot", "a[foot & <6>]"), ("end", "a[end & <6>]")] {
        let content: String = paragraph(&(text("a") + &styled(kind, 6)));
        assert_eq!(body_text(&content), expected);
    }
}

/// Native Word: an empty note has its number at the reference and in the note
/// area. A separator is no note to reference, and the style alone is none.
#[test]
fn an_empty_note_is_a_note_and_a_separator_is_none() {
    for (content, expected) in [
        (styled("foot", 5) + &styled("foot", 1), "[][foot1]"),
        (unstyled("end", 5), "[]"),
        (
            text("a") + &styled("foot", 0) + &styled("foot", 1),
            "a[foot1]",
        ),
        (
            r#"<w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr></w:r>"#.to_string()
                + &styled("foot", 1),
            "[foot1]",
        ),
    ] {
        assert_eq!(body_text(&paragraph(&content)), expected, "{content}");
    }
}

/// The numbers and the notes of the reported file, whose references stand
/// without a style, one of them between the words of its run.
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn unstyled_references_print_their_numbers_and_notes() {
    let fixture: &[u8] =
        include_bytes!("../../../../tests/fixtures/docx/issue-2136-unstyled-note-references.docx");
    let empty_first: Vec<u8> = document(&paragraph(
        &(text("a") + &styled("foot", 5) + &text("b") + &styled("foot", 1)),
    ));
    for (data, notes) in [
        (
            fixture,
            [
                "Invoice note remains searchable.",
                "Shipment note remains searchable.",
            ]
            .as_slice(),
        ),
        (&empty_first, &["foot1"]),
    ] {
        let (document, _) = DocxParser.parse(data, &ConvertOptions::default()).unwrap();
        let source: String = crate::render::typst_gen::generate_typst(&document)
            .unwrap()
            .source;
        let runs = crate::render::pdf::compiled_text_runs(&source, 0).unwrap();
        for note in notes {
            assert!(runs.iter().any(|run| run.text.contains(note)), "{note}");
        }
        for number in ["1", "2"] {
            let count: usize = runs.iter().filter(|run| run.text == number).count();
            assert_eq!(count, 2, "{number} at the reference and at the note");
        }
    }
}

/// Every reference prints the note it names, whatever stands in front of it.
#[test]
fn a_note_keeps_its_text_behind_other_references() {
    let custom_mark =
        r#"<w:r><w:footnoteReference w:customMarkFollows="1" w:id="1"/><w:t>*</w:t></w:r>"#;
    let deleted = format!(
        r#"<w:del w:id="9" w:author="x">{}</w:del>"#,
        styled("foot", 1)
    );
    for (first, printed) in [
        (unstyled("foot", 1), "[foot1]"),
        (styled("foot", 1), "[foot1]"),
        // The note has a `w:footnoteRef`, for which Word prints the next number.
        (custom_mark.to_string(), "*[1foot1]"),
        (deleted, ""),
    ] {
        for second in [unstyled("foot", 2), styled("foot", 2)] {
            let body = paragraph(&(text("a") + &first))
                + &paragraph(&(text("b") + &second + &styled("end", 1)))
                + &paragraph(&(text("c") + &styled("foot", 3)));
            assert_eq!(
                body_text(&body),
                format!("a{printed}|b[foot2][end1]|c[foot3]"),
                "{first} {second}"
            );
        }
    }
}

/// Notes and equations keep their places beside each other, also where the
/// reference shares its run with text.
#[test]
fn notes_and_equations_share_a_paragraph() {
    let equation = "<m:oMath><m:r><m:t>x=1</m:t></m:r></m:oMath>";
    let shared_run = r#"<w:r><w:t>c</w:t><w:footnoteReference w:id="1"/><w:t>d</w:t></w:r>"#;
    let body = paragraph(
        &(text("a") + equation + shared_run + equation + &styled("foot", 2) + &text("e")),
    ) + &paragraph(&(equation.to_string() + &unstyled("end", 1) + &text("f")));
    assert_eq!(
        body_text(&body),
        "a(equation)c[foot1]d(equation)[foot2]e|(equation)[end1]f"
    );
}
