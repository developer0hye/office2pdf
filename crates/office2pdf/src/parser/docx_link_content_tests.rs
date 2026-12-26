//! What a link (`w:hyperlink`) holds is content like any other: in headers and footers,
//! inserted with change tracking, or a picture. Compared with an export of Word 16.118.1
//! for Mac (issue #2976).

use super::*;

const FIXTURE: &[u8] =
    include_bytes!("../../../../tests/fixtures/docx/issue-2976-link-content.docx");

fn output(data: &[u8]) -> crate::render::typst_gen::TypstOutput {
    let (document, _) = DocxParser.parse(data, &ConvertOptions::default()).unwrap();
    crate::render::typst_gen::generate_typst(&document).unwrap()
}

/// The text of the lines on the page, from top to bottom.
fn lines(data: &[u8]) -> Vec<String> {
    let output = output(data);
    let mut runs =
        crate::render::pdf::compiled_text_runs_with_images(&output.source, &output.images, 0)
            .unwrap();
    runs.sort_by(|a, b| {
        (a.baseline_pt.round(), a.left_pt)
            .partial_cmp(&(b.baseline_pt.round(), b.left_pt))
            .unwrap()
    });
    runs.chunk_by(|a, b| a.baseline_pt.round() == b.baseline_pt.round())
        .map(|line| line.iter().map(|run| run.text.as_str()).collect::<String>())
        .collect()
}

#[test]
fn text_of_links_is_shown_in_headers_and_footers_and_where_it_was_inserted() {
    let lines = lines(FIXTURE);
    for expected in [
        "Harbour office, see the tide table for times.",
        "Boats moor at the north pier and the quay until Monday.",
        "Write to the harbour master on page 1.",
    ] {
        assert!(
            lines.iter().any(|line| line.trim() == expected),
            "no {expected:?} in {lines:#?}"
        );
    }
}

/// The entries of a table of contents are links as well. A field whose result is stored
/// shows that result, and no computed list on top of it (issue #2399).
#[test]
fn a_table_of_contents_with_linked_entries_is_shown_once() {
    let lines = lines(FIXTURE);
    let start: usize = lines
        .iter()
        .position(|line| line.starts_with("The harbour master signs"))
        .unwrap();
    let after: Vec<String> = lines[start + 1..start + 6]
        .iter()
        .map(|line| line.split_whitespace().collect::<Vec<_>>().join(" "))
        .collect();
    assert_eq!(
        after,
        [
            "Tides1",
            "Pilots1",
            "Night berths1",
            "Tides",
            "High water is at noon."
        ]
    );
}

/// One picture stands between words, the other alone in its paragraph.
#[test]
fn pictures_in_links_stand_where_word_puts_them() {
    let output = output(FIXTURE);
    let pictures =
        crate::render::pdf::compiled_image_boxes(&output.source, &output.images, 0).unwrap();
    let corners: Vec<(f64, f64)> = pictures.iter().map(|picture| picture.corners[0]).collect();
    let expected = [(113.1, 111.0), (72.0, 161.1)];
    assert!(
        corners.len() == expected.len()
            && corners
                .iter()
                .zip(expected)
                .all(|(got, word)| (got.0 - word.0).abs() < 0.5 && (got.1 - word.1).abs() < 0.5),
        "{corners:?}, Word {expected:?}"
    );
}

/// A picture in a link has its own crop, and does not shift the crops of the pictures after
/// it.
#[test]
fn pictures_in_and_after_links_keep_their_own_crop() {
    let document_xml = part("word/document.xml");
    let start: usize = document_xml.find("<w:drawing>").unwrap();
    let end: usize = start + document_xml[start..].find("</w:drawing>").unwrap();
    let drawing = &document_xml[start..end + "</w:drawing>".len()];
    let cropped = |left: u32| {
        format!(
            "<w:r>{}</w:r>",
            drawing.replace(
                "<a:stretch>",
                &format!("<a:srcRect l=\"{left}\"/><a:stretch>")
            )
        )
    };
    let paragraph = format!(
        "<w:p><w:hyperlink r:id=\"rId1\">{}</w:hyperlink>{}</w:p>",
        cropped(12_500),
        cropped(25_000)
    );
    let mut data = FIXTURE.to_vec();
    for (name, close) in [
        ("word/document.xml", "<w:sectPr"),
        ("word/header1.xml", "</w:hdr>"),
        ("word/footer1.xml", "</w:ftr>"),
    ] {
        data = rewrite_docx_part(&data, name, |xml| {
            assert!(xml.contains(close));
            xml.replacen(close, &format!("{paragraph}{close}"), 1)
        });
    }
    let (document, _) = DocxParser.parse(&data, &ConvertOptions::default()).unwrap();
    let Page::Flow(page) = &document.pages[0] else {
        panic!("flow page")
    };
    let body: Vec<Option<f64>> = page
        .content
        .iter()
        .flat_map(pictures_of)
        .map(|picture| picture.crop.map(|crop| crop.left))
        .collect();
    assert_eq!(body, [None, None, Some(0.125), Some(0.25)]);
    for story in [page.header.as_ref().unwrap(), page.footer.as_ref().unwrap()] {
        let crops: Vec<Option<f64>> = story
            .paragraphs
            .iter()
            .flat_map(|paragraph| &paragraph.elements)
            .filter_map(|element| match element {
                HFInline::Image(picture) => Some(picture.crop.map(|crop| crop.left)),
                _ => None,
            })
            .collect();
        assert_eq!(crops, [Some(0.125), Some(0.25)]);
    }
}

fn part(name: &str) -> String {
    let mut archive = zip::ZipArchive::new(Cursor::new(FIXTURE)).unwrap();
    let mut xml = String::new();
    std::io::Read::read_to_string(&mut archive.by_name(name).unwrap(), &mut xml).unwrap();
    xml
}

fn pictures_of(block: &Block) -> Vec<&crate::ir::ImageData> {
    match block {
        Block::Image(picture) => vec![picture],
        Block::InlineImages(pictures) => pictures.iter().collect(),
        Block::Paragraph(paragraph) => paragraph
            .runs
            .iter()
            .filter_map(|run| run.inline_box.as_deref())
            .flat_map(|inline_box| inline_box.content.iter().flat_map(pictures_of))
            .collect(),
        _ => Vec::new(),
    }
}

/// A field whose result has no text shows computed contents. White space between the
/// paragraphs is not text, also after an empty `w:t`.
#[test]
fn a_table_of_contents_without_stored_text_is_computed() {
    let data = rewrite_docx_part(FIXTURE, "word/document.xml", |xml| {
        let separate = "<w:r><w:fldChar w:fldCharType=\"separate\"/></w:r>";
        let result: usize = xml.find(separate).unwrap() + separate.len();
        let first_heading: usize = xml
            .find("<w:p><w:pPr><w:pStyle w:val=\"Heading1\"/>")
            .unwrap();
        format!(
            "{}<w:r><w:t/></w:r></w:p>\n<w:p><w:r><w:fldChar w:fldCharType=\"end\"/></w:r></w:p>{}",
            &xml[..result],
            &xml[first_heading..]
        )
    });
    let lines = lines(&data);
    let entries_and_heading: usize = lines
        .iter()
        .filter(|line| line.starts_with("Night berths"))
        .count();
    assert_eq!(entries_and_heading, 2, "{lines:#?}");
}
