use super::with_word_defaults;
use crate::ir::Page;
use crate::parser::docx_math::tests::{package, parse};

/// The page size and margins (top, right, bottom, left, header) of each section of a
/// document whose body is `body`, in points.
fn page_setups(body: &str) -> Vec<([f64; 2], [f64; 5])> {
    let header = "<w:p><w:r><w:t>Header</w:t></w:r></w:p>";
    parse(&package(body, &[("header1", "header", "w:hdr", header)]))
        .pages
        .iter()
        .map(|page| match page {
            Page::Flow(page) | Page::FlowContinuous(page) => {
                let header_pt: Option<f64> = page
                    .header
                    .as_ref()
                    .and_then(|header| header.distance_from_edge);
                let margins = &page.margins;
                (
                    [page.size.width, page.size.height],
                    [
                        margins.top,
                        margins.right,
                        margins.bottom,
                        margins.left,
                        header_pt.unwrap_or(f64::NAN),
                    ],
                )
            }
            _ => panic!("a DOCX section is a flow page"),
        })
        .collect()
}

const REFERENCE: &str = r#"<w:headerReference w:type="default" r:id="header1"/>"#;
const LETTER: [f64; 2] = [612.0, 792.0];

/// What Word 16.118.1 for Mac prints for these sections, except for a top margin that is
/// not stated: on a system set to Korea it is 85pt there.
#[test]
fn a_section_takes_from_word_what_it_does_not_state() {
    let cases: [(&str, [f64; 2], [f64; 5]); 6] = [
        ("", LETTER, [72.0, 72.0, 72.0, 72.0, 36.0]),
        (
            r#"<w:pgSz w:w="11900" w:h="16840"/>"#,
            [595.0, 842.0],
            [72.0, 72.0, 72.0, 72.0, 36.0],
        ),
        (
            r#"<w:pgMar w:top="1000" w:right="1000" w:bottom="1000" w:left="1000" w:header="400" w:footer="400"/>"#,
            LETTER,
            [50.0, 50.0, 50.0, 50.0, 20.0],
        ),
        (
            r#"<w:pgSz w:w="11900" w:h="16840"/><w:pgMar w:left="2000"/>"#,
            [595.0, 842.0],
            [72.0, 72.0, 72.0, 100.0, 36.0],
        ),
        (
            r#"<w:pgSz w:w="8000"/><w:pgMar w:top="2000" w:right="2000" w:bottom="2000" w:left="2000"/>"#,
            [400.0, 792.0],
            [100.0, 100.0, 100.0, 100.0, 36.0],
        ),
        (
            r#"<w:pgSz w:orient="landscape"/>"#,
            LETTER,
            [72.0, 72.0, 72.0, 72.0, 36.0],
        ),
    ];
    for (stated, size, margins) in cases {
        let body = format!(
            "<w:p><w:r><w:t>Text</w:t></w:r></w:p><w:sectPr>{REFERENCE}{stated}</w:sectPr>"
        );
        assert_eq!(page_setups(&body), [(size, margins)], "{stated}");
    }
}

#[test]
fn a_document_without_a_section_is_a_letter_page() {
    for section in ["", "<w:sectPr/>"] {
        let body = format!("<w:p><w:r><w:t>Text</w:t></w:r></w:p>{section}");
        let setups = page_setups(&body);
        assert_eq!(setups.len(), 1, "{section}");
        assert_eq!(setups[0].0, LETTER, "{section}");
        assert_eq!(setups[0].1[..4], [72.0; 4], "{section}");
    }
}

/// Each section has its own page setup, also the last one that only the body implies.
#[test]
fn the_sections_of_a_document_do_not_share_what_they_state() {
    let body = r#"<w:p><w:pPr><w:sectPr><w:pgSz w:w="11900" w:h="16840"/></w:sectPr></w:pPr></w:p><w:p><w:pPr><w:sectPr><w:pgMar w:left="2000"/></w:sectPr></w:pPr></w:p><w:p><w:r><w:t>Text</w:t></w:r></w:p>"#;
    let setups: Vec<([f64; 2], f64)> = page_setups(body)
        .iter()
        .map(|(size, margins)| (*size, margins[3]))
        .collect();
    assert_eq!(
        setups,
        [([595.0, 842.0], 72.0), (LETTER, 100.0), (LETTER, 72.0)]
    );
}

#[test]
fn a_section_that_states_everything_is_left_alone() {
    let stated = r#"<w:pgSz w:w="11900" w:h="16840"/><w:pgMar w:top="1" w:right="2" w:bottom="3" w:left="4" w:header="5" w:footer="6"/>"#;
    let part = |section: &str| format!("<w:document><w:body><w:p/>{section}</w:body></w:document>");
    assert_eq!(
        with_word_defaults(&part(&format!("<w:sectPr>{stated}</w:sectPr>"))),
        None
    );
    // The section that a tracked change replaced is not this one.
    let changed = format!(
        r#"<w:sectPr>{stated}<w:sectPrChange w:id="1"><w:sectPr><w:cols/></w:sectPr></w:sectPrChange></w:sectPr>"#
    );
    assert_eq!(with_word_defaults(&part(&changed)), None);
    assert_eq!(with_word_defaults("<w:document><w:body>"), None);
}

#[test]
fn the_prefix_and_the_byte_order_mark_of_the_part_stay() {
    let part = "\u{FEFF}<x:document><x:body><x:sectPr><x:pgSz x:w=\"9\" x:h=\"8\"/></x:sectPr></x:body></x:document>";
    let margins = r#"<x:pgMar x:top="1440" x:right="1440" x:bottom="1440" x:left="1440" x:header="720" x:footer="720"/>"#;
    assert_eq!(
        with_word_defaults(part),
        Some(part.replace("<x:sectPr>", &format!("<x:sectPr>{margins}")))
    );
}
