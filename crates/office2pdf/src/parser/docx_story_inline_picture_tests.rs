//! Inline pictures in headers and footers stand in their line like letters, and the body
//! makes room for them. Every place was read from an export of Word 16.118 for Mac
//! (issue #2164).
use super::*;
use crate::render::typst_gen::TypstOutput;

const FIXTURE: &[u8] =
    include_bytes!("../../../../tests/fixtures/docx/issue-2164-header-pictures.docx");

/// Word's export rounds a line to 0.24pt.
const TOLERANCE_PT: f64 = 0.5;

struct PageInWord {
    /// Left, top and bottom of each picture.
    pictures: &'static [(f64, f64, f64)],
    /// The first letters of a line without its spaces, its baseline and its left end. Of
    /// a page that the body fills down to its footer, only the last body line.
    lines: &'static [(&'static str, f64, f64)],
}

#[rustfmt::skip]
const PAGES: &[PageInWord] = &[
    PageInWord { pictures: &[(72.0, 36.0, 96.0)], lines: &[("Textofpage1", 105.4, 72.0)] },
    PageInWord { pictures: &[(72.0, 36.0, 96.0)], lines: &[("Harbour", 96.0, 171.8), ("Textofpage2", 107.5, 72.0)] },
    PageInWord { pictures: &[(72.0, 36.0, 96.0)], lines: &[("Below", 105.4, 72.0), ("Textofpage3", 116.9, 72.0)] },
    PageInWord { pictures: &[(72.0, 36.0, 96.0)], lines: &[("Textofpage4", 107.0, 72.0)] },
    PageInWord { pictures: &[(72.0, -8.0, 52.0)], lines: &[("Textofpage5", 81.4, 72.0)] },
    PageInWord { pictures: &[(72.0, 56.0, 116.0)], lines: &[("Textofpage6", 125.3, 72.0)] },
    PageInWord { pictures: &[(72.0, 56.0, 96.0), (172.0, 36.0, 96.0)], lines: &[("Textofpage7", 105.4, 72.0)] },
    PageInWord { pictures: &[(72.0, 36.0, 76.0), (72.0, 76.0, 136.0)], lines: &[("Textofpage8", 145.4, 72.0)] },
    PageInWord { pictures: &[(72.0, 48.0, 108.0)], lines: &[("Below", 127.4, 72.0), ("Textofpage9", 138.7, 72.0)] },
    PageInWord { pictures: &[(72.0, 36.0, 96.0)], lines: &[("Harbour", 96.0, 171.8), ("Textofpage10", 110.4, 72.0)] },
    PageInWord { pictures: &[(72.0, 36.0, 96.0)], lines: &[("Textofpage11", 116.9, 72.0)] },
    PageInWord { pictures: &[(72.0, 36.0, 66.0)], lines: &[("Textofpage12", 81.4, 72.0)] },
    PageInWord { pictures: &[(72.0, 56.0, 96.0), (257.5, 46.0, 96.0), (423.0, 36.0, 96.0)], lines: &[("Textofpage13", 105.4, 72.0)] },
    PageInWord { pictures: &[(72.0, 33.1, 93.1)], lines: &[("Below", 102.5, 72.0), ("Textofpage14", 114.0, 72.0)] },
    PageInWord { pictures: &[(72.0, 33.6, 93.7)], lines: &[("Harbour", 93.6, 171.8), ("Below", 104.6, 72.0), ("Textofpage15", 116.2, 72.0)] },
    PageInWord { pictures: &[(72.0, 36.0, 96.0)], lines: &[("Below", 110.4, 72.0), ("Textofpage16", 121.9, 72.0)] },
    PageInWord { pictures: &[(72.0, 41.0, 101.0)], lines: &[("Below", 110.4, 72.0), ("Textofpage17", 121.9, 72.0)] },
    PageInWord { pictures: &[(74.8, 36.0, 96.0)], lines: &[("Textofpage18", 105.4, 72.0)] },
    PageInWord { pictures: &[(72.0, 47.5, 107.5)], lines: &[("Above", 45.4, 72.0), ("After", 116.9, 72.0), ("Textofpage19", 128.4, 72.0)] },
    PageInWord { pictures: &[(423.0, 36.0, 96.0)], lines: &[("Textofpage20", 105.4, 72.0)] },
    PageInWord { pictures: &[(72.0, 42.5, 47.5), (72.0, 59.0, 119.0)], lines: &[("Below", 56.9, 72.0), ("Textofpage21", 128.4, 72.0)] },
    PageInWord { pictures: &[(74.8, 59.0, 119.0)], lines: &[("Above", 45.4, 72.0), ("After", 139.9, 72.0), ("Below", 162.7, 72.0), ("Textofpage22", 174.2, 72.0)] },
    PageInWord { pictures: &[(72.0, 36.0, 96.0)], lines: &[("Harbourofficeo", 96.0, 171.8), ("thelastferryof", 113.3, 72.0), ("Below", 130.6, 72.0), ("Textofpage23", 141.8, 72.0)] },
    PageInWord { pictures: &[(72.0, 734.2, 794.2)], lines: &[("Line56", 713.8, 72.0)] },
    PageInWord { pictures: &[(72.0, 734.2, 794.2)], lines: &[("Line57", 81.4, 72.0), ("Line58", 92.9, 72.0), ("Line59", 104.4, 72.0), ("Line60", 115.9, 72.0)] },
    PageInWord { pictures: &[(72.0, 732.4, 792.4)], lines: &[("Line57", 725.3, 72.0), ("Harbour", 792.2, 171.8), ("Below", 803.8, 72.0)] },
    PageInWord { pictures: &[(72.0, 732.4, 792.4)], lines: &[("Line58", 81.4, 72.0), ("Line59", 92.9, 72.0), ("Line60", 104.4, 72.0), ("Harbour", 792.2, 171.8), ("Below", 803.8, 72.0)] },
];

fn output() -> TypstOutput {
    let (document, _) = DocxParser
        .parse(FIXTURE, &ConvertOptions::default())
        .unwrap();
    crate::render::typst_gen::generate_typst(&document).unwrap()
}

/// The lines of a page without their spaces, each with its baseline and left end.
fn lines_of(output: &TypstOutput, page: usize) -> Vec<(String, f64, f64)> {
    let mut runs =
        crate::render::pdf::compiled_text_runs_with_images(&output.source, &output.images, page)
            .unwrap();
    runs.retain(|run| !run.text.trim().is_empty());
    runs.sort_by(|a, b| {
        (a.baseline_pt.round(), a.left_pt)
            .partial_cmp(&(b.baseline_pt.round(), b.left_pt))
            .unwrap()
    });
    runs.chunk_by(|a, b| (a.baseline_pt - b.baseline_pt).abs() < 0.01)
        .map(|line| {
            let text: String = line.iter().map(|run| run.text.replace(' ', "")).collect();
            (text, line[0].baseline_pt, line[0].left_pt)
        })
        .collect()
}

fn is_near(value: f64, expected: f64) -> bool {
    (value - expected).abs() <= TOLERANCE_PT
}

#[test]
fn pictures_and_lines_of_headers_and_footers_stand_where_word_puts_them() {
    let output = output();
    let mut misplaced: Vec<String> = Vec::new();
    for (index, page) in PAGES.iter().enumerate() {
        let pictures =
            crate::render::pdf::compiled_image_boxes(&output.source, &output.images, index)
                .unwrap();
        let places: Vec<(f64, f64, f64)> = pictures
            .iter()
            .map(|picture| {
                let [(left, top), _, (_, bottom), _] = picture.corners;
                (left, top, bottom)
            })
            .collect();
        let pictures_fit: bool = places.len() == page.pictures.len()
            && places.iter().zip(page.pictures).all(|(place, word)| {
                is_near(place.0, word.0) && is_near(place.1, word.1) && is_near(place.2, word.2)
            });
        if !pictures_fit {
            misplaced.push(format!("page {}: pictures {places:.1?}", index + 1));
        }
        let lines = lines_of(&output, index);
        for (text, baseline_pt, left_pt) in page.lines {
            let is_there: bool = lines.iter().any(|(line, baseline, left)| {
                line.starts_with(text)
                    && is_near(*baseline, *baseline_pt)
                    && is_near(*left, *left_pt)
            });
            if !is_there {
                misplaced.push(format!("page {}: {text:?} not at {baseline_pt}", index + 1));
            }
        }
    }
    assert!(misplaced.is_empty(), "{misplaced:#?}");
}

/// The page ends above a footer with a picture: the line that would cross it is on the
/// next page.
#[test]
fn the_body_ends_above_a_footer_with_a_picture() {
    let output = output();
    for (page, last_line) in [(23, "Line56"), (25, "Line57")] {
        let lines = lines_of(&output, page);
        let last = lines
            .iter()
            .rfind(|(text, _, _)| text.starts_with("Line"))
            .map(|(text, _, _)| text.as_str());
        assert_eq!(last, Some(last_line), "page {}", page + 1);
    }
}

/// An exact line keeps its height, and only the part of the picture on it is drawn.
#[test]
fn an_exact_header_line_cuts_a_taller_picture_off() {
    let output = output();
    let pictures =
        crate::render::pdf::compiled_image_boxes(&output.source, &output.images, 4).unwrap();
    let (_, top, _, bottom) = pictures[0].clip.expect("the picture is clipped");
    assert!(is_near(top, 36.0), "{top}");
    assert!(bottom >= 51.9, "{bottom}");
}
