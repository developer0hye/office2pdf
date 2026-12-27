//! Where inline pictures stand on their lines, compared with the pages that Word 16.118.1
//! for Mac prints from the same files.

use super::*;

macro_rules! fixture {
    ($name:literal) => {
        include_bytes!(concat!("../../../../tests/fixtures/docx/", $name))
    };
}

/// The lines of text and the pictures of a page.
struct Page {
    /// The text that starts each line or continues it behind a picture, with its baseline.
    texts: Vec<(String, f64)>,
    /// The left edge and the bottom of each picture, line by line.
    pictures: Vec<(f64, f64)>,
}

impl Page {
    fn of(fixture: &[u8], index: usize) -> Self {
        let (document, _) = DocxParser
            .parse(fixture, &ConvertOptions::default())
            .unwrap();
        let output = crate::render::typst_gen::generate_typst(&document).unwrap();
        let texts = crate::render::pdf::compiled_text_runs_with_images(
            &output.source,
            &output.images,
            index,
        )
        .unwrap()
        .into_iter()
        .map(|run| (run.text, run.baseline_pt))
        .collect();
        let mut pictures: Vec<(f64, f64)> =
            crate::render::pdf::compiled_image_boxes(&output.source, &output.images, index)
                .unwrap()
                .iter()
                .map(|picture| (picture.corners[0].0, picture.corners[2].1))
                .collect();
        pictures.sort_by(|one, other| {
            (one.1.round(), one.0)
                .partial_cmp(&(other.1.round(), other.0))
                .unwrap()
        });
        Self { texts, pictures }
    }

    fn baseline_pt(&self, start: &str) -> f64 {
        self.texts
            .iter()
            .find(|(text, _)| text.trim_start().starts_with(start))
            .unwrap_or_else(|| panic!("no line {start:?} in {:?}", self.texts))
            .1
    }

    /// Hold the page to what Word prints: the pictures, and what stands `Under` what. Texts
    /// are given by their start and pictures by their number.
    fn assert_as_in_word(&self, lefts_pt: &[f64], distances_pt: &[(Mark, Mark, f64)]) {
        assert_eq!(self.pictures.len(), lefts_pt.len(), "{:?}", self.pictures);
        for (number, (left_pt, word_pt)) in self.pictures.iter().zip(lefts_pt).enumerate() {
            assert!(
                (left_pt.0 - word_pt).abs() < 0.6,
                "picture {number} starts at {}pt, in Word at {word_pt}pt",
                left_pt.0
            );
        }
        let place_pt = |mark: &Mark| match *mark {
            Mark::Text(start) => self.baseline_pt(start),
            Mark::Picture(number) => self.pictures[number].1,
        };
        for (above, below, word_pt) in distances_pt {
            let actual_pt: f64 = place_pt(below) - place_pt(above);
            assert!(
                (actual_pt - word_pt).abs() < 0.6,
                "{below:?} is {actual_pt}pt below {above:?}, in Word {word_pt}pt"
            );
        }
    }
}

#[derive(Debug)]
enum Mark {
    Text(&'static str),
    Picture(usize),
}

use Mark::{Picture, Text};

#[test]
fn pictures_alone_on_their_lines_stand_side_by_side() {
    let page = Page::of(fixture!("issue-3032-pictures-on-lines.docx"), 0);
    page.assert_as_in_word(
        &[
            72.5, 112.5, 257.0, 297.0, 372.5, // in the cells of a table
            246.0, 306.0, 420.0, 480.0, // centred and at the right
            72.0, 72.0, 72.0, 72.0, // one on each line
            72.0, 172.0, 272.0, 372.0, 72.0, 172.0, // six that wrap
        ],
        &[
            (Text("Two pictures side by side"), Picture(0), 26.1),
            (Picture(2), Picture(0), 0.0),
            (Picture(4), Picture(0), 0.0),
            // The cell with one and a half lines makes the row that much higher.
            (Picture(0), Text("Two pictures on a centred"), 15.1),
            (Picture(5), Text("Two pictures at the right"), 9.4),
            (Text("Two pictures at the right"), Picture(7), 26.1),
            (Text("A picture on a line of twice"), Picture(9), 26.1),
            (Picture(9), Text("A picture on a line of at least"), 20.7),
            (Text("A picture on a line of at least"), Picture(10), 42.3),
            (Picture(10), Text("A picture on an exact"), 9.3),
            (Text("A picture on an exact"), Picture(11), 34.2),
            (Picture(11), Text("A low picture"), 17.4),
            (Text("A low picture"), Picture(12), 13.6),
            (Picture(12), Text("Six pictures"), 9.2),
            (Text("Six pictures"), Picture(13), 26.3),
            (Picture(13), Picture(17), 29.7),
            (Picture(17), Text("The text below"), 15.0),
        ],
    );
}

#[test]
fn a_line_with_a_picture_takes_whole_lines_of_the_grid() {
    let page = Page::of(fixture!("issue-3032-pictures-on-lines.docx"), 1);
    page.assert_as_in_word(
        &[72.0; 4],
        &[
            (Text("This page has"), Picture(0), 35.3),
            (Picture(0), Text("A picture beside"), 18.7),
            (Text("A picture beside"), Picture(1), 34.2),
            (Picture(1), Text("beside"), 0.0),
            (Picture(1), Text("A low picture"), 19.8),
            (Text("A low picture"), Picture(2), 16.3),
            (Picture(2), Text("An exact line"), 19.7),
            (Text("An exact line"), Picture(3), 29.3),
            (Picture(3), Text("The text below"), 18.7),
        ],
    );
}

/// Such a picture reaches out of its line at the end, however the line is aligned.
#[test]
fn a_picture_wider_than_its_line_starts_where_the_line_does() {
    let page = Page::of(fixture!("issue-3007-wide-pictures.docx"), 0);
    page.assert_as_in_word(
        &[72.0, 72.0, 72.0, 72.5, 222.5, 72.0, 72.0],
        &[
            (
                Text("A picture wider than the text, at the left"),
                Picture(0),
                32.1,
            ),
            (Picture(0), Picture(1), 41.5),
            (Picture(1), Picture(2), 41.5),
            (Text("One in each"), Picture(3), 32.1),
            (Picture(3), Picture(4), 0.0),
            (Text("One between"), Text("Before"), 11.3),
            (Text("Before"), Picture(5), 32.3),
            (Picture(5), Text("after"), 9.3),
            (Text("A picture as wide"), Picture(6), 32.2),
            (Picture(6), Text("The text below"), 9.3),
        ],
    );
}

#[test]
fn a_list_item_with_only_a_picture_keeps_its_number() {
    let page = Page::of(fixture!("issue-2895-list-of-pictures.docx"), 0);
    page.assert_as_in_word(
        &[108.0, 108.0],
        &[
            (Picture(0), Text("2."), 0.0),
            (Picture(1), Text("4."), 0.0),
            (Text("A list whose"), Picture(0), 37.6),
        ],
    );
}

#[test]
fn the_picture_of_an_object_stands_between_its_words() {
    let page = Page::of(fixture!("issue-2503-objects-on-the-line.docx"), 0);
    let baseline_pt: f64 = page.baseline_pt("If");
    for (number, below_pt) in [(0, 0.0), (1, 0.0)] {
        let bottom_pt: f64 = page.pictures[number].1;
        assert!(
            (bottom_pt - baseline_pt - below_pt).abs() < 0.3,
            "{bottom_pt}pt"
        );
    }
    for (above, below, word_pt) in [
        ("The picture of", "If", 30.0),
        ("If", "Lowered:", 13.2),
        ("Lowered:", "A picture without", 20.9),
        ("A picture without", "One alone", 11.5),
        ("One alone", "In a cell", 46.1),
        ("In a cell", "The text below", 11.8),
    ] {
        let actual_pt: f64 = page.baseline_pt(below) - page.baseline_pt(above);
        assert!(
            (actual_pt - word_pt).abs() < 0.6,
            "{below:?} is {actual_pt}pt below {above:?}, in Word {word_pt}pt"
        );
    }
    let lowered_pt: f64 = page.pictures[2].1 - page.baseline_pt("Lowered:");
    assert!((lowered_pt - 5.0).abs() < 0.3, "{lowered_pt}pt");
}

/// Word centres a line together with its first-line indent, so that the text moves half as
/// far, and a line at the right ends at the margin whatever its indent is.
#[test]
fn the_indent_of_the_first_line_counts_in_aligned_lines() {
    let left_pt = |properties: &str| {
        let page = super::inline_picture_tests::Page::of(&format!(
            "<w:p><w:pPr>{properties}</w:pPr><w:r><w:t>Indented</w:t></w:r></w:p>"
        ));
        page.text("Indented").0
    };
    const FIRST_LINE: &str = r#"<w:ind w:firstLine="1440"/>"#;
    const HANGING: &str = r#"<w:ind w:left="1440" w:hanging="1440"/>"#;
    const CENTER: &str = r#"<w:jc w:val="center"/>"#;
    const RIGHT: &str = r#"<w:jc w:val="right"/>"#;
    for (indent, alignment, moved_pt) in [
        (FIRST_LINE, CENTER, 36.0),
        (HANGING, CENTER, 0.0),
        (FIRST_LINE, RIGHT, 0.0),
        (HANGING, RIGHT, 0.0),
    ] {
        let actual_pt: f64 = left_pt(&format!("{indent}{alignment}")) - left_pt(alignment);
        assert!(
            (actual_pt - moved_pt).abs() < 0.01,
            "{indent}{alignment} moves the text by {actual_pt}pt, in Word by {moved_pt}pt"
        );
    }
    let page = Page::of(fixture!("issue-2440-aligned-first-lines.docx"), 0);
    page.assert_as_in_word(&[312.0], &[(Picture(0), Text("The text below"), 20.8)]);
}
