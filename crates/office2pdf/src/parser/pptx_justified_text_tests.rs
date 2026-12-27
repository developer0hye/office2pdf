//! The lines of justified paragraphs on a slide (issue #3012).

use super::right_to_left_indent_tests::places_of;
use super::*;

const FIXTURE: &[u8] =
    include_bytes!("../../../../tests/fixtures/pptx/issue-3012-justified-text.pptx");

/// The baseline of each line in PowerPoint for Mac 16.118, its text without spaces, and its two
/// ends. The text boxes end 340 and 690pt from the left of the slide.
const LINES_PT: [(f64, &str, f64, f64); 23] = [
    (31.0, "TheeastquayiscloseduntillateAugust", 30.0, 340.0),
    (49.9, "becauseofworksonthecranerails.", 30.0, 286.2),
    (73.0, "Liftsaboveninetonnesmovetothewest", 30.0, 340.0),
    (91.9, "sidequay,andtheouterpierstaysopenfor", 30.0, 340.0),
    (110.9, "ferriesandtugsallsummer.", 30.0, 226.7),
    // `marL` 36pt, and with an `indent` of -27pt.
    (31.0, "Theeastquayiscloseduntillate", 416.0, 690.0),
    (49.9, "Augustbecauseofworksonthecrane", 416.0, 690.0),
    (68.9, "rails.", 416.0, 449.7),
    (91.9, "Liftsaboveninetonnesmovetothewest", 389.0, 690.0),
    (110.9, "sidequay,andtheouterpierstays", 416.0, 690.0),
    (131.0, "openforferriesandtugsallsummer.", 416.0, 675.9),
    // `indent` 27pt. The last word of the first line would fit with narrower spaces.
    (256.1, "Theeastquayiscloseduntillate", 57.0, 340.0),
    (275.0, "Augustbecauseofworksonthecrane", 30.0, 340.0),
    (294.0, "rails.", 30.0, 63.7),
    // A line break after "lines".
    (317.0, "Twoshortlines", 30.0, 340.0),
    (336.0, "ofoneparagraph", 30.0, 151.9),
    // At the left.
    (360.0, "Liftsaboveninetonnesmovetothewest", 30.0, 320.1),
    // A bullet and a number at the bottom of the box.
    (351.8, "Theeastquayiscloseduntillate", 407.0, 690.0),
    (370.8, "Augustbecauseofworksonthecrane", 407.0, 690.0),
    (389.8, "rails.", 407.0, 440.7),
    (412.8, "1.Liftsaboveninetonnesmovetothe", 380.0, 690.0),
    (431.8, "westsidequay,andtheouterpierstays", 407.0, 690.0),
    (451.7, "openforferriesandtugsallsummer.", 407.0, 666.9),
];

#[test]
fn justified_lines_on_a_slide_end_where_powerpoint_ends_them() {
    let (document, _) = PptxParser
        .parse(FIXTURE, &ConvertOptions::default())
        .unwrap();
    let source = crate::render::typst_gen::generate_typst(&document).unwrap();
    let runs = crate::render::pdf::compiled_text_runs(&source.source, 0).unwrap();
    let wrong: Vec<String> = LINES_PT
        .into_iter()
        .filter(|&(baseline_pt, text, left_pt, right_pt)| {
            !places_of(&runs, baseline_pt, text)
                .iter()
                .any(|(start_pt, end_pt)| {
                    (start_pt - left_pt).abs() < 0.5 && (end_pt - right_pt).abs() < 1.0
                })
        })
        .map(|line| format!("{line:?}"))
        .collect();
    assert!(wrong.is_empty(), "{wrong:#?}");
}
