//! Latin words beside right-to-left text on a slide (issue #2990).

use super::*;

const FIXTURE: &[u8] =
    include_bytes!("../../../../tests/fixtures/pptx/issue-2990-right-to-left-words.pptx");

/// Phrases of the fixture that stand on one line, as PowerPoint for Mac 16.118 shows them.
const PHRASES: [&str; 10] = [
    // Paragraphs with `rtl="1"` in a text box, one of them with a hyphen.
    "Harbour works this summer",
    "The east quay is closed until late",
    "Lifts above 10 tonnes move to the",
    "west-side quay",
    // Bold, between Hebrew text.
    "Harbour Works Office",
    // The same in a list of two levels.
    "Night Watch",
    // Bullets of one level, the second one from a symbol font.
    "Pilots board at the outer buoy",
    "Tugs wait at quay nine",
    // Table cells, the second one with Hebrew text on both sides.
    "Berth plan for May",
    "Night Desk",
];

#[test]
fn latin_words_beside_right_to_left_text_keep_their_order() {
    let (document, _) = PptxParser
        .parse(FIXTURE, &ConvertOptions::default())
        .unwrap();
    let source = crate::render::typst_gen::generate_typst(&document).unwrap();
    let mut runs = crate::render::pdf::compiled_text_runs(&source.source, 0).unwrap();
    // From left to right on each line, as a reader sees them.
    runs.sort_by(|a, b| {
        (a.baseline_pt.round(), a.left_pt)
            .partial_cmp(&(b.baseline_pt.round(), b.left_pt))
            .unwrap()
    });
    let seen: String = runs.iter().map(|run| run.text.as_str()).collect();
    for phrase in PHRASES {
        assert!(seen.contains(phrase), "{phrase:?} is not in {seen:?}");
    }
    // A paragraph that runs from left to right holds this one as well.
    assert_eq!(seen.matches("Harbour Works Office").count(), 2, "{seen:?}");
    // The bullets stand at the right of their text, also the "v" of the symbol font.
    for item in ["Pilots board at the outer buoy•", "Tugs wait at quay ninev"] {
        assert!(
            seen.replace(' ', "").contains(&item.replace(' ', "")),
            "{item:?} is not in {seen:?}"
        );
    }
}
