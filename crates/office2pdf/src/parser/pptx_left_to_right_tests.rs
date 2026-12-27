//! Paragraphs that switch an inherited right-to-left direction off (issue #2997).

use super::*;

const FIXTURE: &[u8] =
    include_bytes!("../../../../tests/fixtures/pptx/issue-2997-left-to-right-override.pptx");

/// The master states `rtl="1"` for the first box, the list style of the box for the second.
#[test]
fn rtl_0_undoes_the_inherited_direction() {
    let (document, _) = PptxParser
        .parse(FIXTURE, &ConvertOptions::default())
        .unwrap();
    let paragraphs: Vec<&Paragraph> = first_fixed_page(&document)
        .elements
        .iter()
        .flat_map(text_box_blocks)
        .flat_map(|block| match block {
            Block::Paragraph(paragraph) => vec![paragraph],
            Block::List(list) => list.items.iter().flat_map(|item| &item.content).collect(),
            _ => Vec::new(),
        })
        .collect();
    let right_to_left: Vec<(&str, bool)> = paragraphs
        .iter()
        .map(|paragraph| {
            (
                paragraph.runs[0].text.as_str(),
                paragraph.style.direction == Some(TextDirection::Rtl),
            )
        })
        .collect();
    assert_eq!(
        right_to_left,
        [
            ("Harbour works this summer.", false),
            (
                "The east quay (berths 1 to 4) is closed until August.",
                false
            ),
            ("Is the west quay open?", false),
            ("הרציף המזרחי", true),
            ("Ferries use the outer pier.", false),
            (
                "Lifts above 10 tonnes (see plan) move to the west quay!",
                false
            ),
            ("הרציף המזרחי", true),
        ]
    );
}
