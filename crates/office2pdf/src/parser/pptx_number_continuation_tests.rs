//! The numbers of numbered paragraphs on a slide, across deeper levels, plain paragraphs and
//! empty ones. Measured in PowerPoint for Mac 16.118 (issue #2986).

use super::*;

#[cfg(not(target_arch = "wasm32"))]
const FIXTURE: &[u8] =
    include_bytes!("../../../../tests/fixtures/pptx/issue-2986-number-continuation.pptx");

/// Small lists and the numbers PowerPoint prints for them. A paragraph is a letter and its
/// level: `N` for `arabicPeriod`, `R` and `S` for the same with `startAt` 2 and 5, `L` for
/// `alphaLcPeriod`, `B` for a bullet, `T` for a plain one; `n` and `t` are empty ones.
///
/// "N0 N1 N2 N1 N2 B1 N1" is left out: PowerPoint ends it with a 3, where the bullet on level 1
/// would have to start the numbers again.
const LISTS: [(&str, &str); 15] = [
    ("N0 B1 N0 B1 B2 N0 N0", "1 - 2 - - 3 4"),
    ("N0 B0 N0 T0 N0 t0 N0", "1 - 1 - 1 - 1"),
    ("N1 N1 N0 N1 N0 N1 N1", "1 2 1 1 2 1 2"),
    ("N0 L0 N0 S0 N0 S0 S0", "1 1 1 5 1 5 6"),
    ("R0 R0 N1 R0 T0 R0 R0", "2 3 1 4 - 2 3"),
    ("N0 T1 N0 T1 N1 N0", "1 - 2 - 1 3"),
    ("N0 t0 N0 n0 N0 N1 t0 N1 N0", "1 - 1 - 2 1 - 1 1"),
    ("N0 N1 B1 N1 N0", "1 1 - 1 2"),
    ("N1 B1 N1 T1 N1 L1 N1", "1 - 1 - 1 1 1"),
    ("N0 N1 T1 N1 L1 N1 N0", "1 1 - 1 1 1 2"),
    ("N0 N1 N2 B2 N2 B1 N2 N1", "1 1 1 - 1 - 1 1"),
    ("N0 B0 N0 B0 B1 N0 N1 N0", "1 - 1 - - 1 1 2"),
    ("N0 B1 N1 B1 N1 N0", "1 - 1 - 1 2"),
    ("B0 N1 B1 N1 T0 N1 N1", "- 1 - 1 - 1 2"),
    ("N1 L1 N1 N2 L2 N2 N1", "1 1 1 1 1 1 2"),
];

#[test]
fn numbers_follow_the_rule_measured_in_powerpoint() {
    for (list, expected) in LISTS {
        let mut numbers = PptxParagraphNumbers::default();
        let printed: Vec<String> = list
            .split(' ')
            .map(|paragraph| {
                numbers
                    .next(&paragraph_of(paragraph))
                    .map_or_else(|| "-".to_string(), |number| number.to_string())
            })
            .collect();
        assert_eq!(printed.join(" "), expected, "{list}");
    }
}

fn paragraph_of(notation: &str) -> PptxParagraphEntry {
    let (kind, level) = notation.split_at(1);
    let level: u32 = level.parse().unwrap();
    let numbered = |pattern: &str, start_at: Option<u32>| PptxListMarker::Ordered {
        auto_numbering: PptxAutoNumbering {
            level,
            numbering_pattern: Some(NumberingPattern::parse(pattern)),
            start_at,
        },
        marker_style: None,
    };
    let list_marker: Option<PptxListMarker> = match kind {
        "N" | "n" => Some(numbered("1.", None)),
        "R" => Some(numbered("1.", Some(2))),
        "S" => Some(numbered("1.", Some(5))),
        "L" => Some(numbered("a.", None)),
        "B" => Some(PptxListMarker::Unordered {
            level,
            marker_text: "•".to_string(),
            marker_style: None,
        }),
        _ => None,
    };
    let text: &str = match kind {
        "n" => PPTX_BLANK_LIST_ITEM_SENTINEL,
        "t" => "",
        _ => "Tugs",
    };
    PptxParagraphEntry {
        paragraph: Paragraph {
            style: ParagraphStyle::default(),
            runs: vec![Run {
                text: text.to_string(),
                style: TextStyle::default(),
                href: None,
                footnote: None,
                inline_box: None,
            }],
        },
        level,
        list_marker,
        paragraph_mark_font_size_pt: None,
    }
}

/// The text of each text box of the fixture in PowerPoint, without its spaces.
#[cfg(not(target_arch = "wasm32"))]
const BOXES: [&str; 4] = [
    // Bullets on deeper levels do not end a sequence.
    "1.Safetyround•Firedoors•Lifejackets2.Cargoplan•Bulkgoods•Dryholdsonly3.Crewchange4.Fuel",
    // `startAt` holds for the first number of a sequence. A plain paragraph on a deeper level
    // does not end it, one on the same level does.
    "3.MorningtideHighwateratsix4.Noontide•Pilotneeded5.EveningtideNotes1.Fogsignal\
     2.Nightlights",
    // A deeper level starts again below each item of the upper one.
    "1.Openthelock1.Checkthegauge•Logit2.Lowerthegate2.Enterthelock1.Tieup2.Stopengines\
     3.Leavethelock",
    // An empty paragraph without a number ends the sequence, an empty one with a number does
    // not count. A bullet ends it.
    "1.Tugs2.Barges1.Ferries1.Yachts2.Rowingboats•Hireonly1.Canoes",
];

#[cfg(not(target_arch = "wasm32"))]
#[test]
fn numbers_go_on_where_powerpoint_lets_them() {
    let (document, _) = PptxParser
        .parse(FIXTURE, &ConvertOptions::default())
        .unwrap();
    let source = crate::render::typst_gen::generate_typst(&document).unwrap();
    let slide_text: String = crate::render::pdf::compiled_text_runs(&source.source, 0)
        .unwrap()
        .iter()
        .flat_map(|run| run.text.chars().filter(|ch| !ch.is_whitespace()))
        .collect();
    assert_eq!(slide_text, BOXES.concat());
}
