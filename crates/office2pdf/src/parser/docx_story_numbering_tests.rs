//! The numbers and bullets of list paragraphs wherever a story holds them: Word counts
//! them in document order, through table cells (issue #2168) and sections (issue #2892).
//! The expected numbers were read off Word for Mac 16.118 exports.

use super::*;
use crate::render::pdf::PlacedTextRun;

const WML: &str = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const PAGE: &str = r#"<w:type w:val="continuous"/><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/>"#;
const DECIMAL: usize = 1;
const BULLET: usize = 2;
const LEGAL: usize = 3;
/// The definition of [`LEGAL`] with its first level started again at 1.
const LEGAL_AGAIN: usize = 4;
/// The same with its first level started at 5.
const LEGAL_FROM_FIVE: usize = 5;
/// [`LEGAL`] with a first level of its own, whose `w:start` is 4.
const LEGAL_REDEFINED: usize = 6;
/// The same with a `w:startOverride` of 5 besides.
const LEGAL_REDEFINED_FROM_FIVE: usize = 7;
/// The same, but its own first level has no `w:start`.
const LEGAL_WITHOUT_START_FROM_FIVE: usize = 8;

fn level(index: usize, format: &str, text: &str, left: usize, run_properties: &str) -> String {
    format!(
        r#"<w:lvl w:ilvl="{index}"><w:start w:val="1"/><w:numFmt w:val="{format}"/><w:lvlText w:val="{text}"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="{left}" w:hanging="360"/></w:pPr><w:rPr>{run_properties}</w:rPr></w:lvl>"#
    )
}

/// A document of `body`, in Libertinus Serif at 10pt, with the lists [`DECIMAL`],
/// [`BULLET`] and [`LEGAL`] and the variants of the last. `styles` go into `w:styles`.
fn document(body: &str, styles: &str) -> Vec<u8> {
    let symbol = r#"<w:rFonts w:ascii="Symbol" w:hAnsi="Symbol"/>"#;
    let mono = r#"<w:rFonts w:ascii="DejaVu Sans Mono" w:hAnsi="DejaVu Sans Mono"/>"#;
    let definitions = [
        level(0, "decimal", "%1.", 720, "") + &level(1, "lowerLetter", "%2)", 1080, ""),
        level(0, "bullet", "\u{F0B7}", 720, symbol) + &level(1, "bullet", "o", 1080, mono),
        level(0, "decimal", "%1.", 720, "") + &level(1, "decimal", "%1.%2", 1080, ""),
    ];
    let start_override = |start: usize| format!(r#"<w:startOverride w:val="{start}"/>"#);
    let own_level =
        |start: &str| level(0, "decimal", "%1.", 720, "").replace(r#"<w:start w:val="1"/>"#, start);
    let from_four: String = own_level(r#"<w:start w:val="4"/>"#);
    let numbering: String =
        (1..)
            .zip(&definitions)
            .map(|(id, levels)| {
                format!(r#"<w:abstractNum w:abstractNumId="{id}">{levels}</w:abstractNum>"#)
            })
            .chain((1..=definitions.len()).map(|id| {
                format!(r#"<w:num w:numId="{id}"><w:abstractNumId w:val="{id}"/></w:num>"#)
            }))
            .chain(
                [
                    (LEGAL_AGAIN, start_override(1)),
                    (LEGAL_FROM_FIVE, start_override(5)),
                    (LEGAL_REDEFINED, from_four.clone()),
                    (LEGAL_REDEFINED_FROM_FIVE, start_override(5) + &from_four),
                    (
                        LEGAL_WITHOUT_START_FROM_FIVE,
                        start_override(5) + &own_level(""),
                    ),
                ]
                .map(|(id, content)| {
                    format!(r#"<w:num w:numId="{id}"><w:abstractNumId w:val="{LEGAL}"/><w:lvlOverride w:ilvl="0">{content}</w:lvlOverride></w:num>"#)
                }),
            )
            .collect();
    let defaults = r#"<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Libertinus Serif" w:hAnsi="Libertinus Serif"/><w:sz w:val="20"/></w:rPr></w:rPrDefault><w:pPrDefault/></w:docDefaults>"#;
    // With a list paragraph, for which the package gets a numbering part to rewrite.
    let mut package = Cursor::new(Vec::new());
    docx_rs::Docx::new()
        .add_paragraph(
            docx_rs::Paragraph::new()
                .numbering(docx_rs::NumberingId::new(1), docx_rs::IndentLevel::new(0)),
        )
        .build()
        .pack(&mut package)
        .unwrap();
    [
        (
            "document",
            "document",
            format!("<w:body>{body}<w:sectPr>{PAGE}</w:sectPr></w:body>"),
        ),
        ("numbering", "numbering", numbering),
        ("styles", "styles", format!("{defaults}{styles}")),
    ]
    .into_iter()
    .fold(package.into_inner(), |data, (part, root, content)| {
        rewrite_docx_part(&data, &format!("word/{part}.xml"), |_| {
            format!(r#"<w:{root} xmlns:w="{WML}">{content}</w:{root}>"#)
        })
    })
}

fn paragraph(text: &str, properties: &str) -> String {
    let run = match text {
        "" => String::new(),
        text => format!("<w:r><w:t>{text}</w:t></w:r>"),
    };
    format!("<w:p><w:pPr>{properties}</w:pPr>{run}</w:p>")
}

fn numbering(list: usize, level: usize) -> String {
    format!(r#"<w:numPr><w:ilvl w:val="{level}"/><w:numId w:val="{list}"/></w:numPr>"#)
}

fn item(text: &str, list: usize, level: usize) -> String {
    paragraph(text, &numbering(list, level))
}

fn numbered(text: &str) -> String {
    item(text, DECIMAL, 0)
}

/// A table of one column with zero cell margins, a row for each cell's content.
fn table(cells: &[String]) -> String {
    let rows: String = cells
        .iter()
        .map(|cell| {
            format!(
                r#"<w:tr><w:tc><w:tcPr><w:tcW w:w="6000" w:type="dxa"/></w:tcPr>{cell}</w:tc></w:tr>"#
            )
        })
        .collect();
    format!(
        r#"<w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/><w:tblLayout w:type="fixed"/><w:tblCellMar><w:left w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tblCellMar></w:tblPr><w:tblGrid><w:gridCol w:w="6000"/></w:tblGrid>{rows}</w:tbl>"#
    )
}

fn text_box(content: &str) -> String {
    format!(
        r#"<w:p><w:r><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"><wp:extent cx="2000000" cy="800000"/><wp:docPr id="1" name="box"/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:cNvSpPr txBox="1"/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="2000000" cy="800000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></wps:spPr><wps:txbx><w:txbxContent>{content}</w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>"#
    )
}

/// The runs of the first page, line by line from the top.
fn painted_lines(data: &[u8]) -> Vec<Vec<PlacedTextRun>> {
    let (document, _) = DocxParser.parse(data, &ConvertOptions::default()).unwrap();
    let source = crate::render::typst_gen::generate_typst(&document).unwrap();
    let mut runs: Vec<PlacedTextRun> = crate::render::pdf::compiled_text_runs(&source.source, 0)
        .unwrap()
        .into_iter()
        .filter(|run| !run.text.trim_matches(['\u{2060}', ' ']).is_empty())
        .collect();
    runs.sort_by(|a, b| a.baseline_pt.total_cmp(&b.baseline_pt));
    let mut lines: Vec<Vec<PlacedTextRun>> = Vec::new();
    for run in runs {
        match lines.last_mut() {
            Some(line) if run.baseline_pt - line[0].baseline_pt < 0.5 => line.push(run),
            _ => lines.push(vec![run]),
        }
    }
    for line in &mut lines {
        line.sort_by(|a, b| a.left_pt.total_cmp(&b.left_pt));
    }
    lines
}

/// The text of each line, with one space between its runs.
fn painted_text(body: &str) -> Vec<String> {
    painted_lines(&document(body, ""))
        .iter()
        .map(|line| {
            let runs: Vec<&str> = line.iter().map(|run| run.text.trim()).collect();
            runs.join(" ")
        })
        .collect()
}

#[test]
fn numbers_run_through_tables_and_sections() {
    let nested = table(&[numbered("nested")]);
    let cells = [
        numbered("cell") + &item("sub", DECIMAL, 1) + &item("sub", DECIMAL, 1),
        numbered("cell") + &nested + &numbered("below"),
    ];
    let section_end = paragraph(
        "last",
        &format!("{}<w:sectPr>{PAGE}</w:sectPr>", numbering(DECIMAL, 0)),
    );
    let body = numbered("text")
        + &numbered("text")
        + &table(&cells)
        + &numbered("after")
        + &section_end
        + &numbered("next section")
        + &item("sub", DECIMAL, 1);
    assert_eq!(
        painted_text(&body),
        [
            "1. text",
            "2. text",
            "3. cell",
            "a) sub",
            "b) sub",
            "4. cell",
            "5. nested",
            "6. below",
            "7. after",
            "8. last",
            "9. next section",
            "a) sub",
        ]
    );
}

#[test]
fn a_cells_label_names_the_numbers_above_it() {
    let body = item("one", LEGAL, 0)
        + &table(&[
            item("a", LEGAL, 1) + &item("b", LEGAL, 1),
            item("two", LEGAL, 0) + &item("c", LEGAL, 1),
        ]);
    assert_eq!(
        painted_text(&body),
        ["1. one", "1.1 a", "1.2 b", "2. two", "2.1 c"]
    );
}

#[test]
fn a_start_override_applies_once() {
    let items = [
        ("one", LEGAL, 0),
        ("two", LEGAL, 0),
        ("child", LEGAL_AGAIN, 1),
        ("again", LEGAL_AGAIN, 0),
        ("on", LEGAL, 0),
        ("and on", LEGAL_AGAIN, 0),
    ];
    let cells = items.map(|(text, list, level)| item(text, list, level));
    assert_eq!(
        painted_text(&table(&cells)),
        [
            "1. one",
            "2. two",
            "2.1 child",
            "1. again",
            "2. on",
            "3. and on"
        ]
    );
}

/// The labels of items of these lists and levels, one below the other in a table.
fn numbers(items: &[(usize, usize)]) -> Vec<String> {
    let cells: Vec<String> = items
        .iter()
        .map(|&(list, level)| item("x", list, level))
        .collect();
    painted_text(&table(&cells))
}

/// A child without a parent counts one, at the start of the definition when it is its
/// list's first item. For a list with only a `w:startOverride`, the parent's own item then
/// takes its second number if no other list is in the series, and its first one otherwise.
#[test]
fn a_start_override_follows_an_implicit_parent() {
    let list = LEGAL_FROM_FIVE;
    assert_eq!(
        numbers(&[(list, 1), (list, 1), (list, 0), (list, 1), (list, 0)]),
        ["1.1 x", "1.2 x", "6. x", "6.1 x", "7. x"]
    );
    assert_eq!(
        numbers(&[(LEGAL, 1), (list, 0), (list, 1), (LEGAL, 0)]),
        ["1.1 x", "5. x", "5.1 x", "6. x"]
    );
    assert_eq!(
        numbers(&[(list, 1), (LEGAL, 1), (list, 1), (list, 0), (list, 0)]),
        ["1.1 x", "1.2 x", "1.3 x", "5. x", "6. x"]
    );
}

/// A list's own definition of a level starts it again only with a `w:startOverride`,
/// at its own `w:start` if it has one.
#[test]
fn a_level_of_its_own_does_not_start_again() {
    let list = LEGAL_REDEFINED;
    assert_eq!(numbers(&[(LEGAL, 0), (list, 0)]), ["1. x", "2. x"]);
    let list = LEGAL_REDEFINED_FROM_FIVE;
    assert_eq!(
        numbers(&[(LEGAL, 0), (list, 0), (LEGAL, 0), (list, 0)]),
        ["1. x", "4. x", "5. x", "6. x"]
    );
    assert_eq!(numbers(&[(list, 1), (list, 0)]), ["1.1 x", "4. x"]);
    let list = LEGAL_WITHOUT_START_FROM_FIVE;
    assert_eq!(
        numbers(&[(LEGAL, 0), (list, 0), (list, 0)]),
        ["1. x", "5. x", "6. x"]
    );
}

/// A body list starts again in the same places.
#[test]
fn a_start_override_applies_to_a_list_in_the_text() {
    let list = |list: usize| item("x", list, 0);
    let body: String = [LEGAL, LEGAL, LEGAL_AGAIN, LEGAL_AGAIN, LEGAL, LEGAL_AGAIN]
        .map(list)
        .concat();
    assert_eq!(
        painted_text(&body),
        ["1. x", "2. x", "1. x", "2. x", "3. x", "4. x"]
    );
}

/// A label hangs in the first line, where it has more room than the text of the cell.
/// Text before a tab that does not end on that line has no more than the other lines.
#[test]
fn a_label_wider_than_the_text_of_its_cell_stays_whole() {
    // Word breaks by words in a document with a default paragraph style (issue #732).
    let default_style = r#"<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>"#;
    let texts = |cell: String| -> Vec<Vec<String>> {
        let narrow = table(&[cell]).replace("6000", "1240");
        painted_lines(&document(&narrow, default_style))
            .into_iter()
            .map(|line| line.into_iter().map(|run| run.text).collect())
            .collect()
    };
    assert_eq!(texts(item("x", LEGAL, 1)), [["1.1", "x"]]);

    let indent = r#"<w:ind w:left="1080" w:hanging="360"/>"#;
    let long = paragraph("on abcd|x", indent).replace('|', "</w:t><w:tab/><w:t>");
    let lines = texts(long);
    assert!(
        lines.iter().flatten().all(|text| !text.contains("abcd")),
        "{lines:?}"
    );
}

#[test]
fn text_boxes_share_numbers_of_their_own() {
    let body = numbered("text")
        + &text_box(&(numbered("box") + &numbered("box")))
        + &numbered("text")
        + &text_box(&(numbered("next box") + &item("bullet", BULLET, 0)))
        + &numbered("text");
    assert_eq!(
        painted_text(&body),
        [
            "1. text",
            "1. box",
            "2. box",
            "2. text",
            "3. next box",
            "• bullet",
            "3. text",
        ]
    );
}

#[test]
fn a_merged_cell_counts_its_hidden_text() {
    let merged = |state: &str, content: &str| {
        table(&[content.to_string()]).replace(
            "</w:tcPr>",
            &format!(r#"<w:vMerge w:val="{state}"/></w:tcPr>"#),
        )
    };
    for (hidden, after) in [("hidden", "3. after"), ("", "2. after")] {
        // Two tables of one row become one of two rows.
        let body = (merged("restart", &numbered("shown")) + &merged("continue", &numbered(hidden)))
            .replacen("</w:tbl>", "", 1);
        let (first, second) = body.split_at(body.rfind("<w:tbl>").unwrap());
        let second = &second[second.find("<w:tr>").unwrap()..];
        assert_eq!(
            painted_text(&format!("{first}{second}{}", numbered("after"))),
            ["1. shown", after],
            "{hidden:?}"
        );
    }
}

/// Word draws an empty item, but not the empty paragraph that ends a section.
#[test]
fn an_empty_section_mark_is_not_counted() {
    let mark = |text: &str| {
        let section = format!("<w:sectPr>{PAGE}</w:sectPr>");
        paragraph(text, &format!("{}{section}", numbering(DECIMAL, 0)))
    };
    let body = numbered("one") + &numbered("") + &mark("") + &numbered("three") + &mark("four");
    assert_eq!(
        painted_text(&(body + &numbered("five"))),
        ["1. one", "2.", "3. three", "4. four", "5. five"]
    );
}

/// The label of an item with only an anchored text box is still missing.
#[test]
fn an_item_without_a_line_of_text_is_counted() {
    let shape = text_box("<w:p/>").replacen(
        "<w:p>",
        &format!("<w:p><w:pPr>{}</w:pPr>", numbering(DECIMAL, 0)),
        1,
    );
    let body = numbered("one") + &shape + &numbered("three");
    let last = |content: &str| painted_text(content).pop().unwrap();
    assert_eq!(last(&body), "3. three");
    assert_eq!(last(&table(&[body])), "3. three");
}

#[test]
fn an_item_without_text_has_its_number_in_a_cell() {
    let cell = numbered("first") + &numbered("") + &numbered("third");
    assert_eq!(
        painted_text(&table(&[cell])),
        ["1. first", "2.", "3. third"]
    );
}

#[test]
fn bullets_of_a_cell_have_their_glyph_and_face() {
    let cell = item("disc", BULLET, 0) + &item("circle", BULLET, 1);
    let lines = painted_lines(&document(&table(&[cell]), ""));
    let labels: Vec<(&str, &str)> = lines
        .iter()
        .map(|line| (line[0].text.trim(), line[0].family.as_str()))
        .collect();
    // The disc of the Symbol font is drawn in the face of the text.
    assert_eq!(
        labels,
        [("•", "Libertinus Serif"), ("o", "DejaVu Sans Mono")]
    );
}

#[test]
fn the_level_of_a_cell_paragraph_comes_from_its_style_too() {
    let styles = format!(
        r#"<w:style w:type="paragraph" w:styleId="Numbered"><w:name w:val="Numbered"/><w:pPr>{}</w:pPr></w:style>"#,
        numbering(DECIMAL, 0)
    );
    let styled = r#"<w:pStyle w:val="Numbered"/>"#;
    let cell = paragraph("by style", styled)
        + &paragraph("taken out", &format!("{styled}{}", numbering(0, 0)))
        + &numbered("by itself");
    let text: Vec<String> = painted_lines(&document(&table(&[cell]), &styles))
        .iter()
        .map(|line| line.iter().map(|run| run.text.trim()).collect::<String>())
        .collect();
    assert_eq!(text, ["1.by style", "taken out", "2.by itself"]);
}

#[test]
fn an_item_of_a_cell_hangs_from_its_level_like_one_of_the_text() {
    let long = "word ".repeat(80);
    let positions = |body: &str| -> Vec<Vec<f64>> {
        painted_lines(&document(body, ""))
            .iter()
            .map(|line| line.iter().map(|run| run.left_pt).collect())
            .collect()
    };
    let cell = positions(&table(&[numbered(&long) + &item(&long, DECIMAL, 1)]));
    assert!(cell.len() > 3, "the items wrap: {cell:?}");
    // The page's margin is at 72pt and the cell's edge up to 0.1pt off it; the levels are
    // 36pt and 54pt in, and hang 18pt.
    for lefts in &cell {
        match lefts[..] {
            [label, text] => assert!((text - label - 18.0).abs() < 0.1, "{cell:?}"),
            [text] => assert!(
                [108.0, 126.0].iter().any(|left| (text - left).abs() < 0.2),
                "{cell:?}"
            ),
            _ => panic!("a label and a text on each first line: {cell:?}"),
        }
    }
    assert!((cell[0][0] - 90.0).abs() < 0.2, "{cell:?}");
}

/// A bullet of another face is no taller than the text, so its line stays as it is.
#[test]
fn a_label_leaves_the_lines_of_its_cell_as_high_as_the_text() {
    let below = |cell: String| {
        let lines = painted_lines(&document(&(table(&[cell]) + &paragraph("below", "")), ""));
        lines.last().unwrap()[0].baseline_pt
    };
    let plain = below(paragraph("one", "") + &paragraph("two", ""));
    let bulleted = below(item("one", BULLET, 1) + &item("two", BULLET, 1));
    assert!((plain - bulleted).abs() < 0.1, "{plain} {bulleted}");
}
