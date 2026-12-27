//! Sections whose columns differ in width, from the package to the placed lines.
//!
//! Each page is 400pt x 300pt with margins of 50pt, so a column holds sixteen lines of
//! exactly 12pt. The columns are 100pt and 180pt wide with a gap of 20pt between them.
//! Positions that Word 16.118 for Mac gave for documents of the same shape are the
//! source of what the tests expect.

use std::io::{Cursor, Write};

use crate::config::ConvertOptions;
use crate::ir::{Block, ColumnLayout, Document, Page};
use crate::parser::Parser;
use crate::parser::docx::DocxParser;
use crate::render::pdf::{
    PaintedKind, PlacedTextRun, compile_page_count_with_fonts, compiled_image_boxes,
    compiled_paint_sequence, compiled_text_runs_with_images,
};
use crate::render::typst_gen::{TypstOutput, generate_typst};

const NAMESPACES: &str = r#"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture""#;
const ONE_COLUMN: &str = r#"<w:cols w:space="720"/>"#;
const UNEQUAL: &str = r#"<w:cols w:num="2" w:space="720" w:equalWidth="0"><w:col w:w="2000" w:space="400"/><w:col w:w="3600"/></w:cols>"#;
const UNEQUAL_WITH_RULE: &str = r#"<w:cols w:num="2" w:sep="1" w:space="720" w:equalWidth="0"><w:col w:w="2000" w:space="400"/><w:col w:w="3600"/></w:cols>"#;
const EXACT_LINES: &str =
    r#"<w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="exact"/>"#;

fn package(body: &str) -> Vec<u8> {
    const OFFICE: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    const PACKAGE: &str = "http://schemas.openxmlformats.org/package/2006";
    const WORD: &str = "application/vnd.openxmlformats-officedocument.wordprocessingml";
    let xml = |content: String| {
        format!(r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>{content}"#)
    };
    let part = |name: &str, kind: &str| {
        format!(r#"<Override PartName="/word/{name}.xml" ContentType="{WORD}.{kind}+xml"/>"#)
    };
    let relation = |name: &str| {
        format!(r#"<Relationship Id="{name}" Type="{OFFICE}/{name}" Target="{name}.xml"/>"#)
    };
    let parts: [(&str, Vec<u8>); 7] = [
        (
            "[Content_Types].xml",
            xml(format!(
                r#"<Types xmlns="{PACKAGE}/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="bmp" ContentType="image/bmp"/>{}{}{}</Types>"#,
                part("document", "document.main"),
                part("numbering", "numbering"),
                part("footnotes", "footnotes"),
            ))
            .into_bytes(),
        ),
        (
            "_rels/.rels",
            xml(format!(
                r#"<Relationships xmlns="{PACKAGE}/relationships"><Relationship Id="rId1" Type="{OFFICE}/officeDocument" Target="word/document.xml"/></Relationships>"#
            ))
            .into_bytes(),
        ),
        (
            "word/_rels/document.xml.rels",
            xml(format!(
                r#"<Relationships xmlns="{PACKAGE}/relationships">{}{}<Relationship Id="picture" Type="{OFFICE}/image" Target="media/picture.bmp"/></Relationships>"#,
                relation("numbering"),
                relation("footnotes"),
            ))
            .into_bytes(),
        ),
        (
            "word/document.xml",
            xml(format!(
                "<w:document {NAMESPACES}><w:body>{body}</w:body></w:document>"
            ))
            .into_bytes(),
        ),
        (
            "word/numbering.xml",
            xml(format!(
                r#"<w:numbering {NAMESPACES}><w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="600" w:hanging="600"/></w:pPr></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>"#
            ))
            .into_bytes(),
        ),
        (
            "word/footnotes.xml",
            xml(format!(
                r#"<w:footnotes {NAMESPACES}><w:footnote w:id="1"><w:p><w:r>{RUN_FONT}<w:t>Note</w:t></w:r></w:p></w:footnote></w:footnotes>"#
            ))
            .into_bytes(),
        ),
        (
            "word/media/picture.bmp",
            bitmap(),
        ),
    ];
    let mut archive = zip::ZipWriter::new(Cursor::new(Vec::new()));
    for (name, content) in parts {
        archive
            .start_file(name, zip::write::SimpleFileOptions::default())
            .expect("the entry starts");
        archive.write_all(&content).expect("the entry is written");
    }
    archive.finish().expect("the package closes").into_inner()
}

/// A bitmap of one white pixel.
fn bitmap() -> Vec<u8> {
    let mut bytes: Vec<u8> = b"BM".to_vec();
    for value in [58u32, 0, 54, 40, 1, 1] {
        bytes.extend(value.to_le_bytes());
    }
    // One plane of 24 bits, and no compression, sizes or colours stated.
    bytes.extend([1, 0, 24, 0]);
    bytes.extend([0; 24]);
    bytes.extend([255, 255, 255, 0]);
    bytes
}

const RUN_FONT: &str =
    r#"<w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="20"/></w:rPr>"#;

fn run(text: &str) -> String {
    format!(r#"<w:r>{RUN_FONT}<w:t xml:space="preserve">{text}</w:t></w:r>"#)
}

const COLUMN_BREAK: &str = r#"<w:r><w:br w:type="column"/></w:r>"#;

fn paragraph(properties: &str, content: &str) -> String {
    format!("<w:p><w:pPr>{properties}</w:pPr>{content}</w:p>")
}

/// A paragraph of one line of 12pt.
fn line(text: &str) -> String {
    paragraph(EXACT_LINES, &run(text))
}

fn lines(numbers: std::ops::RangeInclusive<usize>) -> String {
    numbers.map(|number| line(&format!("L{number}"))).collect()
}

/// The lines `texts` of one paragraph.
fn broken_lines(texts: &[&str]) -> String {
    let runs: Vec<String> = texts.iter().map(|text| run(text)).collect();
    paragraph(EXACT_LINES, &runs.join("<w:r><w:br/></w:r>"))
}

fn words(count: usize) -> String {
    let text: Vec<String> = (1..=count).map(|number| format!("word{number}")).collect();
    text.join(" ")
}

/// The sections `(content, columns, kind)`. The content of each ends with a paragraph.
fn document(sections: &[(String, &str, &str)]) -> Document {
    let mut body = String::new();
    for (index, (content, columns, kind)) in sections.iter().enumerate() {
        let properties = format!(
            r#"<w:sectPr><w:type w:val="{kind}"/><w:pgSz w:w="8000" w:h="6000"/><w:pgMar w:top="1000" w:right="1000" w:bottom="1000" w:left="1000" w:header="0" w:footer="0" w:gutter="0"/>{columns}</w:sectPr>"#
        );
        if index + 1 == sections.len() {
            body.push_str(content);
            body.push_str(&properties);
        } else {
            let mark = content.rfind("</w:pPr>").expect("a paragraph ends it");
            body.push_str(&content[..mark]);
            body.push_str(&properties);
            body.push_str(&content[mark..]);
        }
    }
    let (document, _) = DocxParser
        .parse(&package(&body), &ConvertOptions::default())
        .expect("the package parses");
    document
}

fn typst(sections: &[(String, &str, &str)]) -> TypstOutput {
    generate_typst(&document(sections)).expect("the document renders")
}

/// `content` in unequal columns between two lines at full width.
fn between_lines(content: String) -> [(String, &'static str, &'static str); 3] {
    [
        (line("Above"), ONE_COLUMN, "nextPage"),
        (content, UNEQUAL, "continuous"),
        (line("Below"), ONE_COLUMN, "continuous"),
    ]
}

const COLUMN_LEFT_PT: [f64; 2] = [50.0, 170.0];
const COLUMN_RIGHT_PT: [f64; 2] = [150.0, 350.0];

#[derive(Debug, Clone)]
struct Line {
    text: String,
    left_pt: f64,
    right_pt: f64,
    baseline_pt: f64,
}

/// The lines of each page's two columns, from top to bottom.
fn placed(output: &TypstOutput) -> Vec<[Vec<Line>; 2]> {
    let count = compile_page_count_with_fonts(&output.source, &output.images, &[], &[])
        .expect("the markup compiles");
    (0..count as usize)
        .map(|page| {
            let mut runs: Vec<PlacedTextRun> =
                compiled_text_runs_with_images(&output.source, &output.images, page)
                    .expect("the page is there");
            runs.retain(|run| !run.text.trim().is_empty());
            runs.sort_by(|a, b| {
                (a.baseline_pt, a.left_pt)
                    .partial_cmp(&(b.baseline_pt, b.left_pt))
                    .expect("positions are finite")
            });
            let mut columns: [Vec<Line>; 2] = Default::default();
            for run in runs {
                let column = &mut columns[usize::from(run.left_pt > COLUMN_RIGHT_PT[0])];
                match column.last_mut() {
                    Some(line) if (line.baseline_pt - run.baseline_pt).abs() < 0.5 => {
                        line.text.push_str(&run.text);
                        line.right_pt = run.ink_end_pt;
                    }
                    _ => column.push(Line {
                        text: run.text,
                        left_pt: run.left_pt,
                        right_pt: run.ink_end_pt,
                        baseline_pt: run.baseline_pt,
                    }),
                }
            }
            columns
        })
        .collect()
}

fn texts(column: &[Line]) -> Vec<&str> {
    column.iter().map(|line| line.text.trim()).collect()
}

fn numbered(numbers: std::ops::RangeInclusive<usize>) -> Vec<String> {
    numbers.map(|number| format!("L{number}")).collect()
}

fn assert_near(actual: f64, expected: f64, what: &str) {
    assert!(
        (actual - expected).abs() < 0.3,
        "{what}: {actual}, expected {expected}"
    );
}

#[test]
fn text_flows_from_column_to_column_and_from_page_to_page() {
    let pages = placed(&typst(&[(lines(1..=40), UNEQUAL, "nextPage")]));

    assert_eq!(pages.len(), 2);
    assert_eq!(texts(&pages[0][0]), numbered(1..=16));
    assert_eq!(texts(&pages[0][1]), numbered(17..=32));
    assert_eq!(texts(&pages[1][0]), numbered(33..=40));
    assert!(pages[1][1].is_empty());
    for (column, left_pt) in COLUMN_LEFT_PT.into_iter().enumerate() {
        assert_near(pages[0][column][0].left_pt, left_pt, "the column's edge");
        assert_near(
            pages[0][column][0].baseline_pt,
            pages[1][0][0].baseline_pt,
            "every column starts at the page's top",
        );
    }
}

#[test]
fn a_paragraph_breaks_its_lines_again_at_the_next_width() {
    let text = words(120);
    let pages = placed(&typst(&[(
        paragraph(EXACT_LINES, &run(&text)),
        UNEQUAL,
        "nextPage",
    )]));

    let mut read: Vec<&str> = Vec::new();
    for columns in &pages {
        for (column, right_pt) in columns.iter().zip(COLUMN_RIGHT_PT) {
            for line in column {
                assert!(line.right_pt < right_pt + 0.1, "{line:?} leaves its column");
                read.extend(line.text.split_whitespace());
            }
        }
    }
    assert_eq!(read.join(" "), text, "every word is set once, in order");
    assert_eq!(pages[0][0].len(), 16);
    assert!(
        pages[0][1][0].right_pt > COLUMN_LEFT_PT[1] + 140.0,
        "the second column's lines fill its own width: {:?}",
        pages[0][1][0]
    );
}

#[test]
fn no_line_of_a_paragraph_stays_alone_in_a_column() {
    // One of its three lines would fit into the first column, then two of them, and
    // of four lines two.
    for (before, texts_of_next, stays) in [
        (15, vec!["a", "b", "c"], 0),
        (14, vec!["a", "b", "c"], 0),
        (14, vec!["a", "b", "c", "d"], 2),
        (13, vec!["a", "b", "c"], 3),
    ] {
        let pages = placed(&typst(&[(
            lines(1..=before) + &broken_lines(&texts_of_next),
            UNEQUAL,
            "nextPage",
        )]));
        assert_eq!(
            texts(&pages[0][0])[before..],
            texts_of_next[..stays],
            "after {before} lines"
        );
        assert_eq!(texts(&pages[0][1]), texts_of_next[stays..]);
    }
}

#[test]
fn a_justified_paragraph_goes_on_without_its_first_indent_and_with_full_lines() {
    let pages = placed(&typst(&[(
        paragraph(
            &format!(r#"{EXACT_LINES}<w:ind w:firstLine="400"/><w:jc w:val="both"/>"#),
            &run(&words(100)),
        ),
        UNEQUAL,
        "nextPage",
    )]));
    let [first, second] = &pages[0];

    assert_near(first[0].left_pt, COLUMN_LEFT_PT[0] + 20.0, "the indent");
    assert_near(
        second[0].left_pt,
        COLUMN_LEFT_PT[1],
        "the first line goes on",
    );
    for line in first {
        assert_near(line.right_pt, COLUMN_RIGHT_PT[0], &format!("{first:?}"));
    }
}

#[test]
fn columns_are_balanced_before_a_continuous_section() {
    let pages = placed(&typst(&between_lines(lines(1..=11))));
    let [first, second] = &pages[0];

    assert_eq!(pages.len(), 1);
    assert_eq!(texts(first)[1..7], numbered(1..=6));
    assert_eq!(texts(second), numbered(7..=11));
    assert_near(
        first.last().expect("the last line").baseline_pt - first[0].baseline_pt,
        7.0 * 12.0,
        "the next section starts below the taller column",
    );
    assert_eq!(texts(first)[7], "Below");
}

#[test]
fn balancing_tries_multiples_of_the_lowest_line() {
    let line_of = |number: usize, height_pt: usize| {
        paragraph(
            &format!(
                r#"<w:spacing w:before="0" w:after="0" w:line="{}" w:lineRule="exact"/>"#,
                height_pt * 20
            ),
            &run(&format!("L{number}")),
        )
    };
    let heights = |parts: &[(usize, usize)]| -> Vec<usize> {
        parts
            .iter()
            .flat_map(|(count, height_pt)| vec![*height_pt; *count])
            .collect()
    };
    // Word's own division of these lines. Seven lines of 17pt, for one, would leave
    // 129pt for the second column, but the first height tried from there on is 136pt.
    for (heights_pt, stay) in [
        (heights(&[(11, 17), (1, 61)]), 8),
        (heights(&[(11, 17), (1, 80)]), 8),
        (heights(&[(11, 17), (1, 90)]), 9),
        (heights(&[(9, 20), (1, 12), (1, 50)]), 6),
        (heights(&[(9, 20), (1, 50), (1, 20)]), 7),
        (heights(&[(1, 28), (12, 12), (1, 60)]), 8),
    ] {
        let content: String = heights_pt
            .iter()
            .enumerate()
            .map(|(index, height_pt)| line_of(index + 1, *height_pt))
            .collect();
        let pages = placed(&typst(&between_lines(content)));
        assert_eq!(
            texts(&pages[0][1]),
            numbered(stay + 1..=heights_pt.len()),
            "lines of {heights_pt:?}"
        );
    }
}

#[test]
fn a_column_break_goes_on_from_where_the_text_before_it_ended() {
    let content =
        lines(1..=19) + &paragraph(EXACT_LINES, &(run("L20") + COLUMN_BREAK + &run("Next")));
    let pages = placed(&typst(&[(content, UNEQUAL, "nextPage")]));

    assert_eq!(texts(&pages[0][0]), numbered(1..=16));
    assert_eq!(texts(&pages[0][1]), numbered(17..=20));
    assert_eq!(texts(&pages[1][0]), ["Next"]);
}

#[test]
fn a_column_break_keeps_the_columns_of_its_page_unbalanced() {
    let content = line("One")
        + &paragraph(EXACT_LINES, &(run("Two") + COLUMN_BREAK + &run("Three")))
        + &lines(1..=7);
    let pages = placed(&typst(&between_lines(content)));

    assert_eq!(texts(&pages[0][0]), ["Above", "One", "Two", "Below"]);
    assert_eq!(pages[0][1].len(), 8);
    assert_near(
        pages[0][0][3].baseline_pt - pages[0][0][0].baseline_pt,
        9.0 * 12.0,
        "the next section starts below the taller column",
    );
}

#[test]
fn a_column_break_leaves_the_line_of_its_paragraph_mark() {
    let top_pt = |content: String| {
        let pages = placed(&typst(&[(content, UNEQUAL, "nextPage")]));
        let [first, second] = &pages[0];
        assert_eq!(texts(first), ["One"]);
        assert_eq!(texts(second), ["Two"]);
        second[0].baseline_pt - first[0].baseline_pt
    };
    // Alone in its paragraph, and at the end of one: the mark stands on the next
    // column's first line. Within the text it does not.
    let alone = line("One") + &paragraph(EXACT_LINES, COLUMN_BREAK) + &line("Two");
    let at_end = paragraph(EXACT_LINES, &(run("One") + COLUMN_BREAK)) + &line("Two");
    let within = paragraph(EXACT_LINES, &(run("One") + COLUMN_BREAK + &run("Two")));
    assert_near(top_pt(alone), 12.0, "a break alone in its paragraph");
    assert_near(top_pt(at_end), 12.0, "a break at the end of its paragraph");
    assert_near(top_pt(within), 0.0, "a break within its paragraph");
}

#[test]
fn the_space_before_a_column_shows_only_below_the_top_of_a_page() {
    let content = || {
        paragraph(
            r#"<w:spacing w:before="0" w:after="160" w:line="240" w:lineRule="exact"/>"#,
            &(run("One")),
        ) + &paragraph(
            r#"<w:spacing w:before="400" w:after="0" w:line="240" w:lineRule="exact"/>"#,
            &(COLUMN_BREAK.to_owned() + &run("Two")),
        )
    };
    let gap_pt = |output: &TypstOutput, first: usize| {
        let pages = placed(output);
        pages[0][1][0].baseline_pt - pages[0][0][first].baseline_pt
    };
    let below = typst(&between_lines(content()));
    assert_near(gap_pt(&below, 1), 20.0 - 8.0, "below another section");
    let at_top = typst(&[(content(), UNEQUAL, "nextPage")]);
    assert_near(gap_pt(&at_top, 0), 0.0, "at the top of the page");
}

#[test]
fn a_rule_stands_in_the_middle_of_the_gap_over_the_taller_column() {
    let mut sections = between_lines(lines(1..=11));
    sections[1].1 = UNEQUAL_WITH_RULE;
    let output = typst(&sections);
    let rules: Vec<(f64, f64, f64, f64)> =
        compiled_paint_sequence(&output.source, &output.images, 0)
            .expect("the page is there")
            .into_iter()
            .filter(|item| item.kind == PaintedKind::Shape && item.stroke.is_some())
            .map(|item| item.bounds)
            .collect();

    assert_eq!(rules.len(), 1, "{rules:?}");
    assert_near(
        (rules[0].0 + rules[0].2) / 2.0,
        160.0,
        "between the columns",
    );
    assert_near(rules[0].3 - rules[0].1, 6.0 * 12.0, "as tall as six lines");
}

#[test]
fn columns_with_a_rule_start_on_the_page_of_the_text_above_them() {
    let mut sections = between_lines(lines(1..=40));
    sections[1].1 = UNEQUAL_WITH_RULE;
    let pages = placed(&typst(&sections));

    assert_eq!(pages.len(), 2);
    assert_eq!(texts(&pages[0][0])[0], "Above");
    assert_eq!(texts(&pages[0][0])[1..], numbered(1..=15));
    assert_eq!(texts(&pages[0][1]), numbered(16..=30));
    assert_eq!(texts(&pages[1][0])[..5], numbered(31..=35));
    assert_eq!(texts(&pages[1][1]), numbered(36..=40));
}

#[test]
fn a_table_goes_on_in_the_next_column_below_its_header() {
    let row = |text: &str, properties: &str| {
        format!(
            r#"<w:tr><w:trPr>{properties}</w:trPr><w:tc><w:tcPr><w:tcW w:w="1600" w:type="dxa"/></w:tcPr>{}</w:tc></w:tr>"#,
            line(text)
        )
    };
    let rows: String = (1..=20)
        .map(|number| row(&format!("L{number}"), ""))
        .collect();
    let table = format!(
        r#"<w:tbl><w:tblPr><w:tblW w:w="1600" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="1600"/></w:tblGrid>{}{rows}</w:tbl>"#,
        row("Head", "<w:tblHeader/>")
    );
    let pages = placed(&typst(&[(table + &line("End"), UNEQUAL, "nextPage")]));

    let mut first = vec!["Head".to_owned()];
    first.extend(numbered(1..=15));
    assert_eq!(texts(&pages[0][0]), first);
    let mut second = vec!["Head".to_owned()];
    second.extend(numbered(16..=20));
    second.push("End".to_owned());
    assert_eq!(texts(&pages[0][1]), second);
}

#[test]
fn a_list_goes_on_counting_in_the_next_column() {
    let items: String = (1..=20)
        .map(|number| {
            paragraph(
                &format!(
                    r#"<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>{EXACT_LINES}"#
                ),
                &run(&format!("L{number}")),
            )
        })
        .collect();
    let pages = placed(&typst(&[(items, UNEQUAL, "nextPage")]));

    assert_eq!(pages[0][0].len(), 16);
    let second: Vec<String> = (17..=20)
        .map(|number| format!("{number}.L{number}"))
        .collect();
    assert_eq!(texts(&pages[0][1]), second);
    assert_near(
        pages[0][1][0].left_pt,
        COLUMN_LEFT_PT[1],
        "the numbers stand at the column's edge",
    );
}

#[test]
fn a_wide_picture_ends_in_the_middle_of_the_gap() {
    // 200pt x 40pt, in a column of 100pt.
    let picture = r#"<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="2540000" cy="508000"/><wp:docPr id="1" name="Picture"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="1" name="Picture"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="picture"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="2540000" cy="508000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>"#;
    let output = typst(&[(paragraph("", picture) + &line("After"), UNEQUAL, "nextPage")]);
    let boxes = compiled_image_boxes(&output.source, &output.images, 0).expect("one page");

    assert_eq!(boxes.len(), 1);
    assert_near(boxes[0].corners[1].0, 250.0, "the picture keeps its size");
    let clip = boxes[0].clip.expect("the picture is clipped");
    assert_near(clip.2, 160.0, "the middle of the gap");
}

#[test]
fn the_columns_end_above_the_notes_of_their_page() {
    let note = r#"<w:r><w:footnoteReference w:id="1"/></w:r>"#;
    let content = paragraph(EXACT_LINES, &(run("L1") + note)) + &lines(2..=40);
    let pages = placed(&typst(&[(content, UNEQUAL, "nextPage")]));

    assert_eq!(pages.len(), 2);
    let first: Vec<&Line> = pages[0].iter().flatten().collect();
    let note = first
        .iter()
        .find(|line| line.text.contains("Note"))
        .expect("the note stands on the page of its mark");
    assert!(
        first
            .iter()
            .filter(|line| line.text.starts_with('L'))
            .all(|line| line.baseline_pt < note.baseline_pt),
        "{first:?}"
    );
    let on_first = first
        .iter()
        .filter(|line| line.text.starts_with('L'))
        .count();
    assert_eq!(
        texts(&pages[1][0]),
        numbered(on_first + 1..=40),
        "no line is lost"
    );
}

/// The columns of each section's page.
fn column_layouts(sections: &[(String, &str, &str)]) -> Vec<Option<ColumnLayout>> {
    document(sections)
        .pages
        .into_iter()
        .map(|page| match page {
            Page::Flow(page) | Page::FlowContinuous(page) => page.columns,
            _ => panic!("a flow page"),
        })
        .collect()
}

#[test]
fn the_columns_before_a_tracked_change_are_no_columns_of_a_section() {
    let changed = r#"<w:cols w:space="720"/><w:sectPrChange w:id="9" w:author="A"><w:sectPr><w:cols w:num="2" w:space="720" w:equalWidth="0"><w:col w:w="2000" w:space="400"/><w:col w:w="3600"/></w:cols></w:sectPr></w:sectPrChange>"#;
    let layouts = column_layouts(&[
        (line("One"), changed, "nextPage"),
        (line("Two"), ONE_COLUMN, "nextPage"),
        (line("Three"), UNEQUAL, "nextPage"),
    ]);

    assert!(layouts[0].is_none() && layouts[1].is_none(), "{layouts:?}");
    let last = layouts[2].as_ref().expect("the last section has columns");
    assert_eq!(
        last.column_widths.as_deref(),
        Some([100.0, 180.0].as_slice())
    );
    assert_eq!(last.column_gaps.as_deref(), Some([20.0].as_slice()));
}

#[test]
fn a_column_without_a_positive_width_makes_the_columns_equal() {
    let columns = r#"<w:cols w:num="2" w:space="794" w:equalWidth="0"><w:col w:w="5606" w:space="-1"/><w:col w:w="-1"/></w:cols>"#;
    let layouts = column_layouts(&[(line("One"), columns, "nextPage")]);

    let columns = layouts[0].as_ref().expect("the section has columns");
    assert_eq!(columns.num_columns, 2);
    assert!(columns.column_widths.is_none(), "{columns:?}");
    assert!((columns.spacing - 39.7).abs() < 0.01, "{columns:?}");
}

/// How wide the columns of a table are that states `width`, in the column after `before`.
fn table_width_pt(before: &str, width: &str, columns: &str) -> f64 {
    let cell = format!(
        r#"<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>{}</w:tc>"#,
        line("Cell")
    );
    let content = format!(
        r#"{before}<w:tbl><w:tblPr>{width}</w:tblPr><w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid><w:tr>{cell}{cell}</w:tr></w:tbl>{}"#,
        line("End")
    );
    // The breaks of the section before it count for no table of this one.
    let document = document(&[
        (
            line("One") + &paragraph(EXACT_LINES, COLUMN_BREAK) + &line("Two"),
            columns,
            "nextPage",
        ),
        (content, columns, "continuous"),
    ]);
    let Page::FlowContinuous(page) = &document.pages[1] else {
        panic!("a flow page");
    };
    page.content
        .iter()
        .find_map(|block| match block {
            Block::Table(table) => Some(table.column_widths.iter().sum()),
            _ => None,
        })
        .expect("the table is there")
}

#[test]
fn a_table_without_a_width_of_its_own_is_as_wide_as_its_column() {
    let automatic = r#"<w:tblW w:w="0" w:type="auto"/>"#;
    let second_column = paragraph(EXACT_LINES, COLUMN_BREAK);
    for (before, width, columns, expected_pt) in [
        ("", automatic, UNEQUAL, 100.0),
        (second_column.as_str(), automatic, UNEQUAL, 180.0),
        // A share is one of the first column's width, whichever the table is in.
        (
            second_column.as_str(),
            r#"<w:tblW w:w="4000" w:type="pct"/>"#,
            UNEQUAL,
            80.0,
        ),
        ("", r#"<w:tblW w:w="8000" w:type="dxa"/>"#, UNEQUAL, 400.0),
        (
            "",
            r#"<w:tblW w:w="0" w:type="auto"/><w:tblLayout w:type="fixed"/>"#,
            UNEQUAL,
            400.0,
        ),
        ("", automatic, ONE_COLUMN, 400.0),
    ] {
        let width_pt = table_width_pt(before, width, columns);
        assert!(
            (width_pt - expected_pt).abs() < 0.5,
            "{width} is {width_pt}pt wide, expected {expected_pt}pt"
        );
    }
}

#[test]
fn equal_columns_that_state_their_widths_are_set_like_other_equal_columns() {
    let source = |columns: &str| typst(&[(lines(1..=40), columns, "nextPage")]).source;
    assert_eq!(
        source(
            r#"<w:cols w:num="2" w:space="400" w:equalWidth="0"><w:col w:w="2800" w:space="400"/><w:col w:w="2800"/></w:cols>"#
        ),
        source(r#"<w:cols w:num="2" w:space="400"/>"#)
    );
}
