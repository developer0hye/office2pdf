//! The marks of notes, at the reference and in the note, as Word 16.118 for Mac prints them.

use super::*;
use crate::render::pdf::{PlacedTextRun, compiled_text_runs};

const NAMESPACE: &str = r#"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main""#;

const STYLES: &str = r#"<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="22"/></w:rPr></w:rPrDefault></w:docDefaults>
<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>
<w:style w:type="paragraph" w:styleId="Large"><w:name w:val="Large"/><w:rPr><w:b/><w:color w:val="1F3864"/><w:sz w:val="32"/></w:rPr></w:style>
<w:style w:type="paragraph" w:styleId="FootnoteText"><w:name w:val="footnote text"/><w:rPr><w:sz w:val="20"/></w:rPr></w:style>
<w:style w:type="character" w:styleId="FootnoteReference"><w:name w:val="footnote reference"/><w:rPr><w:vertAlign w:val="superscript"/></w:rPr></w:style>"#;

/// The format in which Word writes the marks.
const REFERENCE: &str = r#"<w:rStyle w:val="FootnoteReference"/>"#;

/// The number in the text of a note.
const NUMBER: &str = "<w:footnoteRef/>";

/// A document of `body` whose notes 1, 2 and so on have the runs `notes`.
fn document(body: &str, notes: &[String]) -> Vec<u8> {
    document_with_parts(&format!("{body}<w:sectPr/>"), notes, &[])
}

/// The document of `body`, which states its last section, with more `parts`.
fn document_with_parts(body: &str, notes: &[String], parts: &[(&str, &[u8])]) -> Vec<u8> {
    build_docx_with_notes_and_parts(
        &format!("<w:document {NAMESPACE}><w:body>{body}</w:body></w:document>"),
        &format!("<w:styles {NAMESPACE}>{STYLES}</w:styles>"),
        &notes_part("footnote", notes),
        parts,
    )
}

fn notes_part(kind: &str, notes: &[String]) -> String {
    let notes: String = notes
        .iter()
        .enumerate()
        .map(|(index, runs)| {
            let paragraph: String = paragraph(r#"<w:pStyle w:val="FootnoteText"/>"#, runs);
            format!(r#"<w:{kind} w:id="{}">{paragraph}</w:{kind}>"#, index + 1)
        })
        .collect();
    format!("<w:{kind}s {NAMESPACE}>{notes}</w:{kind}s>")
}

fn paragraph(properties: &str, runs: &str) -> String {
    format!("<w:p><w:pPr>{properties}</w:pPr>{runs}</w:p>")
}

fn run(format: &str, content: &str) -> String {
    format!("<w:r><w:rPr>{format}</w:rPr>{content}</w:r>")
}

fn text(content: &str) -> String {
    text_in("", content)
}

fn text_in(format: &str, content: &str) -> String {
    run(
        format,
        &format!(r#"<w:t xml:space="preserve">{content}</w:t>"#),
    )
}

fn reference_in(format: &str, id: usize) -> String {
    run(format, &format!(r#"<w:footnoteReference w:id="{id}"/>"#))
}

fn reference(id: usize) -> String {
    reference_in(REFERENCE, id)
}

/// The text of the first page in lines, which stand at the same height.
fn placed_lines(data: &[u8]) -> Vec<Vec<PlacedTextRun>> {
    placed_lines_of_page(data, 0)
}

fn placed_lines_of_page(data: &[u8], page: usize) -> Vec<Vec<PlacedTextRun>> {
    let (document, _) = DocxParser.parse(data, &ConvertOptions::default()).unwrap();
    let source: String = crate::render::typst_gen::generate_typst(&document)
        .unwrap()
        .source;
    let mut lines: Vec<Vec<PlacedTextRun>> = Vec::new();
    for run in compiled_text_runs(&source, page).unwrap() {
        match lines.last_mut() {
            Some(line)
                if (line[0].baseline_pt - run.baseline_pt).abs() < 9.0
                    && line[line.len() - 1].left_pt < run.left_pt =>
            {
                line.push(run);
            }
            _ => lines.push(vec![run]),
        }
    }
    lines
}

fn line_texts(data: &[u8]) -> Vec<String> {
    line_texts_of_page(data, 0)
}

fn line_texts_of_page(data: &[u8], page: usize) -> Vec<String> {
    placed_lines_of_page(data, page)
        .iter()
        .map(|line| line.iter().map(|run| run.text.as_str()).collect())
        .collect()
}

/// What shows of each character of a line, from the start of the line.
fn look(line: &[PlacedTextRun]) -> Vec<String> {
    line.iter()
        .flat_map(|run| {
            run.text
                .chars()
                .zip(&run.glyph_x_offsets_pt)
                .map(move |(character, _)| {
                    format!(
                        "{character} {} {} {:.2} {:?} {:.2}",
                        run.family,
                        run.font_weight,
                        run.font_size_pt,
                        run.fill_rgba,
                        run.baseline_pt - line[0].baseline_pt
                    )
                })
        })
        .collect()
}

/// Word prints both marks of a note as text of the runs that hold them (issue #2137).
#[test]
fn the_number_of_a_note_looks_like_text_in_the_format_of_its_run() {
    let script = |value: &str| format!(r#"<w:vertAlign w:val="{value}"/>"#);
    let red_times: String = format!(
        r#"<w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/><w:b/><w:color w:val="C00000"/><w:sz w:val="28"/>{}"#,
        script("superscript")
    );
    let on_baseline: String = REFERENCE.to_string() + &script("baseline");
    for format in [
        REFERENCE,
        "",
        &red_times,
        &script("subscript"),
        &on_baseline,
        r#"<w:rStyle w:val="FootnoteReference"/><w:i/><w:sz w:val="16"/>"#,
    ] {
        for style in ["Normal", "Large"] {
            let style: String = format!(r#"<w:pStyle w:val="{style}"/>"#);
            let with_note: Vec<u8> = document(
                &paragraph(&style, &(text("a") + &reference_in(format, 1) + &text("b"))),
                &[text("a") + &run(format, NUMBER) + &text("b")],
            );
            let with_text: Vec<u8> = document(
                &paragraph(
                    &style,
                    &(text("a") + &text_in(format, "1") + &text("b") + &reference(1)),
                ),
                &[text("a") + &text_in(format, "1") + &text("b")],
            );
            let (marked, written) = (placed_lines(&with_note), placed_lines(&with_text));
            assert_eq!(marked.len(), 2, "{format}");
            for place in 0..2 {
                assert_eq!(
                    look(&marked[place]),
                    look(&written[place])[..3],
                    "{format} {style}"
                );
            }
        }
    }
}

/// Word prints the number of a note where the note has its `w:footnoteRef`, however often
/// that is, and the blanks beside it (issue #2137).
#[test]
fn a_note_has_its_number_where_its_text_says() {
    let number: String = run(REFERENCE, NUMBER);
    let notes: [String; 5] = [
        number.clone() + &text(" at the start"),
        text("in ") + &number + &text(" the middle"),
        number.clone() + &text(" and ") + &number,
        text("nowhere"),
        run(
            "",
            &format!(r#"{NUMBER}<w:t xml:space="preserve"> in a run</w:t>"#),
        ),
    ];
    let body: String = (1..=5)
        .map(|id| paragraph("", &(text("Line") + &reference(id))))
        .collect();
    let lines: Vec<Vec<PlacedTextRun>> = placed_lines(&document(&body, &notes));
    let texts: Vec<String> = lines
        .iter()
        .map(|line| line.iter().map(|run| run.text.as_str()).collect())
        .collect();
    assert_eq!(
        texts,
        [
            "Line1",
            "Line2",
            "Line3",
            "Line4",
            "Line5",
            "1 at the start",
            "in 2 the middle",
            "3 and 3",
            "nowhere",
            "5 in a run",
        ]
    );
    for line in &lines[5..] {
        assert!(
            (line[0].left_pt - lines[0][0].left_pt).abs() < 0.01,
            "a note starts where the text of the page does: {line:?}"
        );
    }
}

/// `paragraphs`, each its properties and its runs, as the content of a note.
fn note_of(paragraphs: &[(&str, &str)]) -> String {
    paragraphs
        .iter()
        .map(|(properties, runs)| match *properties {
            "" => runs.to_string(),
            _ => format!("<w:pPr>{properties}</w:pPr>{runs}"),
        })
        .collect::<Vec<String>>()
        .join("</w:p><w:p>")
}

/// The paragraphs of a note start on lines of their own, and a tab keeps the words beside it
/// apart (issue #2138).
#[test]
fn a_note_keeps_its_paragraphs_and_tabs() {
    let body: String = paragraph("", &(text("Line") + &reference(1) + &reference(2)));
    let number: String = run(REFERENCE, NUMBER);
    let tab: String = run("", "<w:tab/>");
    let tab_stop = r#"<w:tabs><w:tab w:val="left" w:pos="360"/></w:tabs>"#;
    let large = r#"<w:pStyle w:val="Large"/>"#;
    let notes: [String; 2] = [
        note_of(&[
            ("", &(number.clone() + &tab + &text("one"))),
            (tab_stop, &text("two")),
            ("", ""),
        ]),
        note_of(&[
            ("", &(number + &text(" three"))),
            ("", ""),
            (large, &text("four")),
        ]),
    ];
    let lines: Vec<Vec<PlacedTextRun>> = placed_lines(&document(&body, &notes));
    let texts: Vec<String> = lines
        .iter()
        .map(|line| line.iter().map(|run| run.text.as_str()).collect())
        .collect();
    assert_eq!(texts, ["Line12", "1 one", "two", "2 three", "four"]);
    let baselines: Vec<f64> = lines[3..]
        .iter()
        .map(|line| line[line.len() - 1].baseline_pt)
        .collect();
    assert!(
        baselines[1] - baselines[0] > 18.0,
        "the empty paragraph is a line: {baselines:?}"
    );
    assert_eq!(
        lines[4][0].font_size_pt, 16.0,
        "a paragraph has the format of its own style"
    );
}

#[test]
fn spaces_before_a_note_reference_are_not_trailing_spaces() {
    let mark_position = |gap: &str, tail: &str| {
        let body = paragraph(
            "",
            &(text("Schedule") + &text(gap) + &reference(1) + &text(tail)),
        );
        let note = run(REFERENCE, NUMBER) + &text(" See appendix");
        let lines = placed_lines(&document(&body, &[note]));
        let mark = lines[0].iter().find(|run| run.text == "1").unwrap();
        mark.left_pt
    };
    let plain = mark_position("", "");
    let spaced = mark_position("    ", "");
    assert!(spaced > plain + 5.0, "{spaced} {plain}");
    assert!((mark_position("    ", "     ") - spaced).abs() < 0.05);
}

/// A note can have a table, with its number and its text in cells beside each other. Their
/// texts stay on one line.
#[test]
fn a_table_row_in_a_note_is_a_line() {
    let cell = |runs: &str| format!("<w:tc>{}</w:tc>", paragraph("", runs));
    let row = |cells: &str| format!("<w:tr>{cells}</w:tr>");
    let table: String = row(&(cell(&run(REFERENCE, NUMBER)) + &cell(&text("one"))))
        + &row(&(cell("") + &cell(&text("two"))));
    // The paragraph that the note starts with is empty.
    let note: String = format!("</w:p><w:tbl>{table}</w:tbl><w:p>{}", text("behind"));
    let body: String = paragraph("", &(text("Line") + &reference(1)));
    assert_eq!(
        line_texts(&document(&body, &[note])),
        ["Line1", "1 one", " two", "behind"]
    );
}

/// Word prints the blanks beside a reference (issue #2137).
#[test]
fn a_reference_keeps_the_spaces_beside_it() {
    let body: String = paragraph(
        "",
        &(text("a ") + &reference(1) + &text(" b ") + &reference(2) + &reference(3) + &text("c")),
    );
    let notes: [String; 3] = std::array::from_fn(|_| run(REFERENCE, NUMBER) + &text("n"));
    assert_eq!(
        line_texts(&document(&body, &notes)),
        ["a 1 b 23c", "1n", "2n", "3n"]
    );
}

/// The links of `pdf`, each as the left edges of its rectangle and of its target, and the
/// distances of both from the bottom of the page.
fn links(pdf: &[u8]) -> Vec<[f64; 4]> {
    let pdf: String = pdf.iter().map(|&byte| char::from(byte)).collect();
    let numbers = |text: &str| -> Vec<f64> {
        text.split(|ch: char| !(ch.is_ascii_digit() || ch == '.'))
            .filter_map(|number| number.parse().ok())
            .collect()
    };
    let up_to = |text: &str, end: char| -> String { text[..text.find(end).unwrap()].to_string() };
    pdf.split("/Subtype/Link/Rect[")
        .skip(1)
        .map(|link| {
            let place: Vec<f64> = numbers(&up_to(link, ']'));
            let (_, target) = link.split_once("/Dest ").expect("a place of the document");
            let object: String = format!("\n{} 0 obj", up_to(target, ' '));
            let (_, target) = pdf.split_once(&object).expect("the target of the link");
            let (_, target) = target.split_once("/XYZ").expect("a point");
            let target: Vec<f64> = numbers(&up_to(target, ']'));
            [place[0], target[0], place[3], target[1]]
        })
        .collect()
}

/// A click on the number at a reference shows its note, and a click on that of the note
/// goes back, in a PDF with tags and in one without.
#[test]
fn the_two_marks_of_a_note_lead_to_each_other() {
    let body: String = (1..=2)
        .map(|id| paragraph("", &(text("Line") + &reference(id))))
        .collect();
    let notes: [String; 2] = std::array::from_fn(|_| run(REFERENCE, NUMBER) + &text(" n"));
    let data: Vec<u8> = document(&body, &notes);
    for tagged in [false, true] {
        let options = ConvertOptions {
            tagged,
            ..Default::default()
        };
        let pdf: Vec<u8> = crate::convert_bytes(&data, crate::Format::Docx, &options)
            .unwrap()
            .pdf;
        let links: Vec<[f64; 4]> = links(&pdf);
        let [first, second, first_note, second_note] = links.as_slice() else {
            panic!("a link at each mark, got {links:?}");
        };
        for (reference, note) in [(first, first_note), (second, second_note)] {
            for ([from_x, to_x, from_y, to_y], other) in [(reference, note), (note, reference)] {
                assert!((to_x - other[0]).abs() < 0.1, "{links:?}");
                assert!((to_y - other[2]).abs() < 8.0, "{links:?}");
                assert!((from_x - to_x).abs() > 5.0 && (from_y - to_y).abs() > 100.0);
            }
        }
        let count = |name: &str| {
            pdf.windows(name.len())
                .filter(|part| *part == name.as_bytes())
                .count()
        };
        let expected: usize = if tagged { 1 } else { 0 };
        assert_eq!(count("/S/Note"), 2 * expected);
        assert_eq!(
            count("/S/Lbl"),
            4 * expected,
            "each mark is the label of its link"
        );
        assert_eq!(count("/Contents(Footnote 2)"), expected);
    }
}

/// A reference to a note with a mark of its own, `after` it in its run.
fn marked_reference(id: usize, after: &str) -> String {
    let reference = format!(r#"<w:footnoteReference w:customMarkFollows="1" w:id="{id}"/>"#);
    run(REFERENCE, &(reference + after))
}

/// Word prints the mark that a note has in place of a number, and does not count the note
/// (issue #2143).
#[test]
fn a_note_with_a_mark_of_its_own_has_no_number() {
    let raised = |content: &str| text_in(REFERENCE, content);
    let deleted: String = format!(r#"<w:del w:id="9" w:author="A">{}</w:del>"#, reference(1));
    let references: [(String, &str); 9] = [
        // In the run of the reference, and in the next one.
        (marked_reference(1, "<w:t>*</w:t>"), "*"),
        (marked_reference(2, "") + &raised("†"), "†"),
        // A reader that joins runs leaves the text after the mark in its run.
        (
            marked_reference(3, "") + &raised("** and text"),
            "** and text",
        ),
        (marked_reference(4, ""), ""),
        (marked_reference(5, "") + &text(" blank"), " blank"),
        (reference(6), "1"),
        (
            reference(7).replace("w:id", r#"w:customMarkFollows="0" w:id"#) + &text("text"),
            "2text",
        ),
        // Word prints neither the mark nor the text of a hidden reference, but its note.
        (
            marked_reference(8, "<w:t>*</w:t>").replace("</w:rPr>", "<w:vanish/></w:rPr>")
                + &text(" blank"),
            " blank",
        ),
        (deleted + &reference(9), "3"),
    ];
    let body: String = references
        .iter()
        .map(|(reference, _)| paragraph("", &(text("Line ") + reference)))
        .collect();
    let own_number: String = run(REFERENCE, NUMBER);
    let notes: [String; 9] = std::array::from_fn(|index| match index {
        // Word prints the number that the next note gets.
        4 | 5 | 6 | 8 => own_number.clone() + &text(" n"),
        _ => raised("*") + &text(" n"),
    });
    let lines: Vec<String> = line_texts(&document(&body, &notes));
    let (printed, printed_notes) = lines.split_at(9);
    for ((reference, expected), line) in references.iter().zip(printed) {
        assert_eq!(line, format!("Line {expected}").trim_end(), "{reference}");
    }
    assert_eq!(
        printed_notes,
        [
            "* n", "* n", "* n", "* n", "1 n", "1 n", "2 n", "* n", "3 n"
        ]
    );
}

/// The mark is text in the format of its own run (issue #2143).
#[test]
fn a_mark_of_its_own_looks_like_text_in_the_format_of_its_run() {
    let note: [String; 1] = [text("n")];
    for (format, mark) in [
        (REFERENCE, "*"),
        ("", "[1]"),
        (
            r#"<w:b/><w:color w:val="C00000"/><w:sz w:val="28"/><w:vertAlign w:val="superscript"/>"#,
            "a",
        ),
        ("<w:smallCaps/>", "a"),
    ] {
        let marked: String = marked_reference(1, "") + &text_in(format, mark);
        let written: String = text_in(format, mark) + &marked_reference(1, "");
        let [marked, written] = [marked, written].map(|content| {
            let body: String = paragraph("", &(text("b") + &content + &text(" c")));
            look(&placed_lines(&document(&body, &note))[0])
        });
        assert_eq!(marked, written, "{format}");
    }
}

/// A mark in place of a number leads to its note like a number.
#[test]
fn a_mark_of_its_own_leads_to_its_note() {
    let body: String = paragraph("", &(text("Line") + &marked_reference(1, "<w:t>*</w:t>")));
    let data: Vec<u8> = document(&body, &[text_in(REFERENCE, "*") + &text(" n")]);
    for tagged in [false, true] {
        let options = ConvertOptions {
            tagged,
            ..Default::default()
        };
        let pdf: Vec<u8> = crate::convert_bytes(&data, crate::Format::Docx, &options)
            .unwrap()
            .pdf;
        let links: Vec<[f64; 4]> = links(&pdf);
        let [[from_x, to_x, from_y, to_y]] = links.as_slice() else {
            panic!("one link, got {links:?}");
        };
        assert!(from_x - to_x > 5.0 && from_y - to_y > 100.0, "{links:?}");
    }
}

fn property(name: &str, value: &str) -> String {
    format!(r#"<w:{name} w:val="{value}"/>"#)
}

/// The properties of notes with a format, a first number and a place to start again, each if
/// it is not empty.
fn number_properties(kind: &str, format: &str, start: &str, restart: &str) -> String {
    let properties: String = [
        ("numFmt", format),
        ("numStart", start),
        ("numRestart", restart),
    ]
    .iter()
    .filter(|(_, value)| !value.is_empty())
    .map(|(name, value)| property(name, value))
    .collect();
    format!("<w:{kind}Pr>{properties}</w:{kind}Pr>")
}

/// The properties of a section with a high page and the numbers of notes in `notes`.
fn section(notes: &str, break_type: &str) -> String {
    let break_type: String = property("type", break_type);
    format!(r#"<w:sectPr>{notes}{break_type}<w:pgSz w:w="11906" w:h="31680"/></w:sectPr>"#)
}

/// `count` notes of a number and a text.
fn numbered_notes(count: usize) -> Vec<String> {
    vec![run(REFERENCE, NUMBER) + &text(" n"); count]
}

/// Word numbers the notes of each section as its `w:footnotePr` says (issue #2873).
#[test]
fn a_section_numbers_its_notes_as_its_properties_say() {
    let numbers = |format: &str, start: &str, restart: &str| {
        number_properties("footnote", format, start, restart)
    };
    let sections: [(String, [&str; 2]); 10] = [
        (String::new(), ["1", "2"]),
        // Word adds the first number to the count of the document.
        (numbers("", "5", ""), ["7", "8"]),
        (numbers("", "", "eachSect"), ["1", "2"]),
        (numbers("", "3", "eachSect"), ["3", "4"]),
        // A section does not take the properties of the last one.
        (String::new(), ["9", "10"]),
        (numbers("upperRoman", "", ""), ["XI", "XII"]),
        (numbers("lowerLetter", "14", ""), ["z", "aa"]),
        (numbers("chicago", "4", "eachSect"), ["§", "**"]),
        (String::new(), ["17", "18"]),
        (numbers("lowerRoman", "", "eachSect"), ["i", "ii"]),
    ];
    let mut body = String::new();
    for (index, (properties, _)) in sections.iter().enumerate() {
        // What a tracked change has replaced does not count.
        let replaced: String = format!(
            r#"<w:sectPrChange w:id="1" w:author="A"><w:sectPr>{}</w:sectPr></w:sectPrChange></w:sectPr>"#,
            numbers("upperRoman", "7", "")
        );
        let section: String = section(properties, "continuous").replace("</w:sectPr>", &replaced);
        let line = |id: usize| text("Line ") + &reference(id);
        body += &paragraph("", &line(2 * index + 1));
        // The last paragraph of a section states its properties in front of its text.
        body += &if index + 1 < sections.len() {
            paragraph(&section, &line(2 * index + 2))
        } else {
            paragraph("", &line(2 * index + 2)) + &section
        };
    }
    // Word for Mac does not print the numbers that these properties of the document ask for.
    let settings: String = format!(
        "<w:settings {NAMESPACE}>{}</w:settings>",
        numbers("upperLetter", "9", "")
    );
    let data: Vec<u8> = document_with_parts(
        &body,
        &numbered_notes(20),
        &[("word/settings.xml", settings.as_bytes())],
    );
    let marks: Vec<&str> = sections.iter().flat_map(|(_, marks)| *marks).collect();
    let expected: Vec<String> = marks
        .iter()
        .map(|mark| format!("Line {mark}"))
        .chain(marks.iter().map(|mark| format!("{mark} n")))
        .collect();
    assert_eq!(line_texts(&data), expected);
}

/// The first note of each page has the first number, and a note with a mark of its own is
/// not counted (issue #2873).
#[test]
fn notes_can_count_from_the_start_of_their_page() {
    for (format, [first, second]) in [("", ["1", "2"]), ("chicago", ["*", "†"])] {
        let line = |properties: &str, id: usize| {
            paragraph(
                properties,
                &(text("Line ") + &reference(id) + &text(" end")),
            )
        };
        let numbers: String = number_properties("footnote", format, "5", "eachPage");
        let body: String = line("", 1)
            + &paragraph("", &marked_reference(2, "<w:t>x</w:t>"))
            + &line("", 3)
            + &line("<w:pageBreakBefore/>", 4)
            + &line("", 5)
            + &section(&numbers, "nextPage");
        let mut notes: Vec<String> = numbered_notes(5);
        notes[1] = text_in(REFERENCE, "x") + &text(" n");
        let data: Vec<u8> = document_with_parts(&body, &notes, &[]);
        let line = |mark: &str| format!("Line {mark} end");
        let note = |mark: &str| format!("{mark} n");
        assert_eq!(
            line_texts_of_page(&data, 0),
            [
                line(first),
                "x".to_string(),
                line(second),
                note(first),
                note("x"),
                note(second)
            ]
        );
        assert_eq!(
            line_texts_of_page(&data, 1),
            [line(first), line(second), note(first), note(second)]
        );
    }
}

/// Endnotes have their own count, in small Roman numbers if their section states no format.
#[test]
fn endnotes_and_footnotes_count_for_themselves() {
    let endnote = |id: usize| reference(id).replace("footnoteReference", "endnoteReference");
    let line = |content: String| paragraph("", &(text("Line ") + &content));
    for (properties, [first, second]) in [
        (String::new(), ["i", "ii"]),
        (number_properties("endnote", "", "3", ""), ["iii", "iv"]),
        (number_properties("endnote", "decimal", "3", ""), ["3", "4"]),
    ] {
        let body: String = line(endnote(1))
            + &line(reference(1))
            + &line(endnote(2))
            + &line(reference(2))
            + &section(&properties, "nextPage");
        let notes: Vec<String> = numbered_notes(2);
        let endnotes: String = notes_part("endnote", &notes).replace("footnoteRef/", "endnoteRef/");
        let data: Vec<u8> =
            document_with_parts(&body, &notes, &[("word/endnotes.xml", endnotes.as_bytes())]);
        assert_eq!(
            line_texts(&data)[..4],
            [first, "1", second, "2"].map(|mark| format!("Line {mark}"))
        );
    }
}
