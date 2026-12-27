//! Where the lines of a Word document end inside a word (issues #2297, #2421, #3041 and
//! #3042). The lines are those of Word 16.118 for Mac in a narrow table cell. The text is
//! set in the bundled default font, so every host lays it out alike.

use super::*;
use crate::render::pdf::{
    PlacedGlyphRun, compiled_glyph_runs, glyph_advances_em_with_typst_fallback,
};

const FAMILY: &str = "Libertinus Serif";
const SIZE_PT: f64 = 10.0;

fn run(text: &str) -> Run {
    Run {
        text: text.to_string(),
        style: TextStyle {
            font_family: Some(FAMILY.to_string()),
            font_size: Some(SIZE_PT),
            ..TextStyle::default()
        },
        href: None,
        footnote: None,
        inline_box: None,
    }
}

fn width_pt(text: &str) -> f64 {
    glyph_advances_em_with_typst_fallback(&[FAMILY.into()], false, false, text)
        .expect("the bundled font has these characters")
        .iter()
        .sum::<f64>()
        * SIZE_PT
}

/// `runs` in a column `width_pt` wide.
fn column(runs: Vec<Run>, width_pt: f64) -> Block {
    let page_width_pt: f64 = PageSize::default().width - 2.0 * Margins::default().left;
    Block::Paragraph(Paragraph {
        style: ParagraphStyle {
            indent_right: Some(page_width_pt - width_pt),
            ..ParagraphStyle::default()
        },
        runs,
    })
}

/// The lines of the first page of `document`. A run that starts left of the end of the
/// one before it starts a line.
fn lines_of(document: &Document) -> Vec<String> {
    let source: String = generate_typst(document).unwrap().source;
    let mut lines: Vec<String> = Vec::new();
    let mut end_pt: f64 = f64::INFINITY;
    for PlacedGlyphRun {
        left_pt,
        text,
        advances_pt,
    } in compiled_glyph_runs(&source, 0, true).unwrap()
    {
        if left_pt < end_pt - 1.0 {
            lines.push(String::new());
        }
        lines
            .last_mut()
            .expect("the first run starts a line")
            .push_str(&text);
        end_pt = left_pt + advances_pt.iter().sum::<f64>();
    }
    lines
        .iter()
        .map(|line| line.trim_end().to_string())
        .collect()
}

fn lines(runs: Vec<Run>, width_pt: f64) -> Vec<String> {
    lines_of(&make_doc(vec![make_flow_page(vec![column(
        runs, width_pt,
    )])]))
}

/// The lines of "word", `before` and `after` where only "word" and `before` fit on one.
fn lines_at(before: &str, after: &str) -> Vec<String> {
    lines(
        vec![run(&format!("word {before}{after}"))],
        width_pt(&format!("word {before}")) + 0.5,
    )
}

#[test]
fn a_line_ends_after_a_hyphen_before_any_character_but_a_few() {
    for after in [
        "2027",
        "5.25",
        "½ mile",
        "-",
        "--",
        "–x",
        "/x",
        "|x",
        "…",
        "\"",
        "'x",
        "“x”",
        "‘x’",
        "«x»",
        "»x",
        "abcd",
        "(x)",
        "[x]",
        "{x}",
        "\\x",
        "$5",
        "+5",
        "*x",
        "—x",
        "летний",
        "\u{2010}x",
    ] {
        assert_eq!(
            lines_at("kind-", after),
            ["word kind-", after],
            "before {after:?}"
        );
    }
    for after in [
        "”x", "’x", ")x", "]x", "}x", ":x", ";x", "!x", "?x", ".5", ",5", "%x", "°x", "\u{A0}x",
    ] {
        let kept: String = format!("kind-{after}");
        assert_eq!(
            lines_at("kind-", after),
            ["word", kept.as_str()],
            "before {after:?}"
        );
    }
}

#[test]
fn a_hyphen_that_opens_a_word_or_follows_another_ends_a_line_too() {
    assert_eq!(lines_at("-", "5.25"), ["word -", "5.25"]);
    assert_eq!(lines_at("(-", "123"), ["word (-", "123"]);
    assert_eq!(lines_at("12--", "3456"), ["word 12--", "3456"]);
    assert_eq!(lines_at("12\u{2010}", "3456"), ["word 12\u{2010}", "3456"]);
    let width: f64 = width_pt("----------") + 0.5;
    assert_eq!(
        lines(vec![run(&"-".repeat(25))], width),
        ["----------", "----------", "-----"]
    );
}

#[test]
fn no_line_ends_between_two_marks_in_a_word() {
    for before in [":", ";", ",", ".", ")", "]", "%", "°", "\\", "$", "€", "+"] {
        for after in ["(x)", "[x]", "%", "\\x", "$5", "+5", "°C"] {
            let before: String = format!("kind{before}");
            let kept: String = format!("{before}{after}");
            assert_eq!(lines_at(&before, after), ["word", kept.as_str()]);
        }
    }
}

#[test]
fn no_line_ends_after_a_slash_or_another_mark_in_a_word() {
    for mark in ["/", "?", "!", "…", "}", "|"] {
        for after in ["later", "2027", "(x)", "[x]", "$5", "\\x", "@x", "#x"] {
            let before: String = format!("kind{mark}");
            let kept: String = format!("{before}{after}");
            assert_eq!(lines_at(&before, after), ["word", kept.as_str()]);
        }
        // Between two words, as ever.
        let before: String = format!("kind{mark}");
        assert_eq!(
            lines_at(&before, " later"),
            [format!("word {before}").as_str(), "later"]
        );
    }
}

/// An address moves to the next line like a word, and ends a line at its hyphens alone.
#[test]
fn an_address_is_a_word_like_any_other() {
    for address in [
        "https://www.example.org/path/file.html",
        "www.example.org/path/file2021.pdf?a=1&b=2",
        "http://example.org/a/b#part%20one",
    ] {
        let width: f64 = width_pt(address) + 10.0;
        assert_eq!(
            lines(vec![run(&format!("Read {address} today."))], width),
            ["Read", address, "today."]
        );
    }
    assert_eq!(
        lines_at("https://www.example.org/one-", "2021/file"),
        ["word https://www.example.org/one-", "2021/file"]
    );
}

#[test]
fn the_character_after_a_hyphen_can_stand_in_another_run() {
    let of = |texts: [&str; 3]| -> Vec<String> {
        let mut runs: Vec<Run> = texts.map(run).to_vec();
        runs[1].style.bold = Some(true);
        lines(runs, width_pt("word 2021-") + 2.0)
    };
    assert_eq!(of(["word ", "2021-", "2027"]), ["word 2021-", "2027"]);
    assert_eq!(of(["word 2021", "-", "2027"]), ["word 2021-", "2027"]);
    assert_eq!(of(["word 2021", "", "-)2027"]), ["word", "2021-)2027"]);
    assert_eq!(of(["word 2021", "/", "later"]), ["word", "2021/later"]);
}

/// Only a part between two hyphens that is wider than a line is cut (issue #3042).
#[test]
fn a_long_word_is_cut_between_its_hyphens() {
    let width: f64 = width_pt("franco-alemany-") + 1.0;
    assert_eq!(
        lines(vec![run("franco-alemany-suisse")], width),
        ["franco-alemany-", "suisse"]
    );
    assert_eq!(lines(vec![run("21-2027000000000000000")], width)[0], "21-");
    let lines: Vec<String> = lines(vec![run("a-qwertyuiopasdfghjklzxcvbnm-ab")], width);
    assert_eq!(lines[0], "a-");
    assert!(
        lines[1].starts_with("qwertyuiop") && !lines[1].ends_with('-'),
        "{lines:?}"
    );
    assert!(lines[2].ends_with("nm-"), "{lines:?}");
    assert_eq!(lines[3], "ab");
    assert_eq!(lines.concat(), "a-qwertyuiopasdfghjklzxcvbnm-ab");
}

/// Word cuts a word wider than its line between two characters. Where that is not done,
/// the line still ends at a slash and no text leaves the column.
#[test]
fn a_word_that_is_too_wide_and_not_cut_ends_lines_at_its_slashes() {
    let width: f64 = width_pt("министерство/") + 1.0;
    assert_eq!(
        lines(vec![run("министерство/департамент/отдел")], width),
        ["министерство/", "департамент/", "отдел"]
    );
    let mut address: Run = run("www.example.org/some/longer/path");
    address.style.letter_spacing = Some(1.0);
    assert!(lines(vec![address], width).len() > 2);
}

/// A Korean word is kept whole, but for its hyphens.
#[test]
fn a_korean_word_ends_a_line_after_its_hyphen() {
    let source = |text: &str| -> String {
        generate_typst(&make_doc(vec![make_flow_page(vec![column(
            vec![run(text)],
            300.0,
        )])]))
        .unwrap()
        .source
    };
    let hyphenated: String = source("가나-다라마바 2021-2027");
    assert!(hyphenated.contains("가나\\-]"), "{hyphenated}");
    assert!(hyphenated.contains("[다라마바]"), "{hyphenated}");
    assert!(source("가나-)다라").contains("가나\\-)다라]"));
}

/// Slides and sheets have rules of their own.
#[test]
fn the_marks_are_for_word_alone() {
    let text = "and/or 2021-2027 www.example.org/path";
    let document = make_doc(vec![make_fixed_page(
        400.0,
        300.0,
        vec![make_text_box(0.0, 0.0, 300.0, 50.0, text)],
    )]);
    let source: String = generate_typst(&document).unwrap().source;
    assert!(source.contains("2027"), "{source}");
    assert!(
        !source.contains(['\u{200B}', '\u{2060}', '\u{FE00}']),
        "{source}"
    );
}

/// The entry of a heading in the table of contents, the heading and its bookmark.
#[test]
fn the_marks_leave_the_text_of_the_pdf() {
    let text = "COVID-19 and/or 2021-2027, www.example.org/a-1";
    let mut heading: Block = column(vec![run(text)], 400.0);
    if let Block::Paragraph(paragraph) = &mut heading {
        paragraph.style.heading_level = Some(1);
    }
    let document: Document = make_doc(vec![make_flow_page(vec![
        Block::TableOfContents(crate::ir::TableOfContents::Headings { depth: 3 }),
        heading,
    ])]);
    let page: String = lines_of(&document).concat();
    assert_eq!(page.matches(text).count(), 2, "{page:?}");

    let output = generate_typst(&document).unwrap();
    assert!(output.source.contains('\u{200B}') && output.source.contains('\u{2060}'));
    let pdf: Vec<u8> =
        crate::render::pdf::compile_to_pdf(&output.source, &output.images, None, &[], true, false)
            .unwrap();
    let toc = pdf_extract::Document::load_mem(&pdf)
        .unwrap()
        .get_toc()
        .unwrap();
    let titles: Vec<&str> = toc.toc.iter().map(|entry| entry.title.as_str()).collect();
    assert_eq!(titles, [text]);
}
