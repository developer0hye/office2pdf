//! How high lines without letters are, and what spaces add to a line with some. Measured in
//! Word 16.118.1 for Mac (issue #2955).

use super::*;

const NAMESPACE: &str = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const LARGE: &str = r#"<w:sz w:val="60"/>"#;
const UP: &str = r#"<w:position w:val="10"/>"#;
const DOWN: &str = r#"<w:position w:val="-10"/>"#;

fn run(text: &str, properties: &str) -> String {
    format!(r#"<w:r><w:rPr>{properties}</w:rPr><w:t xml:space="preserve">{text}</w:t></w:r>"#)
}

fn line_break(properties: &str) -> String {
    format!("<w:r><w:rPr>{properties}</w:rPr><w:br/></w:r>")
}

/// How far the line below `runs` stands under the line above them, in points, in a paragraph
/// with `properties` whose mark has the character properties `mark`. All letters without a
/// size are 10pt.
fn height_pt(properties: &str, mark: &str, runs: &str) -> f64 {
    let plain = |text: &str| format!("<w:p>{}</w:p>", run(text, ""));
    placed_pt(&format!(
        "{}<w:p><w:pPr>{properties}<w:rPr>{mark}</w:rPr></w:pPr>{runs}</w:p>{}",
        plain("Above"),
        plain("Below")
    ))
}

/// How far `Below` stands under `Above` in `body`.
fn placed_pt(body: &str) -> f64 {
    let document: String =
        format!(r#"<w:document xmlns:w="{NAMESPACE}"><w:body>{body}</w:body></w:document>"#);
    let styles: String = format!(
        r#"<w:styles xmlns:w="{NAMESPACE}"><w:docDefaults><w:rPrDefault><w:rPr><w:sz w:val="20"/></w:rPr></w:rPrDefault><w:pPrDefault/></w:docDefaults><w:style w:type="paragraph" w:styleId="Heading2"><w:name w:val="heading 2"/><w:pPr><w:outlineLvl w:val="1"/></w:pPr></w:style></w:styles>"#
    );
    let source: String = typst_of(&build_docx_with_styles_xml(&document, &styles));
    let runs = crate::render::pdf::compiled_text_runs(&source, 0).unwrap();
    let baseline_pt = |text: &str| {
        runs.iter()
            .find(|run| run.text.trim() == text)
            .unwrap_or_else(|| panic!("no {text:?} on the page"))
            .baseline_pt
    };
    baseline_pt("Below") - baseline_pt("Above")
}

fn typst_of(data: &[u8]) -> String {
    let (document, _) = DocxParser.parse(data, &ConvertOptions::default()).unwrap();
    crate::render::typst_gen::generate_typst(&document)
        .unwrap()
        .source
}

fn assert_as_high(actual_pt: f64, expected_pt: f64, case: &str) {
    assert!(
        (actual_pt - expected_pt).abs() < 0.01,
        "{case}: {actual_pt}pt, expected {expected_pt}pt"
    );
}

fn spacing(line: u32, rule: &str) -> String {
    format!(r#"<w:spacing w:line="{line}" w:lineRule="{rule}"/>"#)
}

#[test]
fn large_spaces_beside_words_do_not_make_the_line_higher() {
    for line in [
        String::new(),
        spacing(360, "auto"),
        spacing(180, "auto"),
        spacing(400, "atLeast"),
    ] {
        let expected_pt: f64 = height_pt(&line, "", &run("one two", ""));
        // An ideographic space of an East Asian face is one too.
        for space in [" ", "   ", "\u{3000}"] {
            for runs in [
                format!("{}{}{}", run("one", ""), run(space, LARGE), run("two", "")),
                format!("{}{}", run(space, LARGE), run("one", "")),
                format!("{}{}", run("one", ""), run(space, LARGE)),
            ] {
                assert_as_high(height_pt(&line, "", &runs), expected_pt, &runs);
            }
        }
        let large_mark_pt: f64 = height_pt(&line, LARGE, &run("one two", ""));
        assert_as_high(large_mark_pt, expected_pt, "a large paragraph mark");
    }
}

/// A no-break space counts like a letter.
#[test]
fn a_large_no_break_space_makes_the_line_higher() {
    let height_of = |text: &str| {
        let runs: String = format!("{}{}", run("one", ""), run(text, LARGE));
        height_pt("", "", &runs)
    };
    assert_as_high(height_of("\u{a0}"), height_of("x"), "a no-break space");
    assert!(height_of("\u{a0}") > height_of(" ") + 20.0);
}

#[test]
fn a_line_of_spaces_is_as_high_as_what_ends_it() {
    let empty_pt = |mark: &str| height_pt("", mark, "");
    for (spaces, mark) in [(LARGE, ""), ("", LARGE), (LARGE, LARGE)] {
        assert_as_high(
            height_pt("", mark, &run("  ", spaces)),
            empty_pt(mark),
            &format!("{spaces} spaces before a {mark} mark"),
        );
    }
    let between_breaks = |spaces: &str, end: &str| {
        let runs: String = [
            run("one", ""),
            line_break(""),
            run(" ", spaces),
            line_break(end),
            run("two", ""),
        ]
        .concat();
        height_pt("", "", &runs)
    };
    let one_line_pt: f64 = height_pt("", "", &run("one", "")) / 2.0;
    assert_as_high(
        between_breaks(LARGE, ""),
        4.0 * one_line_pt,
        "a small break",
    );
}

/// The spaces of raised words often have runs of their own, as in the Word file
/// `tdf143384_tableInFoot_negativeMargins.docx`, whose default style raises all text by 1pt.
#[test]
fn spaces_between_moved_words_leave_their_line_as_it_is() {
    let words = |space: &str, position: &str| {
        format!(
            "{}{space}{}",
            run("moved", position),
            run("words", position)
        )
    };
    for line in [String::new(), spacing(360, "auto"), spacing(600, "atLeast")] {
        for position in [UP, DOWN] {
            let expected_pt: f64 = height_pt(&line, "", &words("", position));
            for space in [run(" ", position), run(" ", ""), run(" ", LARGE)] {
                let actual_pt: f64 = height_pt(&line, "", &words(&space, position));
                assert_as_high(
                    actual_pt,
                    expected_pt,
                    &format!("{line} {position} {space}"),
                );
            }
        }
    }
    let plain_pt: f64 = height_pt("", "", &words("", ""));
    assert_as_high(
        height_pt("", "", &words(&run(" ", UP), "")),
        plain_pt,
        "a raised space between plain words",
    );
}

/// On a line grid too (Word 16.118.1).
#[test]
fn a_line_of_spaces_on_the_grid_is_as_high_as_what_ends_it() {
    const PITCH_PT: f64 = 18.0;
    let large_space: String = run(" ", LARGE);
    let line_break: String = line_break("");
    for (runs, mark, grid_lines) in [
        (large_space.clone(), "", 1.0),
        (run(" ", ""), LARGE, 2.0),
        (
            format!(
                "{}{line_break}{large_space}{line_break}{}",
                run("one", ""),
                run("two", "")
            ),
            "",
            3.0,
        ),
    ] {
        let plain = |text: &str| format!("<w:p>{}</w:p>", run(text, ""));
        let body: String = format!(
            r#"{}<w:p><w:pPr><w:rPr>{mark}</w:rPr></w:pPr>{runs}</w:p>{}<w:sectPr><w:docGrid w:type="lines" w:linePitch="360"/></w:sectPr>"#,
            plain("Above"),
            plain("Below")
        );
        assert_as_high(
            placed_pt(&body) - PITCH_PT,
            grid_lines * PITCH_PT,
            &format!("{runs} with a {mark} mark"),
        );
    }
}

#[test]
fn a_cell_leaves_spaces_out_too() {
    let row_pt = |runs: &str| {
        placed_pt(&format!(
            r#"<w:p>{}</w:p><w:tbl><w:tblPr><w:tblW w:w="4000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr><w:p>{runs}</w:p></w:tc></w:tr></w:tbl><w:p>{}</w:p>"#,
            run("Above", ""),
            run("Below", "")
        ))
    };
    let expected_pt: f64 = row_pt(&run("one two", ""));
    let words: String = format!("{}{}{}", run("one", ""), run(" ", LARGE), run("two", ""));
    assert_as_high(row_pt(&words), expected_pt, "a large space between words");
    assert_as_high(row_pt(&run(" ", LARGE)), expected_pt, "a large space alone");
}

/// The outline of the file has nothing to show for such a heading.
#[test]
fn an_empty_heading_is_as_high_as_any_empty_paragraph() {
    const HEADING: &str = r#"<w:pStyle w:val="Heading2"/>"#;
    for mark in ["", LARGE] {
        for line in [String::new(), spacing(360, "auto"), spacing(600, "exact")] {
            assert_as_high(
                height_pt(&format!("{HEADING}{line}"), mark, ""),
                height_pt(&line, mark, ""),
                &format!("{line} with a {mark} mark"),
            );
        }
    }
}

/// Its text in Word's PDF of `tdf105688.docx` stands between two blank lines that are
/// higher than its own (issue #3030).
#[test]
fn a_blank_line_in_a_cell_is_as_high_as_its_own_mark() {
    let row_pt = |paragraphs: &[(&str, &str)]| {
        let paragraphs: String = paragraphs
            .iter()
            .map(|(text, size)| {
                let runs: String = if text.is_empty() {
                    String::new()
                } else {
                    run(text, size)
                };
                format!("<w:p><w:pPr><w:rPr>{size}</w:rPr></w:pPr>{runs}</w:p>")
            })
            .collect();
        placed_pt(&format!(
            r#"<w:p>{}</w:p><w:tbl><w:tblPr><w:tblW w:w="4000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>{paragraphs}</w:tc></w:tr></w:tbl><w:p>{}</w:p>"#,
            run("Above", ""),
            run("Below", "")
        ))
    };
    let grows_pt: f64 = row_pt(&[("", LARGE)]) - row_pt(&[("", "")]);
    assert!(grows_pt > 20.0, "{grows_pt}pt");
    let text_pt: f64 = row_pt(&[("text", ""), ("", "")]);
    for paragraphs in [
        [("text", ""), ("", LARGE)],
        [("", LARGE), ("text", "")],
        [("text", LARGE), ("", "")],
        [("", ""), ("text", LARGE)],
    ] {
        assert_as_high(
            row_pt(&paragraphs),
            text_pt + grows_pt,
            &format!("{paragraphs:?}"),
        );
    }
}

/// Whether the lines with letters in `docx` have the baselines `word_pt`, those of Word's PDF
/// of the same file.
fn assert_lines_as_in_word(docx: &[u8], word_pt: &[f64]) {
    let mut baselines_pt: Vec<f64> = crate::render::pdf::compiled_text_runs(&typst_of(docx), 0)
        .unwrap()
        .into_iter()
        .filter(|run| !run.text.trim().is_empty())
        .map(|run| run.baseline_pt)
        .collect();
    baselines_pt.sort_by(f64::total_cmp);
    baselines_pt.dedup_by(|one, other| (*one - *other).abs() < 0.1);
    assert_eq!(baselines_pt.len(), word_pt.len(), "{baselines_pt:?}");
    for (line, (actual_pt, word_pt)) in baselines_pt.iter().zip(word_pt).enumerate() {
        assert!(
            (actual_pt - word_pt).abs() < 0.5,
            "line {line} stands at {actual_pt}pt, in Word at {word_pt}pt"
        );
    }
}

#[test]
fn lines_with_large_spaces_stand_where_word_has_them() {
    assert_lines_as_in_word(
        include_bytes!("../../../../tests/fixtures/docx/issue-2955-spaces-on-the-line.docx"),
        &[
            81.36, 92.88, 104.4, 115.92, 127.44, 138.96, 164.4, 176.16, 206.4, 222.0, 268.08,
            279.6, 302.64, 314.16, 325.68, 339.84, 351.36, 362.88, 374.4,
        ],
    );
}

/// The blank lines have marks larger and smaller than the text above and below them, in the
/// body and in the header (issue #3030).
#[test]
fn lines_beside_blank_lines_in_cells_stand_where_word_has_them() {
    assert_lines_as_in_word(
        include_bytes!("../../../../tests/fixtures/docx/issue-3030-blank-lines-in-cells.docx"),
        &[
            45.36, 77.52, 89.04, 100.56, 112.08, 123.6, 155.76, 167.28, 178.8, 190.32, 194.88,
            206.4, 217.92, 226.56, 249.36, 257.28, 261.6, 273.12,
        ],
    );
}

/// A paragraph in a heading style keeps its line when it has no text (issue #2439).
#[test]
fn lines_below_empty_headings_stand_where_word_has_them() {
    assert_lines_as_in_word(
        include_bytes!("../../../../tests/fixtures/docx/issue-2439-empty-headings.docx"),
        &[81.36, 108.96, 170.64, 206.16, 247.68, 259.2, 286.8, 298.32],
    );
}

/// Word paints the spaces as high as the words beside them. In their own size the highlight
/// would cover the line above.
#[test]
fn large_spaces_are_highlighted_as_high_as_the_words_beside_them() {
    // Typst brings this face along, so its edges are known on every host.
    let highlighted = |text: &str, properties: &str| {
        run(
            text,
            &format!(
                r#"<w:rFonts w:ascii="DejaVu Sans Mono" w:hAnsi="DejaVu Sans Mono"/><w:highlight w:val="yellow"/>{properties}"#
            ),
        )
    };
    let highlight_edges = |words: &str, spaces: &str| -> Vec<(f64, f64)> {
        let body: String = [
            highlighted("one", words),
            highlighted("  ", spaces),
            highlighted("two", words),
        ]
        .concat();
        let source: String = typst_of(&build_docx_with_styles_xml(
            &format!(
                r#"<w:document xmlns:w="{NAMESPACE}"><w:body><w:p>{body}</w:p></w:body></w:document>"#
            ),
            &format!(r#"<w:styles xmlns:w="{NAMESPACE}"/>"#),
        ));
        source
            .match_indices("#highlight(")
            .filter_map(|(start, _)| {
                let (edges, _) = source[start..]
                    .split_once("top-edge: ")?
                    .1
                    .split_once("pt)[")?;
                let (top, bottom) = edges.split_once("pt, bottom-edge: ")?;
                Some((top.parse().ok()?, bottom.parse().ok()?))
            })
            .collect()
    };
    let size = |half_points: u32| format!(r#"<w:sz w:val="{half_points}"/>"#);

    let [(top_pt, bottom_pt)] = highlight_edges(&size(20), &size(60))[..] else {
        panic!("only the spaces state how high they are painted");
    };
    assert!((7.0..8.5).contains(&top_pt), "{top_pt}pt above");
    assert!((-3.0..-2.0).contains(&bottom_pt), "{bottom_pt}pt below");

    // Spaces that are raised by 5pt themselves are painted that much lower.
    let raised: Vec<(f64, f64)> = highlight_edges(&size(20), &format!("{UP}{}", size(60)));
    assert!((raised[0].0 - (top_pt - 5.0)).abs() < 0.01, "{raised:?}");
    assert!((raised[0].1 - (bottom_pt - 5.0)).abs() < 0.01, "{raised:?}");
}
