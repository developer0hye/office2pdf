//! Line breaks outside the text of a body paragraph: `w:br` and `w:cr` in a
//! header, a footer or a note, and `w:cr` in the body (issue #2416).

use super::horizontal_rule_tests::build_docx_with_header_and_footer;
use super::*;

/// A break and a tab are as high as the font of their run.
const BREAK: &str = r#"<w:r><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="22"/></w:rPr><w:br/></w:r>"#;
const TAB: &str = r#"<w:r><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="22"/></w:rPr><w:tab/></w:r>"#;
const NO_SPACE: &str = r#"<w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/>"#;
const TAB_STOPS: &str =
    r#"<w:tabs><w:tab w:val="center" w:pos="4680"/><w:tab w:val="right" w:pos="9360"/></w:tabs>"#;
const PAGE_FIELD: &str = r#"<w:r><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="22"/></w:rPr><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="22"/></w:rPr><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r><w:r><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="22"/></w:rPr><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="22"/></w:rPr><w:t>1</w:t></w:r><w:r><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="22"/></w:rPr><w:fldChar w:fldCharType="end"/></w:r>"#;

fn run(text: &str) -> String {
    format!(
        r#"<w:r><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="22"/></w:rPr><w:t>{text}</w:t></w:r>"#
    )
}

fn paragraph(properties: &str, content: &str) -> String {
    format!("<w:p><w:pPr>{properties}{NO_SPACE}</w:pPr>{content}</w:p>")
}

/// The text of the paragraphs of the header, a page number as `#`.
fn header_text(content: &str) -> Vec<String> {
    let data = build_docx_with_header_and_footer(&paragraph("", content), "<w:p/>");
    let (document, _) = DocxParser.parse(&data, &ConvertOptions::default()).unwrap();
    let Page::Flow(page) = &document.pages[0] else {
        panic!("a DOCX body is a flow page");
    };
    let header = page.header.as_ref().unwrap();
    header
        .paragraphs
        .iter()
        .map(|paragraph| {
            paragraph
                .elements
                .iter()
                .map(|element| match element {
                    HFInline::Run(run) => run.text.as_str(),
                    HFInline::PageNumber(_) => "#",
                    _ => "?",
                })
                .collect()
        })
        .collect()
}

/// Native Word: every break of a run starts a line in a header, a page or
/// column break too.
#[test]
fn a_break_in_a_header_run_starts_a_line() {
    let unknown_field = r#"<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> TITLE </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>b</w:t><w:br/><w:t>c</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>"#;
    for (content, expected) in [
        (run("a") + BREAK + &run("b"), "a\nb"),
        ("<w:r><w:t>a</w:t><w:br/><w:t>b</w:t></w:r>".into(), "a\nb"),
        (run("a") + "<w:r><w:cr/></w:r>" + &run("b"), "a\nb"),
        (
            run("a") + r#"<w:r><w:br w:type="page"/></w:r>"# + &run("b"),
            "a\nb",
        ),
        (
            run("a") + r#"<w:r><w:br w:type="column"/></w:r>"# + &run("b"),
            "a\nb",
        ),
        (run("a") + BREAK + BREAK, "a\n\n"),
        (run("a") + BREAK + PAGE_FIELD, "a\n#"),
        (run("a") + unknown_field, "ab\nc"),
    ] {
        assert_eq!(header_text(&content), [expected], "{content}");
    }
}

/// A carriage return is a line break in the body as well.
#[test]
fn a_carriage_return_starts_a_line_in_the_body() {
    let data = build_docx_with_columns(
        r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t>a</w:t><w:cr/><w:t>b</w:t></w:r></w:p></w:body></w:document>"#,
    );
    let (document, _) = DocxParser.parse(&data, &ConvertOptions::default()).unwrap();
    let Page::Flow(page) = &document.pages[0] else {
        panic!("a DOCX body is a flow page");
    };
    let Block::Paragraph(paragraph) = &page.content[0] else {
        panic!("expected a paragraph");
    };
    let text: String = paragraph.runs.iter().map(|run| run.text.as_str()).collect();
    assert_eq!(text, "a\nb");
}

/// The places of the painted text: text, left edge and baseline.
#[cfg(not(target_arch = "wasm32"))]
fn placed_text(header: &str, footer: &str) -> Vec<(String, f64, f64)> {
    let data = build_docx_with_header_and_footer(header, footer);
    let (document, _) = DocxParser.parse(&data, &ConvertOptions::default()).unwrap();
    let source = crate::render::typst_gen::generate_typst(&document).unwrap();
    let mut runs: Vec<(String, f64, f64)> =
        crate::render::pdf::compiled_text_runs(&source.source, 0)
            .unwrap()
            .into_iter()
            .map(|run| {
                let text: String = run.text.replace('\u{2060}', "").trim().to_string();
                (text, run.left_pt, run.baseline_pt)
            })
            .filter(|run| !run.0.is_empty())
            .collect();
    runs.sort_by(|a, b| a.0.cmp(&b.0));
    runs
}

/// Native Word: without paragraph spacing, a line break and the end of a
/// paragraph give the same lines, in place and in height, and the tabs of a
/// line start over.
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn a_line_break_and_a_paragraph_end_give_the_same_lines() {
    let tabbed = |suffix: &str| {
        run(&format!("left{suffix}"))
            + TAB
            + &run(&format!("middle{suffix}"))
            + TAB
            + &run(&format!("right{suffix}"))
    };
    let right = |suffix: &str| {
        run(&format!("open{suffix}"))
            + r#"<w:r><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="22"/></w:rPr><w:ptab w:relativeTo="margin" w:alignment="right" w:leader="none"/></w:r>"#
            + &run(&format!("close{suffix}"))
    };
    let centred = r#"<w:jc w:val="center"/>"#;
    let wide: String = run(&"wide words ".repeat(12));
    for (properties, lines) in [
        ("", vec![run("one"), run("two"), run("three")]),
        // Taller than the space above the body, which moves down by as much.
        ("", ["1", "2", "3", "4", "5", "6"].map(run).to_vec()),
        (centred, vec![run("one"), run("Page ") + PAGE_FIELD]),
        (TAB_STOPS, vec![tabbed("1"), tabbed("2"), run("end")]),
        (TAB_STOPS, ["1", "2", "3", "4", "5"].map(tabbed).to_vec()),
        ("", vec![right("1"), right("2")]),
        ("", vec![run("one"), wide, run("three")]),
    ] {
        let broken: String = paragraph(properties, &lines.join(BREAK));
        let ended: String = lines
            .iter()
            .map(|line| paragraph(properties, line))
            .collect();
        for in_header in [true, false] {
            let place = |story: &str| match in_header {
                true => placed_text(story, "<w:p/>"),
                false => placed_text("<w:p/>", story),
            };
            let (broken, ended) = (place(&broken), place(&ended));
            assert_eq!(broken.len(), ended.len(), "{broken:?} {ended:?}");
            for (found, expected) in broken.iter().zip(&ended) {
                assert_eq!(found.0, expected.0);
                assert!(
                    (found.1 - expected.1).abs() < 0.1 && (found.2 - expected.2).abs() < 0.1,
                    "in header: {in_header}, {found:?} {expected:?} of {broken:?} {ended:?}"
                );
            }
        }
    }
}

/// Native Word: a line a break leaves empty keeps its height, the last one too.
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn an_empty_line_after_a_break_keeps_its_height() {
    let at =
        |runs: &[(String, f64, f64)], text: &str| runs.iter().find(|run| run.0 == text).unwrap().2;
    let footer = |content: &str| placed_text("<w:p/>", &paragraph("", content));
    let two = footer(&(run("a") + BREAK + &run("b")));
    let line_pt: f64 = at(&two, "b") - at(&two, "a");
    let apart = footer(&(run("a") + BREAK + BREAK + &run("b")));
    assert!((at(&apart, "b") - at(&apart, "a") - 2.0 * line_pt).abs() < 0.1);
    // A footer ends at a fixed place, so the empty line lifts the others. No break ends
    // it, so it is as high as the paragraph mark, which has the font of the text here
    // (issue #2328).
    const MARK: &str =
        r#"<w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="22"/></w:rPr>"#;
    let content: String = run("a") + BREAK + &run("b") + BREAK;
    let last = placed_text(
        "<w:p/>",
        &format!("<w:p><w:pPr>{NO_SPACE}{MARK}</w:pPr>{content}</w:p>"),
    );
    assert!(
        (at(&two, "b") - at(&last, "b") - line_pt).abs() < 0.1,
        "{two:?} {last:?}"
    );
}

/// Native Word: the lines of a paragraph with a rule are as far apart as any
/// others, and the next paragraph starts below the last of them, whether a
/// break or the width of the page starts a line.
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn the_lines_of_a_ruled_paragraph_keep_their_height() {
    const RULE: &str =
        r#"<w:pBdr><w:bottom w:val="single" w:sz="8" w:space="1" w:color="FF0000"/></w:pBdr>"#;
    let after: String = paragraph("", &run("after"));
    let words: String = "word ".repeat(22) + "last";
    for (content, last) in [
        (run("first") + BREAK + &run("last"), "last"),
        (run(&words), "last"),
    ] {
        for in_header in [true, false] {
            let baselines = |properties: &str| -> (f64, f64) {
                let story: String = paragraph(properties, &content) + &after;
                let runs = match in_header {
                    true => placed_text(&story, "<w:p/>"),
                    false => placed_text("<w:p/>", &story),
                };
                let at = |end: &str| runs.iter().find(|run| run.0.ends_with(end)).unwrap().2;
                (at(last), at("after"))
            };
            let (plain, ruled) = (baselines(""), baselines(RULE));
            let gap = |(last, after): (f64, f64)| after - last;
            // The rule and its space are 2pt.
            assert!(
                (gap(ruled) - gap(plain) - 2.0).abs() < 0.1,
                "in header: {in_header}, {plain:?} {ruled:?}"
            );
            if in_header {
                assert!((ruled.0 - plain.0).abs() < 0.1, "{plain:?} {ruled:?}");
            } else {
                assert!((ruled.1 - plain.1).abs() < 0.1, "{plain:?} {ruled:?}");
            }
        }
    }
}
