//! Blank lines in a DrawingML text box, including paragraphs with no end properties (#3008).

use super::*;

fn paragraphs(body: &str, defaults: &str) -> Vec<Paragraph> {
    let shape = make_multi_para_text_box(0, 0, 4_000_000, 3_000_000, body);
    paragraphs_in_shape(shape, defaults)
}

fn paragraphs_in_shape(shape: String, defaults: &str) -> Vec<Paragraph> {
    let data = build_test_pptx_with_shapes_and_default_text_style(&[shape], defaults);
    let (doc, _) = PptxParser.parse(&data, &ConvertOptions::default()).unwrap();
    text_box_blocks(&first_fixed_page(&doc).elements[0])
        .iter()
        .map(|block| match block {
            Block::Paragraph(paragraph) => paragraph.clone(),
            other => panic!("expected a paragraph, got {other:?}"),
        })
        .collect()
}

fn mark_sizes(paragraphs: &[Paragraph]) -> Vec<Option<f64>> {
    paragraphs
        .iter()
        .map(|para| para.style.paragraph_mark_text_style.as_ref()?.font_size)
        .collect()
}

#[test]
fn blank_lines_inherit_sizes_without_adding_text() {
    let lines = paragraphs(
        concat!(
            r#"<a:lstStyle><a:lvl1pPr><a:defRPr sz="1600"/></a:lvl1pPr>"#,
            r#"<a:lvl2pPr><a:defRPr sz="2400"/></a:lvl2pPr></a:lstStyle>"#,
            "<a:p/><a:p></a:p>",
            r#"<a:p><a:r><a:rPr sz="3000"/><a:t>Opening</a:t></a:r></a:p>"#,
            r#"<a:p><a:pPr lvl="1"/></a:p>"#,
            r#"<a:p><a:pPr><a:defRPr sz="2200"/></a:pPr><a:r><a:t/></a:r></a:p>"#,
            "<a:p/>",
        ),
        "",
    );
    assert_eq!(
        mark_sizes(&lines),
        [
            Some(16.0),
            Some(16.0),
            None,
            Some(24.0),
            Some(22.0),
            Some(16.0)
        ]
    );
    assert_eq!(lines.iter().map(|para| para.runs.len()).sum::<usize>(), 1);
}

#[test]
fn explicit_mark_size_overrides_the_last_empty_run() {
    let lines = paragraphs(
        concat!(
            r#"<a:p><a:r><a:rPr sz="4600"/><a:t/></a:r><a:r><a:t>Opening</a:t></a:r></a:p>"#,
            r#"<a:p><a:pPr><a:defRPr sz="2200"/></a:pPr>"#,
            r#"<a:r><a:rPr sz="1000"/><a:t/></a:r><a:endParaRPr lang="en-US"/></a:p>"#,
            r#"<a:p><a:r><a:rPr sz="1200"/><a:t/></a:r><a:endParaRPr sz="2400"/></a:p>"#,
            r#"<a:p><a:r><a:rPr sz="2000"/><a:t></a:t></a:r>"#,
            r#"<a:r><a:rPr sz="800"/><a:t/></a:r><a:endParaRPr lang="en-US"></a:endParaRPr></a:p>"#,
            r#"<a:p><a:br><a:rPr sz="1400"/></a:br></a:p>"#,
            r#"<a:p><a:r><a:t>Closing</a:t></a:r><a:r><a:rPr sz="4800"/><a:t/></a:r></a:p>"#,
        ),
        "",
    );
    assert_eq!(
        mark_sizes(&lines),
        [None, Some(10.0), Some(24.0), Some(8.0), Some(14.0), None]
    );
    assert_eq!(lines[0].runs[0].style.font_size, None);
    assert_eq!(lines[5].runs[0].style.font_size, None);
}

#[test]
fn bare_paragraph_uses_the_deck_default_or_the_previous_line() {
    let body = concat!(
        r#"<a:p><a:r><a:rPr sz="1400"/><a:t>Platform</a:t></a:r><a:endParaRPr sz="3000"/></a:p>"#,
        "<a:p/><a:p/><a:p><a:r><a:t/></a:r></a:p>",
        r#"<a:p><a:r><a:rPr sz="2200"/><a:t/></a:r></a:p><a:p/>"#,
    );
    let defaults =
        r#"<p:defaultTextStyle><a:lvl1pPr><a:defRPr sz="900"/></a:lvl1pPr></p:defaultTextStyle>"#;
    assert_eq!(
        mark_sizes(&paragraphs(body, defaults)),
        [None, Some(9.0), Some(9.0), Some(9.0), Some(22.0), Some(9.0)]
    );
    assert_eq!(
        mark_sizes(&paragraphs(body, "")),
        [
            None,
            Some(14.0),
            Some(14.0),
            Some(18.0),
            Some(22.0),
            Some(22.0)
        ]
    );
}

#[test]
fn unsized_breaks_in_a_blank_paragraph_use_the_same_defaults_as_empty_runs() {
    let body = concat!(
        r#"<a:p><a:r><a:rPr sz="1400"/><a:t>Platform</a:t></a:r></a:p>"#,
        r#"<a:p><a:br/></a:p><a:p><a:br></a:br><a:endParaRPr lang="en-US"/></a:p>"#,
        r#"<a:p><a:br/><a:br><a:rPr sz="2400"/></a:br></a:p>"#,
    );
    let defaults =
        r#"<p:defaultTextStyle><a:lvl1pPr><a:defRPr sz="900"/></a:lvl1pPr></p:defaultTextStyle>"#;
    for (style, size) in [("", 18.0), (defaults, 9.0)] {
        let lines = paragraphs(body, style);
        assert_eq!(
            mark_sizes(&lines),
            [None, Some(size), Some(size), Some(24.0)]
        );
        for line in &lines[1..] {
            assert_eq!(line.runs[0].style.font_size, Some(size));
        }
    }
}

#[test]
fn each_blank_break_starts_from_its_paragraph_and_sizes_its_own_line() {
    let lines = paragraphs(
        concat!(
            r#"<a:p><a:r><a:t>Platform</a:t></a:r></a:p>"#,
            r#"<a:p><a:br><a:rPr sz="2400"/></a:br><a:br/></a:p>"#,
            r#"<a:p><a:pPr><a:defRPr sz="1600"/></a:pPr>"#,
            r#"<a:br><a:rPr sz="2400"/></a:br><a:endParaRPr lang="en-US"/></a:p>"#,
            r#"<a:p><a:br/><a:endParaRPr sz="1200"/></a:p>"#,
        ),
        "",
    );
    assert_eq!(lines[1].runs.len(), 2);
    assert_eq!(lines[1].runs[0].style.font_size, Some(24.0));
    assert_eq!(lines[1].runs[1].style.font_size, Some(18.0));
    assert_eq!(lines[3].runs[0].style.font_size, Some(12.0));
    assert_eq!(
        mark_sizes(&lines),
        [None, Some(18.0), Some(24.0), Some(12.0)]
    );
}

#[test]
fn consecutive_breaks_after_text_stay_with_the_preceding_run() {
    let lines = paragraphs(
        concat!(
            r#"<a:p><a:pPr><a:defRPr sz="1600"/></a:pPr>"#,
            r#"<a:r><a:rPr sz="2200"/><a:t>Platform</a:t></a:r>"#,
            r#"<a:br><a:rPr sz="800"/></a:br><a:br/><a:br/>"#,
            r#"<a:r><a:t>Schedule</a:t></a:r></a:p>"#,
        ),
        "",
    );
    let mut break_sizes = Vec::new();
    for run in &lines[0].runs {
        for _ in run.text.matches(PPTX_SOFT_LINE_BREAK_CHAR) {
            break_sizes.push(run.style.font_size);
        }
    }
    assert_eq!(break_sizes, [Some(22.0); 3]);
    assert_eq!(lines[0].runs.last().unwrap().style.font_size, Some(16.0));
}

#[test]
fn scaled_blank_lines_and_percentage_spacing_share_one_size() {
    let body = concat!(
        r#"<a:p><a:r><a:rPr sz="1600"/><a:t>Boarding</a:t></a:r></a:p>"#,
        r#"<a:p><a:pPr><a:spcAft><a:spcPct val="50000"/></a:spcAft></a:pPr>"#,
        r#"<a:r><a:rPr sz="2200"/><a:t/></a:r></a:p>"#,
        r#"<a:p><a:endParaRPr sz="2200"/></a:p>"#,
        r#"<a:p><a:r><a:rPr sz="1600"/><a:t>Departure</a:t></a:r></a:p>"#,
    );
    let shape = make_multi_para_text_box(0, 0, 4_000_000, 3_000_000, body).replace(
        "<a:bodyPr/>",
        r#"<a:bodyPr><a:normAutofit fontScale="75000"/></a:bodyPr>"#,
    );
    let lines = paragraphs_in_shape(shape, "");
    assert_eq!(mark_sizes(&lines), [None, Some(17.0), Some(17.0), None]);
    assert!((lines[1].style.space_after.unwrap() - 0.5 * 1.2 * 17.0).abs() < 1e-9);
}

#[test]
#[cfg(not(target_arch = "wasm32"))]
fn unmarked_blank_lines_match_a_declared_line_in_the_compiled_slide() {
    let deck = include_bytes!("../../../../tests/fixtures/pptx/issue-3008-blank-paragraphs.pptx");
    let (doc, _) = PptxParser.parse(deck, &ConvertOptions::default()).unwrap();
    let source = crate::render::typst_gen::generate_typst(&doc).unwrap();
    let runs = crate::render::pdf::compiled_text_runs(&source.source, 0).unwrap();
    let text: String = runs.iter().map(|run| run.text.as_str()).collect();
    assert_eq!(text, "Gate A06:00Gate B07:00Gate C08:00");
    let mut baselines = Vec::new();
    for run in &runs {
        if baselines.last() != Some(&run.baseline_pt) {
            baselines.push(run.baseline_pt);
        }
    }
    assert_eq!(baselines.len(), 6, "{baselines:?}");
    for [top, bottom] in baselines.as_chunks::<2>().0 {
        // The two ordinary 16pt lines span 38.16pt in the original PowerPoint
        // probe. Snapping the two baselines can change the gap by up to 1pt.
        assert!((bottom - top - 38.16).abs() < 1.0, "{baselines:?}");
    }
}
