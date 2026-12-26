//! Lines of an exact height (`w:lineRule="exact"`) in the text, in cells and in lists.
//! Measured in Word 16.118.1 for Mac (issue #2967).

use super::*;

const FIXTURE: &[u8] =
    include_bytes!("../../../../tests/fixtures/docx/issue-2967-exact-line-baseline.docx");

fn runs(data: &[u8]) -> Vec<crate::render::pdf::PlacedTextRun> {
    let (document, _) = DocxParser.parse(data, &ConvertOptions::default()).unwrap();
    let source = crate::render::typst_gen::generate_typst(&document).unwrap();
    crate::render::pdf::compiled_text_runs(&source.source, 0).unwrap()
}

fn baseline_pt(runs: &[crate::render::pdf::PlacedTextRun], text: &str) -> f64 {
    runs.iter()
        .find(|run| run.text.trim_start().starts_with(text))
        .unwrap_or_else(|| panic!("no {text:?} on the page"))
        .baseline_pt
}

fn assert_distance(
    runs: &[crate::render::pdf::PlacedTextRun],
    from: &str,
    to: &str,
    expected_pt: f64,
) {
    let distance_pt: f64 = baseline_pt(runs, to) - baseline_pt(runs, from);
    assert!(
        (distance_pt - expected_pt).abs() < 0.3,
        "{from:?} to {to:?}: {distance_pt:.2}pt, Word {expected_pt}pt"
    );
}

/// An exact line of `line_pt` in letters of `size_pt`.
fn exact_line(text: &str, line_pt: u32, size_pt: u32) -> docx_rs::Paragraph {
    docx_rs::Paragraph::new()
        .line_spacing(
            docx_rs::LineSpacing::new()
                .line_rule(docx_rs::LineSpacingType::Exact)
                .line((line_pt * 20) as i32),
        )
        .add_run(
            docx_rs::Run::new()
                .add_text(text)
                .size((size_pt * 2) as usize),
        )
}

/// The baseline stands at 80% of every line, so 20% of one line and 80% of the next lie
/// between two of them, whatever the size of the letters.
#[test]
fn the_baseline_stands_at_four_fifths_of_an_exact_line() {
    let lines = [("first", 10, 12), ("second", 30, 8), ("third", 20, 14)];
    let paragraphs = || lines.map(|(text, line_pt, size_pt)| exact_line(text, line_pt, size_pt));
    let cell = paragraphs()
        .into_iter()
        .fold(docx_rs::TableCell::new(), docx_rs::TableCell::add_paragraph);
    let table = docx_rs::Table::new(vec![docx_rs::TableRow::new(vec![cell])]);
    let mut with_table = Cursor::new(Vec::new());
    docx_rs::Docx::new()
        .add_table(table)
        .build()
        .pack(&mut with_table)
        .unwrap();

    let text = runs(&build_docx_bytes(paragraphs().into()));
    let cells = runs(&with_table.into_inner());
    for runs in [&text, &cells] {
        assert_distance(runs, "first", "second", 26.0);
        assert_distance(runs, "second", "third", 22.0);
    }
}

/// A line whose letters are all smaller than the largest of its paragraph is as high as
/// the others.
#[test]
fn every_line_of_a_paragraph_has_the_exact_height() {
    let paragraph = exact_line("small", 20, 8)
        .add_run(
            docx_rs::Run::new()
                .add_break(docx_rs::BreakType::TextWrapping)
                .add_text("large")
                .size(32),
        )
        .add_run(
            docx_rs::Run::new()
                .add_break(docx_rs::BreakType::TextWrapping)
                .add_text("last")
                .size(16),
        );
    let runs = runs(&build_docx_bytes(vec![
        exact_line("before", 20, 8),
        paragraph,
    ]));

    assert_distance(&runs, "before", "small", 20.0);
    assert_distance(&runs, "small", "large", 20.0);
    assert_distance(&runs, "large", "last", 20.0);
}

#[test]
fn list_items_of_exact_lines_follow_each_other_without_a_gap() {
    let runs = runs(FIXTURE);
    assert_distance(&runs, "Moor at the pier", "Leave the crane", 18.0);
    assert_distance(&runs, "Leave the crane", "Report to the harbour", 18.0);
}
