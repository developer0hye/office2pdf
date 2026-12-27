//! Lines of a section with a line grid (`w:docGrid w:type="lines"`), 18pt apart.
//! Measured in Word 16.118.1 for Mac (issue #2972).

use super::*;

const FIXTURE: &[u8] = include_bytes!("../../../../tests/fixtures/docx/issue-2972-line-grid.docx");
const FIXTURE_WITH_CELLS_ON_THE_GRID: &[u8] =
    include_bytes!("../../../../tests/fixtures/docx/issue-2972-line-grid-in-cells.docx");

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

/// Checks the baselines of `lines`, each the start of a line and how far it stands below
/// the one before it.
fn assert_steps(runs: &[crate::render::pdf::PlacedTextRun], first: &str, lines: &[(&str, f64)]) {
    let mut above: &str = first;
    for (text, expected_pt) in lines {
        let step_pt: f64 = baseline_pt(runs, text) - baseline_pt(runs, above);
        assert!(
            (step_pt - expected_pt).abs() < 0.3,
            "{above:?} to {text:?}: {step_pt:.2}pt, Word {expected_pt}pt"
        );
        above = text;
    }
}

fn arial(text: &str, size_pt: usize) -> docx_rs::Run {
    docx_rs::Run::new()
        .add_text(text)
        .size(size_pt * 2)
        .fonts(docx_rs::RunFonts::new().ascii("Arial").hi_ansi("Arial"))
}

fn line(text: &str, size_pt: usize) -> docx_rs::Paragraph {
    docx_rs::Paragraph::new().add_run(arial(text, size_pt))
}

fn spaced_line(
    text: &str,
    size_pt: usize,
    rule: docx_rs::LineSpacingType,
    line: i32,
) -> docx_rs::Paragraph {
    self::line(text, size_pt).line_spacing(docx_rs::LineSpacing::new().line_rule(rule).line(line))
}

/// `docx` with `paragraphs`, in a section whose grid lines are `pitch_twips` apart.
fn packed_on_grid(
    docx: docx_rs::Docx,
    pitch_twips: usize,
    paragraphs: Vec<docx_rs::Paragraph>,
) -> Vec<u8> {
    let mut docx = paragraphs
        .into_iter()
        .fold(docx, docx_rs::Docx::add_paragraph);
    docx.document = docx.document.doc_grid(
        docx_rs::DocGrid::new()
            .grid_type(docx_rs::DocGridType::Lines)
            .line_pitch(pitch_twips),
    );
    let mut packed = Cursor::new(Vec::new());
    docx.build().pack(&mut packed).unwrap();
    packed.into_inner()
}

/// A document of `paragraphs` in a section with grid lines 18pt apart.
fn on_grid(paragraphs: Vec<docx_rs::Paragraph>) -> Vec<u8> {
    packed_on_grid(docx_rs::Docx::new(), 360, paragraphs)
}

fn in_face(text: &str, half_points: usize, face: &str) -> docx_rs::Run {
    docx_rs::Run::new().add_text(text).size(half_points).fonts(
        docx_rs::RunFonts::new()
            .ascii(face)
            .hi_ansi(face)
            .east_asia(face),
    )
}

fn after_break(run: docx_rs::Run) -> docx_rs::Run {
    let mut run = run;
    run.children.insert(
        0,
        docx_rs::RunChild::Break(docx_rs::Break::new(docx_rs::BreakType::TextWrapping)),
    );
    run
}

#[test]
fn a_line_takes_the_grid_lines_that_its_height_needs() {
    use docx_rs::LineSpacingType::{AtLeast, Auto};
    let runs = runs(&on_grid(vec![
        line("ten one", 10),
        line("ten two", 10),
        line("fourteen", 14),
        line("ten three", 10),
        line("eighteen one", 18),
        line("eighteen two", 18),
        spaced_line("half one", 10, Auto, 360),
        spaced_line("half two", 10, Auto, 360),
        spaced_line("least one", 10, AtLeast, 500),
        spaced_line("least two", 10, AtLeast, 500),
    ]));

    assert_steps(
        &runs,
        "ten one",
        &[
            ("ten two", 18.0),
            ("fourteen", 19.45),
            ("ten three", 16.55),
            ("eighteen one", 29.87),
            ("eighteen two", 36.0),
            ("half one", 28.63),
            ("half two", 27.0),
            ("least one", 29.5),
            ("least two", 25.0),
        ],
    );
}

/// Arial at 16pt is 17.9pt high without the line gap of the font and 18.4pt with it.
#[test]
fn the_line_gap_of_a_latin_font_counts_towards_its_grid_lines() {
    let runs = runs(&on_grid(vec![
        line("fifteen one", 15),
        line("fifteen two", 15),
        line("sixteen one", 16),
        line("sixteen two", 16),
    ]));

    assert_steps(&runs, "fifteen one", &[("fifteen two", 18.0)]);
    assert_steps(&runs, "sixteen one", &[("sixteen two", 36.0)]);
}

/// Two sizes on lines of their own take as many grid lines as each needs alone; on one
/// line they take as many as the higher one.
#[test]
fn a_line_is_as_high_as_its_own_runs_need() {
    let runs = runs(&on_grid(vec![
        line("before", 10),
        line("small one", 10)
            .add_run(after_break(arial("large", 18)))
            .add_run(after_break(arial("small two", 10))),
        line("after", 10),
        line("mixed ", 10).add_run(arial("line", 18)),
        line("last", 10),
    ]));

    assert_steps(&runs, "before", &[("small one", 18.0)]);
    assert_steps(&runs, "small two", &[("after", 18.0)]);
    let pair_pt: f64 = baseline_pt(&runs, "small two") - baseline_pt(&runs, "small one");
    assert!((pair_pt - 54.0).abs() < 0.3, "{pair_pt:.2}pt, Word 54pt");
    let mixed_pt: f64 = baseline_pt(&runs, "last") - baseline_pt(&runs, "after");
    assert!((mixed_pt - 54.0).abs() < 0.3, "{mixed_pt:.2}pt, Word 54pt");
}

#[test]
fn text_off_the_grid_and_the_paragraphs_around_it_match_word() {
    assert_steps(
        &runs(FIXTURE),
        "Notice of the harbour",
        &[
            ("The page has a grid", 24.72),
            ("A paragraph with a spacing", 58.56),
            ("This paragraph leaves", 46.08),
            ("Moor at the pier", 26.4),
            ("Leave the crane", 18.0),
        ],
    );
}

/// Arial at 15pt and Malgun Gothic at 10pt each fit one grid line. On one line they need
/// two, for the one reaches higher and the other lower.
#[test]
fn only_the_line_with_both_faces_takes_a_second_grid_line() {
    let runs = runs(&on_grid(vec![
        line("before", 10),
        docx_rs::Paragraph::new()
            .add_run(arial("fifteen one", 15))
            .add_run(after_break(in_face("ten 한글", 20, "Malgun Gothic")))
            .add_run(after_break(arial("fifteen two ", 15)))
            .add_run(in_face("한글", 20, "Malgun Gothic")),
        line("after", 10),
    ]));

    assert_steps(
        &runs,
        "before",
        &[
            ("fifteen one", 19.92),
            ("ten", 16.8),
            ("fifteen two", 27.6),
            ("after", 25.68),
        ],
    );
}

#[test]
fn a_least_height_of_zero_leaves_the_grid() {
    use docx_rs::LineSpacingType::AtLeast;
    let runs = runs(&on_grid(vec![
        line("before", 10),
        spaced_line("zero one", 10, AtLeast, 0),
        spaced_line("zero two", 10, AtLeast, 0),
        spaced_line("one twip one", 10, AtLeast, 1),
        spaced_line("one twip two", 10, AtLeast, 1),
    ]));

    assert_steps(
        &runs,
        "before",
        &[
            ("zero one", 14.64),
            ("zero two", 11.52),
            ("one twip one", 14.88),
            ("one twip two", 18.0),
        ],
    );
}

/// The usual sizes of Chinese and Japanese text. A host without the faces paints them with
/// a substitute, whose own height would take two grid lines.
#[test]
fn east_asian_faces_take_the_grid_lines_of_word() {
    let pair = |face: &str, half_points: usize, text: &str| {
        [format!("{text} one 汉字"), format!("{text} two")]
            .map(|text| docx_rs::Paragraph::new().add_run(in_face(&text, half_points, face)))
    };
    for (pitch_twips, face, half_points, expected_pt) in [
        (312, "SimSun", 21, 15.6),
        // Exactly one grid line high.
        (312, "宋体", 24, 15.6),
        (312, "等线", 21, 15.6),
        (312, "DengXian", 24, 31.2),
        (312, "Microsoft YaHei", 18, 15.6),
        (360, "ＭＳ 明朝", 21, 18.0),
        (360, "游明朝", 24, 18.0),
        (360, "Yu Gothic Light", 24, 18.0),
        (360, "MS Mincho", 30, 36.0),
        (360, "Meiryo", 20, 36.0),
        (360, "PMingLiU", 30, 36.0),
        (360, "Malgun Gothic", 20, 18.0),
    ] {
        let mut paragraphs: Vec<docx_rs::Paragraph> = vec![line("before", 10)];
        paragraphs.extend(pair(face, half_points, "face"));
        let runs = runs(&packed_on_grid(
            docx_rs::Docx::new(),
            pitch_twips,
            paragraphs,
        ));
        let step_pt: f64 = baseline_pt(&runs, "face two") - baseline_pt(&runs, "face one");
        assert!(
            (step_pt - expected_pt).abs() < 0.05,
            "{face} at {half_points} half-points: {step_pt:.2}pt, Word {expected_pt}pt"
        );
    }
}

#[test]
fn each_item_of_a_list_takes_the_line_it_needs() {
    use docx_rs::LineSpacingType::{AtLeast, Auto, Exact};
    let level = docx_rs::Level::new(
        0,
        docx_rs::Start::new(1),
        docx_rs::NumberFormat::new("decimal"),
        docx_rs::LevelText::new("%1."),
        docx_rs::LevelJc::new("left"),
    )
    .indent(
        Some(720),
        Some(docx_rs::SpecialIndentType::Hanging(360)),
        None,
        None,
    );
    let docx = docx_rs::Docx::new()
        .add_abstract_numbering(docx_rs::AbstractNumbering::new(0).add_level(level))
        .add_numbering(docx_rs::Numbering::new(1, 0));
    let items = [
        line("item a", 10),
        line("item b", 18),
        line("item c", 10).snap_to_grid(false),
        spaced_line("item d", 10, Exact, 280),
        line("item e", 10),
        spaced_line("item f", 10, Auto, 360),
        spaced_line("item g", 10, AtLeast, 0),
        line("item h", 10),
    ];
    let mut paragraphs: Vec<docx_rs::Paragraph> = vec![line("before", 10)];
    paragraphs
        .extend(items.map(|item| {
            item.numbering(docx_rs::NumberingId::new(1), docx_rs::IndentLevel::new(0))
        }));
    paragraphs.push(line("after", 10));

    assert_steps(
        &runs(&packed_on_grid(docx, 360, paragraphs)),
        "before",
        &[
            ("item a", 18.0),
            ("item b", 29.76),
            ("item c", 20.88),
            ("item d", 13.44),
            ("item e", 15.36),
            ("item f", 22.56),
            ("item g", 19.2),
            ("item h", 14.88),
            ("after", 18.0),
        ],
    );
}

#[test]
fn headers_and_footers_leave_the_grid() {
    let docx = docx_rs::Docx::new()
        .header(
            docx_rs::Header::new()
                .add_paragraph(line("header one", 10))
                .add_paragraph(line("header two", 10)),
        )
        .footer(
            docx_rs::Footer::new()
                .add_paragraph(line("footer one", 10))
                .add_paragraph(line("footer two", 10)),
        );
    let runs = runs(&packed_on_grid(docx, 360, vec![line("text", 10)]));

    assert_steps(&runs, "header one", &[("header two", 11.52)]);
    assert_steps(&runs, "footer one", &[("footer two", 11.52)]);
}

/// The steps over the edges of the table are left out: with the grid or without it, they
/// are up to 0.7pt off Word's.
#[test]
fn cells_follow_the_grid_only_with_the_compatibility_setting() {
    for (fixture, south_pier_pt, and_quay_pt) in [
        (FIXTURE, 12.0, 11.52),
        (FIXTURE_WITH_CELLS_ON_THE_GRID, 18.48, 18.0),
    ] {
        let runs = runs(fixture);
        assert_steps(
            &runs,
            "North pier",
            &[("South pier", south_pier_pt), ("and quay", and_quay_pt)],
        );
        assert_steps(&runs, "At least 24", &[("The harbour master", 18.0)]);
    }
}
