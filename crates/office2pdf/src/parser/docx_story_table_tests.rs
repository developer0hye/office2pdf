//! A table in a header or footer stands between the story's paragraphs
//! (issue #2411). The distances are Word's for Mac 16.118.1 in Arial 11pt.

use super::horizontal_rule_tests::build_docx_with_header_and_footer;
use super::*;

const FONTS: &str = r#"<w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="22"/>"#;
/// Paragraphs without gaps, and with 6pt above and below.
const TIGHT: &str = r#"<w:spacing w:before="0" w:after="0"/>"#;
const SPACED: &str = r#"<w:spacing w:before="120" w:after="120"/>"#;
/// A single line of 0.5pt, in the eighths of a point of `w:sz`.
const THIN: usize = 4;

fn line(text: &str, properties: &str) -> String {
    let run: String = if text.is_empty() {
        String::new()
    } else {
        format!("<w:r><w:rPr>{FONTS}</w:rPr><w:t>{text}</w:t></w:r>")
    };
    format!("<w:p><w:pPr>{properties}<w:rPr>{FONTS}</w:rPr></w:pPr>{run}</w:p>")
}

/// A table of one column, one row per text, with single borders all around.
fn table(rows: &[&str], border: usize) -> String {
    let borders: String = ["top", "left", "bottom", "right", "insideH", "insideV"]
        .iter()
        .map(|side| format!(r#"<w:{side} w:val="single" w:sz="{border}" w:color="000000"/>"#))
        .collect();
    let rows: String = rows
        .iter()
        .map(|text| {
            format!(
                r#"<w:tr><w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>{}</w:tc></w:tr>"#,
                line(text, TIGHT)
            )
        })
        .collect();
    format!(
        r#"<w:tbl><w:tblPr><w:tblW w:w="3000" w:type="dxa"/><w:tblBorders>{borders}</w:tblBorders></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid>{rows}</w:tbl>"#
    )
}

fn parse(header: &str, footer: &str) -> crate::ir::Document {
    let data: Vec<u8> = build_docx_with_header_and_footer(header, footer);
    let (document, _) = DocxParser.parse(&data, &ConvertOptions::default()).unwrap();
    document
}

/// The baseline of each of `texts` on the first page, in points.
#[cfg(not(target_arch = "wasm32"))]
fn baselines(header: &str, footer: &str, texts: &[&str]) -> Vec<f64> {
    let source: String = crate::render::typst_gen::generate_typst(&parse(header, footer))
        .unwrap()
        .source;
    let runs = crate::render::pdf::compiled_text_runs(&source, 0).unwrap();
    texts
        .iter()
        .map(|text| {
            runs.iter()
                .find(|run| run.text.contains(text))
                .unwrap_or_else(|| panic!("no {text} in {source}"))
                .baseline_pt
        })
        .collect()
}

/// The first line of a header, the last line of a footer, and the height of a
/// line, from stories without a table.
#[cfg(not(target_arch = "wasm32"))]
fn plain_story() -> (f64, f64, f64) {
    let story: String = line("one", TIGHT) + &line("two", TIGHT);
    let header: Vec<f64> = baselines(&story, "", &["one", "two"]);
    let footer: Vec<f64> = baselines("", &story, &["two"]);
    (header[0], footer[0], header[1] - header[0])
}

#[cfg(not(target_arch = "wasm32"))]
#[track_caller]
fn assert_close(actual: &[f64], expected: &[f64]) {
    assert_eq!(actual.len(), expected.len());
    assert!(
        actual
            .iter()
            .zip(expected)
            .all(|(actual, expected)| (actual - expected).abs() < 0.5),
        "the lines stand at {actual:?}, not {expected:?}"
    );
}

/// Each row of a table is a line and a border high, and the table has one more
/// border than rows.
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn a_story_stacks_its_tables_and_paragraphs_in_order() {
    let (top, bottom, pitch) = plain_story();
    let story: String = line("above", TIGHT)
        + &table(&["row1", "row2"], THIN)
        + &line("between", TIGHT)
        + &table(&["other"], THIN)
        + &line("below", TIGHT);
    let texts = ["above", "row1", "row2", "between", "other", "below"];
    let offsets: Vec<f64> = [0.0, 0.5, 1.0, 1.5, 2.0, 2.5]
        .iter()
        .zip(0..)
        .map(|(borders, lines)| borders + f64::from(lines) * pitch)
        .collect();
    let height: f64 = offsets[5];

    let header: Vec<f64> = baselines(&story, "", &texts);
    assert_close(
        &header,
        &offsets.iter().map(|y| top + y).collect::<Vec<_>>(),
    );
    let footer: Vec<f64> = baselines("", &story, &texts);
    assert_close(
        &footer,
        &offsets
            .iter()
            .map(|y| bottom - height + y)
            .collect::<Vec<_>>(),
    );
}

/// Word ends every header and footer with a paragraph, so below a table that
/// comes last there is an empty line.
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn an_empty_line_below_a_footer_table_lifts_it() {
    let (top, bottom, pitch) = plain_story();
    let story: String = table(&["cell"], THIN) + &line("", TIGHT);
    assert_close(&baselines("", &story, &["cell"]), &[bottom - pitch - 0.5]);
    assert_close(&baselines(&story, "", &["cell"]), &[top + 0.5]);
    let lower: String = line("", TIGHT) + &story;
    assert_close(&baselines(&lower, "", &["cell"]), &[top + pitch + 0.5]);
}

/// The text of a footer's cell stands at the top of a taller row.
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn a_tall_footer_row_keeps_its_text_at_the_top() {
    let (_, bottom, pitch) = plain_story();
    let tall: String = table(&["cell"], THIN).replace(
        "<w:tr>",
        r#"<w:tr><w:trPr><w:trHeight w:val="1200"/></w:trPr>"#,
    );
    let story: String = tall + &line("", TIGHT);
    let row_top: f64 = bottom - 60.0 - 0.5;
    assert_close(&baselines("", &story, &["cell"]), &[row_top]);
    assert!(pitch < 60.0);
}

/// The gaps on the two sides of a table do not collapse into one.
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn a_table_keeps_the_gaps_of_the_paragraphs_around_it() {
    let (top, bottom, pitch) = plain_story();
    let story: String = line("above", SPACED) + &table(&["cell"], THIN) + &line("below", SPACED);
    let texts = ["above", "cell", "below"];
    let first: f64 = top + 6.0;
    let last: f64 = bottom - 6.0;
    assert_close(
        &baselines(&story, "", &texts),
        &[first, first + pitch + 6.5, first + 2.0 * pitch + 13.0],
    );
    assert_close(
        &baselines("", &story, &texts),
        &[last - 2.0 * pitch - 13.0, last - pitch - 6.5, last],
    );
}

/// A paragraph with a rule below it starts under the table as well, and thick
/// borders count in full.
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn a_ruled_paragraph_and_a_thick_border_keep_clear_of_each_other() {
    let (top, _, pitch) = plain_story();
    let rule =
        r#"<w:pBdr><w:bottom w:val="single" w:sz="8" w:space="1" w:color="FF0000"/></w:pBdr>"#;
    for border in [THIN, 24] {
        let story: String = table(&["cell"], border) + &line("below", &format!("{rule}{TIGHT}"));
        let borders: f64 = 2.0 * border as f64 / 8.0;
        assert_close(&baselines(&story, "", &["below"]), &[top + pitch + borders]);
    }
}

/// The body starts right below a header of two tables that fills its band.
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn the_body_starts_below_the_tables_and_their_borders() {
    let (_, _, pitch) = plain_story();
    let part: String = table(&["1", "2", "3", "4"], THIN) + &line("below", TIGHT);
    let source: String = crate::render::typst_gen::generate_typst(&parse(&part.repeat(2), ""))
        .unwrap()
        .source;
    let (_, margins) = source.split_once("margin: (top: ").unwrap();
    let top_margin: f64 = margins.split_once("pt").unwrap().0.parse().unwrap();
    let ten_lines_and_borders: f64 = 10.0 * pitch + 10.0 * 0.5;
    assert!(
        (top_margin - (36.0 + ten_lines_and_borders)).abs() < 0.05,
        "the body starts at {top_margin}pt"
    );
}
