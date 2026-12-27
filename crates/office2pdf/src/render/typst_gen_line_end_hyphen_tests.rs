//! Lines that end after a hyphen of the text (issue #2409). Word, PowerPoint and Excel
//! start the next line without a second one, whatever the language.

use super::*;
use crate::ir::DocumentLanguage;
use crate::render::pdf::{PlacedGlyphRun, compiled_glyph_runs};

const FAMILY: &str = "Libertinus Serif";
/// The languages in which Typst repeats the hyphen.
const LANGUAGES: [&str; 7] = [
    "hr-HR", "cs-CZ", "dsb-DE", "pl-PL", "pt-BR", "sk-SK", "es-ES",
];

fn paragraph(text: &str, style: ParagraphStyle) -> Block {
    Block::Paragraph(Paragraph {
        style,
        runs: vec![Run {
            text: text.to_string(),
            style: TextStyle {
                font_family: Some(FAMILY.to_string()),
                font_size: Some(10.0),
                ..TextStyle::default()
            },
            href: None,
            footnote: None,
            inline_box: None,
        }],
    })
}

/// `text` in a column `width_pt` wide.
fn column(text: &str, width_pt: f64, alignment: Option<Alignment>) -> Block {
    let page_width_pt: f64 = PageSize::default().width - 2.0 * Margins::default().left;
    paragraph(
        text,
        ParagraphStyle {
            indent_right: Some(page_width_pt - width_pt),
            alignment,
            ..ParagraphStyle::default()
        },
    )
}

fn document(language: &str, blocks: Vec<Block>) -> Document {
    let mut document: Document = make_doc(vec![make_flow_page(blocks)]);
    document.styles.default_language = DocumentLanguage::from_office_tag(language);
    document
}

/// The lines of the first page with the width that each takes. A run that starts left of
/// the end of the one before it starts a line.
fn lines(document: &Document) -> Vec<(String, f64)> {
    let source: String = generate_typst(document).unwrap().source;
    let mut lines: Vec<(String, f64)> = Vec::new();
    let mut end_pt: f64 = f64::INFINITY;
    for PlacedGlyphRun {
        left_pt,
        text,
        advances_pt,
    } in compiled_glyph_runs(&source, 0, true).unwrap()
    {
        let width_pt: f64 = advances_pt.iter().sum();
        if left_pt < end_pt - 1.0 {
            lines.push((String::new(), 0.0));
        }
        let line = lines.last_mut().expect("the first run starts a line");
        line.0.push_str(&text);
        line.1 += width_pt;
        end_pt = left_pt + width_pt;
    }
    lines
}

fn texts(document: &Document) -> Vec<String> {
    lines(document).into_iter().map(|(text, _)| text).collect()
}

/// `texts` in columns of many widths look in `language` as they do in English.
fn assert_set_as_in_english(texts: &[&str], language: &str, alignment: Option<Alignment>) {
    for text in texts {
        let mut hyphens_at_line_ends: usize = 0;
        for width_pt in (30..260).step_by(10) {
            let [actual, expected] = [language, "en-US"].map(|language| {
                lines(&document(
                    language,
                    vec![column(text, f64::from(width_pt), alignment)],
                ))
            });
            let [actual_texts, expected_texts] = [&actual, &expected].map(|lines| {
                lines
                    .iter()
                    .map(|(text, _)| text.as_str())
                    .collect::<Vec<_>>()
            });
            assert_eq!(actual_texts, expected_texts, "{language}, {width_pt}pt");
            for ((text, actual_pt), (_, expected_pt)) in actual.iter().zip(&expected) {
                assert!(
                    (actual_pt - expected_pt).abs() < 0.01,
                    "{language}, {width_pt}pt, {text:?}: {actual_pt} != {expected_pt}"
                );
            }
            let (_, before_last) = expected_texts.split_last().expect("there are lines");
            hyphens_at_line_ends += before_last
                .iter()
                .filter(|text| text.ends_with('-'))
                .count();
        }
        assert!(hyphens_at_line_ends > 0, "no line of {text:?} ends so");
    }
}

#[test]
fn a_hyphen_at_a_line_end_is_not_repeated() {
    for language in LANGUAGES {
        assert_set_as_in_english(
            &["El plan franco-aleman y el taller teorico-practico del sector agro-industrial."],
            language,
            None,
        );
    }
}

#[test]
fn a_hyphen_changes_no_line_and_no_width() {
    assert_set_as_in_english(
        &[
            "Radna skupina za obalno-planinsku suradnju, tzv. „kulturno-povijesna”-karta.",
            "Razdoblje 2021-2027, tel. 01-234-567, kod A-12-B-x i vlak Pariz-London-Rim.",
            "Dvije--crte, -početna i završna- crta, (uz-sitne)-zagrade i AV-WA-To-Ty-fi-fl.",
            "Bez prijeloma: ne\u{2060}-\u{2060}moj, kraj-\u{A0}retka i pre\u{AD}pri\u{AD}ča\u{AD}ti-se.",
        ],
        "hr-HR",
        None,
    );
}

#[test]
fn a_justified_line_ends_at_a_hyphen_as_in_english() {
    assert_set_as_in_english(
        &["Radna skupina za obalno-planinsku suradnju objavila je plan svih staza otoka."],
        "hr-HR",
        Some(Alignment::Justify),
    );
}

#[test]
fn an_address_is_divided_as_in_english() {
    assert_set_as_in_english(
        &[
            "Vidi https://www.oto-karta.example/novi-putovi/sjeverna-obala/popis_2024.html i dalje.",
            "Vidi (www.oto-karta.example/novi-putovi) ili obalno-planinski https://a-b.example/c-d",
        ],
        "hr-HR",
        None,
    );
}

#[test]
fn a_hyphen_between_two_runs_is_not_repeated() {
    let mut block: Block = column("sjevero-", 45.0, None);
    if let Block::Paragraph(paragraph) = &mut block {
        let mut bold: Run = paragraph.runs[0].clone();
        bold.text = "istočne".to_string();
        bold.style.bold = Some(true);
        paragraph.runs.push(bold);
    }
    assert_eq!(
        texts(&document("hr-HR", vec![block])),
        ["sjevero-", "istočne"]
    );
}

/// Neither the fonts of a run nor anything else depends on the guard.
#[test]
fn the_markup_is_that_of_an_english_text() {
    let source = |language: &str| -> String {
        let text = "Obalno-planinski put 2021-2027";
        let blocks = vec![column(text, 80.0, None), make_paragraph(text)];
        generate_typst(&document(language, blocks)).unwrap().source
    };
    let croatian: String = source("hr-HR");
    assert!(croatian.contains("Obalno\\-\u{FE00}planinski put 2021\\-\u{200B}2027"));
    assert_eq!(
        croatian.replace('\u{FE00}', "").replace(
            "lang: \"hr\", region: \"HR\"",
            "lang: \"en\", region: \"US\""
        ),
        source("en-US")
    );
}

/// The patterns of the language and the hyphen that they put at the line end stay.
#[test]
fn automatic_hyphenation_keeps_its_hyphens() {
    let hyphenated = |language: &str, text: &str, width_pt: f64| -> Vec<String> {
        let mut document: Document = document(language, vec![column(text, width_pt, None)]);
        document.styles.hyphenates_automatically = true;
        texts(&document)
            .iter()
            .map(|text| text.trim_end().to_string())
            .collect()
    };
    let text = "Mapa sjevero-zapadnih poljoprivrednih područja";
    let croatian: Vec<String> = hyphenated("hr-HR", text, 80.0);
    assert_eq!(
        croatian,
        ["Mapa sjevero-za-", "padnih poljopri-", "vrednih područja"]
    );
    assert_ne!(croatian, hyphenated("en-US", text, 80.0));
    assert_eq!(
        hyphenated("hr-HR", "Mapa sjevero-vrh", 65.0),
        ["Mapa sjevero-", "vrh"]
    );
}

/// The entry of a heading in the table of contents, the heading and its bookmark.
#[test]
fn a_heading_with_a_hyphen_is_clean_everywhere() {
    let heading: Block = paragraph(
        "Obalno-planinski i ne-\u{2060}moj pre\u{AD}gled",
        ParagraphStyle {
            heading_level: Some(1),
            ..ParagraphStyle::default()
        },
    );
    let document: Document = document(
        "hr-HR",
        vec![
            Block::TableOfContents(crate::ir::TableOfContents::Headings { depth: 3 }),
            heading,
        ],
    );
    let expected = "Obalno-planinski i ne-moj pregled";
    let page: String = texts(&document).concat();
    assert_eq!(page.matches(expected).count(), 2, "{page:?}");

    let output = generate_typst(&document).unwrap();
    let pdf: Vec<u8> =
        crate::render::pdf::compile_to_pdf(&output.source, &output.images, None, &[], true, false)
            .unwrap();
    let toc = pdf_extract::Document::load_mem(&pdf)
        .unwrap()
        .get_toc()
        .unwrap();
    let titles: Vec<&str> = toc.toc.iter().map(|entry| entry.title.as_str()).collect();
    assert_eq!(titles, [expected]);
}

/// If Typst repeats the hyphen in more languages one day, they belong in the list of
/// `line_end_hyphens`.
#[test]
fn typst_repeats_the_hyphen_in_no_other_language() {
    let letters = || (b'a'..=b'z').map(char::from);
    let mut codes: Vec<String> = letters()
        .flat_map(|first| letters().map(move |second| format!("{first}{second}")))
        .collect();
    codes.extend(
        [
            "dsb", "hsb", "ast", "bar", "cnr", "csb", "fil", "gsw", "nds", "szl",
        ]
        .map(String::from),
    );
    let listed: String = codes.iter().map(|code| format!("\"{code}\",")).collect();
    let source: String = format!(
        "#set page(width: 100pt, height: auto, margin: 10pt)\n\
         #set text(font: \"{FAMILY}\", size: 10pt)\n\
         #for code in ({listed}) [#block(width: 20pt, text(lang: code)[#code\\-next])]"
    );
    let mut repeated: Vec<String> = Vec::new();
    let mut code: String = String::new();
    let runs = compiled_glyph_runs(&source, 0, true).unwrap();
    // The first run of each line.
    for run in runs.iter().filter(|run| run.left_pt < 10.5) {
        if run.text.starts_with('-') {
            repeated.push(code.clone());
        } else if let Some(language) = run.text.strip_suffix('-') {
            code = language.to_string();
        }
    }
    let mut expected: Vec<&str> = LANGUAGES
        .iter()
        .filter_map(|tag| tag.split('-').next())
        .collect();
    repeated.sort_unstable();
    expected.sort_unstable();
    assert_eq!(repeated, expected);
}
