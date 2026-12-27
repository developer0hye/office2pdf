use crate::ir::{Block, HFInline, Page, Run};
use crate::parser::docx_math::tests::{package, parse};

const ON: &str = "<w:smallCaps/>";
const OFF: &str = r#"<w:smallCaps w:val="0"/>"#;

fn text(properties: &str, text: &str) -> String {
    format!(r#"<w:r><w:rPr>{properties}</w:rPr><w:t xml:space="preserve">{text}</w:t></w:r>"#)
}

fn paragraph(style: &str, runs: &str) -> String {
    format!(r#"<w:p><w:pPr><w:pStyle w:val="{style}"/></w:pPr>{runs}</w:p>"#)
}

fn style(kind: &str, id: &str, base: &str, properties: &str) -> String {
    let base: String = if base.is_empty() {
        String::new()
    } else {
        format!(r#"<w:basedOn w:val="{base}"/>"#)
    };
    format!(
        r#"<w:style w:type="{kind}" w:styleId="{id}"><w:name w:val="{id}"/>{base}<w:rPr>{properties}</w:rPr></w:style>"#
    )
}

fn runs_of(blocks: &[Block]) -> Vec<&Run> {
    blocks
        .iter()
        .flat_map(|block| -> Vec<&Run> {
            match block {
                Block::Paragraph(paragraph) => paragraph
                    .runs
                    .iter()
                    .flat_map(|run| match (&run.inline_box, &run.footnote) {
                        (Some(inline_box), _) => runs_of(&inline_box.content),
                        (_, Some(note)) => note.content.iter().collect(),
                        _ => vec![run],
                    })
                    .collect(),
                Block::List(list) => list
                    .items
                    .iter()
                    .flat_map(|item| item.content.iter().flat_map(|paragraph| &paragraph.runs))
                    .collect(),
                Block::Table(table) => table
                    .rows
                    .iter()
                    .flat_map(|row| &row.cells)
                    .flat_map(|cell| runs_of(&cell.content))
                    .collect(),
                Block::FloatingTextBox(text_box) => runs_of(&text_box.content),
                other => panic!("the tests have no {other:?}"),
            }
        })
        .collect()
}

/// The texts of `runs` with small capitals.
fn small(runs: &[&Run]) -> Vec<String> {
    runs.iter()
        .filter(|run| run.style.small_caps == Some(true))
        .map(|run| run.text.trim().to_string())
        .collect()
}

fn small_in(body: &str, parts: &[(&str, &str, &str, &str)]) -> Vec<String> {
    let document = parse(&package(body, parts));
    let Some(Page::Flow(page)) = document.pages.first() else {
        panic!("a DOCX section is a flow page");
    };
    small(&runs_of(&page.content))
}

fn small_with_styles(body: &str, styles: &str) -> Vec<String> {
    small_in(body, &[("styles", "styles", "w:styles", styles)])
}

#[test]
fn a_run_states_its_small_capitals() {
    let body: String = paragraph(
        "",
        &[
            text(ON, "on"),
            text("", "none"),
            text(OFF, "off"),
            text(r#"<w:smallCaps w:val="false"/>"#, "false"),
            text(r#"<w:b/><w:smallCaps w:val="true"/>"#, "true"),
            // A run without properties, and what a run had before a tracked change.
            "<w:r><w:t>bare</w:t></w:r>".to_string(),
            text(
                r#"<w:rPrChange w:id="1" w:author="a"><w:rPr><w:smallCaps/></w:rPr></w:rPrChange>"#,
                "before",
            ),
            "<w:r><w:rPr/><w:t>empty</w:t></w:r>".to_string(),
        ]
        .concat(),
    );
    assert_eq!(small_in(&body, &[]), ["on", "true"]);
}

/// Issue #2292: the document defaults state them, and a run can switch them off.
#[test]
fn the_document_defaults_state_small_capitals() {
    let styles: String =
        format!("<w:docDefaults><w:rPrDefault><w:rPr>{ON}</w:rPr></w:rPrDefault></w:docDefaults>");
    let body: String = paragraph(
        "",
        &[
            text("", "inherited"),
            text(OFF, "off"),
            "<w:r><w:t>bare</w:t></w:r>".to_string(),
        ]
        .concat(),
    );
    assert_eq!(small_with_styles(&body, &styles), ["inherited", "bare"]);
}

/// Measured in Word: table, paragraph and character style each turn the property around,
/// and a direct one decides alone.
#[test]
fn small_capitals_toggle_between_the_styles() {
    let family: String = [
        style("table", "T", "", ON),
        style("paragraph", "P", "", ON),
        style("paragraph", "PBased", "P", "<w:b/>"),
        style("paragraph", "POff", "P", OFF),
        style("character", "C", "", ON),
        style("character", "COff", "C", OFF),
    ]
    .concat();
    let defaults: String = format!(
        "<w:docDefaults><w:rPrDefault><w:rPr>{ON}</w:rPr></w:rPrDefault></w:docDefaults>{family}"
    );
    // Table, paragraph and character style and direct property, and the result without and
    // with document defaults that state small capitals.
    let cases: [(&str, &str, &str, &str, bool, bool); 14] = [
        ("", "", "", "", false, true),
        ("", "P", "", "", true, true),
        ("", "PBased", "", "", true, true),
        ("", "POff", "", "", false, false),
        ("", "", "C", "", true, true),
        ("", "", "COff", "", false, false),
        ("", "P", "C", "", false, true),
        ("T", "", "", "", true, true),
        ("T", "P", "", "", false, true),
        ("T", "P", "C", "", true, true),
        ("", "POff", "COff", "", false, true),
        ("", "P", "C", ON, true, true),
        ("", "P", "", OFF, false, false),
        ("T", "", "", OFF, false, false),
    ];
    for (table, paragraph_style, character, direct, plain, with_defaults) in cases {
        let run: String = text(
            &format!(r#"<w:rStyle w:val="{character}"/>{direct}"#),
            "text",
        );
        let mut body: String = paragraph(paragraph_style, &run);
        if !table.is_empty() {
            body = format!(
                r#"<w:tbl><w:tblPr><w:tblStyle w:val="{table}"/></w:tblPr><w:tblGrid/><w:tr><w:tc>{body}</w:tc></w:tr></w:tbl><w:p/>"#
            );
        }
        for (styles, expected) in [(&family, plain), (&defaults, with_defaults)] {
            assert_eq!(
                small_with_styles(&body, styles) == ["text"],
                expected,
                "table {table:?}, paragraph {paragraph_style:?}, character {character:?}, \
                 direct {direct:?}, defaults {}",
                styles == &defaults
            );
        }
    }
}

#[test]
fn the_first_row_of_a_table_style_has_small_capitals() {
    let styles: String = format!(
        r#"<w:style w:type="table" w:styleId="T"><w:name w:val="T"/><w:tblStylePr w:type="firstRow"><w:rPr>{ON}</w:rPr></w:tblStylePr></w:style>"#
    );
    let row = |runs: &str| format!("<w:tr><w:tc>{}</w:tc></w:tr>", paragraph("", runs));
    let body: String = format!(
        r#"<w:tbl><w:tblPr><w:tblStyle w:val="T"/><w:tblLook w:firstRow="1"/></w:tblPr><w:tblGrid/>{}{}</w:tbl><w:p/>"#,
        row(&[text("", "head"), text(OFF, "off")].concat()),
        row(&text("", "body")),
    );
    assert_eq!(small_with_styles(&body, &styles), ["head"]);
}

/// The styles reach every part with paragraphs, not only the body.
#[test]
fn notes_headers_and_text_boxes_have_small_capitals() {
    let styles: String = style("paragraph", "P", "", ON);
    let inner: String = paragraph("P", &text("", "boxed"));
    let text_box: String = format!(
        r#"<w:r><w:drawing><wp:inline><wp:extent cx="1270000" cy="635000"/><a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp><wps:txbx><w:txbxContent>{inner}</w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>"#
    );
    let note: String = r#"<w:r><w:footnoteReference w:id="2"/></w:r>"#.to_string();
    let body: String = [
        paragraph("", &[text("", "around"), text_box].concat()),
        paragraph("P", &[text("", "body"), note].concat()),
        r#"<w:sectPr><w:headerReference w:type="default" r:id="header1"/></w:sectPr>"#.to_string(),
    ]
    .concat();
    let footnotes: String = format!(
        r#"<w:footnote w:id="2">{}</w:footnote>"#,
        paragraph("P", &text("", "note"))
    );
    let header: String = paragraph("P", &[text("", "head"), text(OFF, "off")].concat());
    let document = parse(&package(
        &body,
        &[
            ("styles", "styles", "w:styles", &styles),
            ("footnotes", "footnotes", "w:footnotes", &footnotes),
            ("header1", "header", "w:hdr", &header),
        ],
    ));
    let Some(Page::Flow(page)) = document.pages.first() else {
        panic!("a DOCX section is a flow page");
    };
    assert_eq!(small(&runs_of(&page.content)), ["boxed", "body", "note"]);
    let header_runs: Vec<&Run> = page
        .header
        .as_ref()
        .expect("the section has a header")
        .paragraphs
        .iter()
        .flat_map(|paragraph| &paragraph.elements)
        .filter_map(|element| match element {
            HFInline::Run(run) => Some(run),
            _ => None,
        })
        .collect();
    assert_eq!(small(&header_runs), ["head"]);
}

/// Measured in Word: neither the level, nor the mark, nor the style of the paragraph gives
/// the label small capitals.
#[test]
fn the_label_of_a_list_has_no_small_capitals() {
    let styles: String = style("paragraph", "P", "", ON);
    let numbering: String = format!(
        r#"<w:abstractNum w:abstractNumId="1"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="lowerLetter"/><w:lvlText w:val="Item %1"/><w:rPr>{ON}</w:rPr></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="1"/></w:num>"#
    );
    let body: String = format!(
        r#"<w:p><w:pPr><w:pStyle w:val="P"/><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr><w:rPr>{ON}</w:rPr></w:pPr>{}</w:p>"#,
        text("", "text")
    );
    let document = parse(&package(
        &body,
        &[
            ("styles", "styles", "w:styles", &styles),
            ("numbering", "numbering", "w:numbering", &numbering),
        ],
    ));
    let Some(Page::Flow(page)) = document.pages.first() else {
        panic!("a DOCX section is a flow page");
    };
    assert_eq!(small(&runs_of(&page.content)), ["text"]);
    let Some(Block::List(list)) = page.content.first() else {
        panic!("the paragraph is a list");
    };
    for style in list
        .level_styles
        .values()
        .filter_map(|level| level.marker_style.as_ref())
    {
        assert_ne!(style.small_caps, Some(true));
    }
}

/// The mark of a run is no character of it: a real `w:ptab` and the place of a note stay.
#[test]
fn the_mark_leaves_the_characters_of_the_run_alone() {
    let run = |properties: &str| {
        format!(
            r#"<w:r>{properties}<w:t>a</w:t><w:ptab w:relativeTo="margin" w:alignment="center" w:leader="none"/><w:t>b</w:t><w:footnoteReference w:id="2"/></w:r>"#
        )
    };
    let footnotes: &str =
        r#"<w:footnote w:id="2"><w:p><w:r><w:t>note</w:t></w:r></w:p></w:footnote>"#;
    let texts = |properties: &str| -> Vec<String> {
        let document = parse(&package(
            &paragraph("", &[run(properties), text("", "after")].concat()),
            &[("footnotes", "footnotes", "w:footnotes", footnotes)],
        ));
        let Some(Page::Flow(page)) = document.pages.first() else {
            panic!("a DOCX section is a flow page");
        };
        runs_of(&page.content)
            .iter()
            .map(|run| run.text.clone())
            .collect()
    };
    let expected: Vec<String> = texts("<w:rPr><w:b/></w:rPr>");
    assert!(expected.iter().any(|text| text.contains("note")));
    assert_eq!(texts(&format!("<w:rPr>{ON}</w:rPr>")), expected);
}
