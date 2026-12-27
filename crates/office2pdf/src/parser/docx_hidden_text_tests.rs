use crate::ir::{Block, Document, HFInline, Page, Paragraph, Run};
use crate::parser::docx_math::tests::{package, parse};

const HIDDEN: &str = "<w:vanish/>";
const HIDDEN_MARK: &str = "<w:rPr><w:vanish/></w:rPr>";

fn run_of(properties: &str, content: &str) -> String {
    format!("<w:r><w:rPr>{properties}</w:rPr>{content}</w:r>")
}

fn text(text: &str) -> String {
    run_of("", &format!(r#"<w:t xml:space="preserve">{text}</w:t>"#))
}

fn hidden(text: &str) -> String {
    run_of(
        HIDDEN,
        &format!(r#"<w:t xml:space="preserve">{text}</w:t>"#),
    )
}

fn paragraph(properties: &str, content: &str) -> String {
    format!("<w:p><w:pPr>{properties}</w:pPr>{content}</w:p>")
}

/// A paragraph whose text and mark are hidden.
fn hidden_paragraph(properties: &str) -> String {
    paragraph(&format!("{properties}{HIDDEN_MARK}"), &hidden("gone"))
}

fn table(cells: &[&str]) -> String {
    let cells: String = cells
        .iter()
        .map(|cell| format!("<w:tc>{cell}</w:tc>"))
        .collect();
    format!("<w:tbl><w:tblGrid/><w:tr>{cells}</w:tr></w:tbl>")
}

fn field(runs: [&str; 5]) -> String {
    let [begin, instruction, separate, result, end] = runs;
    [
        run_of(begin, r#"<w:fldChar w:fldCharType="begin"/>"#),
        instruction.to_string(),
        run_of(separate, r#"<w:fldChar w:fldCharType="separate"/>"#),
        result.to_string(),
        run_of(end, r#"<w:fldChar w:fldCharType="end"/>"#),
    ]
    .concat()
}

fn hidden_field(instruction: &str) -> String {
    let instruction: String = run_of(
        HIDDEN,
        &format!("<w:instrText> {instruction} </w:instrText>"),
    );
    field([HIDDEN, &instruction, HIDDEN, &hidden("7"), HIDDEN])
}

/// What the lines of a line of runs show: a note is `[its text]`, or `(its text)`
/// without a mark, and a box or an equation in the line `{its lines}`.
fn line(runs: &[Run]) -> String {
    runs.iter()
        .map(|run| {
            if let Some(note) = &run.footnote {
                return if run.style.color_alpha == Some(0.0) {
                    format!("({})", line(&note.content))
                } else {
                    format!("[{}]", line(&note.content))
                };
            }
            match &run.inline_box {
                Some(inline_box) => format!("{{{}}}", lines(&inline_box.content).join("/")),
                None => run.text.clone(),
            }
        })
        .collect()
}

fn lines(blocks: &[Block]) -> Vec<String> {
    let paragraph_lines = |paragraph: &Paragraph| vec![line(&paragraph.runs)];
    blocks
        .iter()
        .flat_map(|block| match block {
            Block::Paragraph(paragraph) => paragraph_lines(paragraph),
            Block::Caption(caption) => paragraph_lines(&caption.paragraph),
            Block::List(list) => list
                .items
                .iter()
                .flat_map(|item| item.content.iter().map(|paragraph| line(&paragraph.runs)))
                .collect(),
            Block::Table(table) => table
                .rows
                .iter()
                .flat_map(|row| &row.cells)
                .map(|cell| format!("|{}|", lines(&cell.content).join("/")))
                .collect(),
            Block::FloatingTextBox(text_box) => {
                vec![format!("{{{}}}", lines(&text_box.content).join("/"))]
            }
            Block::MathEquation(equation) => vec![format!("${}$", equation.content)],
            Block::PageBreak => vec!["page break".to_string()],
            Block::ColumnBreak => vec!["column break".to_string()],
            other => panic!("the tests have no {other:?}"),
        })
        .collect()
}

fn body_lines(document: &Document) -> Vec<String> {
    document
        .pages
        .iter()
        .flat_map(|page| match page {
            Page::Flow(page) => lines(&page.content),
            _ => panic!("a DOCX section is a flow page"),
        })
        .collect()
}

fn printed(body: &str) -> Vec<String> {
    body_lines(&parse(&package(body, &[])))
}

fn printed_with(body: &str, part: &str, content: &str) -> Vec<String> {
    let root: String = format!("w:{part}");
    body_lines(&parse(&package(body, &[(part, part, &root, content)])))
}

/// Word reads the value of `w:vanish`, and prints text with only one of the other two.
#[test]
fn a_direct_vanish_hides_a_run_unless_it_is_off() {
    let cases: [(&str, &str); 10] = [
        ("<w:vanish/>", "ac"),
        (r#"<w:vanish w:val="1"/>"#, "ac"),
        (r#"<w:vanish w:val="true"/>"#, "ac"),
        (r#"<w:vanish w:val="on"/>"#, "ac"),
        (r#"<w:vanish w:val="0"/>"#, "abc"),
        (r#"<w:vanish w:val="false"/>"#, "abc"),
        (r#"<w:vanish w:val="off"/>"#, "abc"),
        ("<w:specVanish/>", "abc"),
        ("<w:webHidden/>", "abc"),
        // A tracked change of the formatting keeps what the run had before.
        (
            r#"<w:rPrChange w:id="1" w:author="a"><w:rPr><w:vanish/></w:rPr></w:rPrChange>"#,
            "abc",
        ),
    ];
    for (properties, expected) in cases {
        let body: String = paragraph(
            "",
            &[text("a"), run_of(properties, "<w:t>b</w:t>"), text("c")].concat(),
        );
        assert_eq!(printed(&body), [expected], "{properties}");
    }
}

/// The styles of a table, a paragraph and a run toggle: two of them that hide show the text.
/// Under document defaults that hide, only a style that says otherwise toggles.
#[test]
fn styles_that_hide_toggle() {
    let style = |kind: &str, id: &str, base: &str, properties: &str| {
        let base: String = if base.is_empty() {
            String::new()
        } else {
            format!(r#"<w:basedOn w:val="{base}"/>"#)
        };
        format!(
            r#"<w:style w:type="{kind}" w:styleId="{id}"><w:name w:val="{id}"/>{base}<w:rPr>{properties}</w:rPr></w:style>"#
        )
    };
    const SHOWN: &str = r#"<w:vanish w:val="0"/>"#;
    let styles: String = [
        style("paragraph", "P", "", HIDDEN),
        style("paragraph", "PBased", "P", "<w:b/>"),
        style("paragraph", "PShown", "P", SHOWN),
        style("character", "C", "", HIDDEN),
        style("character", "CBased", "C", ""),
        style("character", "CShown", "C", SHOWN),
        style("character", "Loop", "Loop", ""),
        style("table", "T", "", HIDDEN),
    ]
    .concat();
    // Table, paragraph and character style and direct property of the text, and whether it
    // shows without and with document defaults that hide.
    let cases: [(&str, &str, &str, &str, bool, bool); 19] = [
        ("", "", "", "", true, false),
        ("", "P", "", "", false, false),
        ("", "PBased", "", "", false, false),
        ("", "PShown", "", "", true, true),
        ("", "", "C", "", false, false),
        ("", "", "CBased", "", false, false),
        ("", "", "CShown", "", true, true),
        ("", "", "Loop", "", true, false),
        ("", "", "Undefined", "", true, false),
        ("T", "", "", "", false, false),
        ("", "P", "C", "", true, false),
        ("T", "P", "", "", true, false),
        ("T", "", "C", "", true, false),
        ("T", "P", "C", "", false, false),
        ("", "P", "CShown", "", false, true),
        ("", "PShown", "CShown", "", true, false),
        ("", "P", "", SHOWN, true, true),
        ("", "", "C", SHOWN, true, true),
        ("", "P", "C", HIDDEN, false, false),
    ];
    for (table_style, paragraph_style, run_style, direct, shows, shows_by_default) in cases {
        let paragraph: String = paragraph(
            &format!(r#"<w:pStyle w:val="{paragraph_style}"/>"#),
            &run_of(
                &format!(r#"<w:rStyle w:val="{run_style}"/>{direct}"#),
                "<w:t>text</w:t>",
            ),
        );
        let body: String = format!(
            r#"<w:tbl><w:tblPr><w:tblStyle w:val="{table_style}"/></w:tblPr><w:tblGrid/><w:tr><w:tc>{paragraph}</w:tc></w:tr></w:tbl>"#
        );
        for (defaults, shows) in [("", shows), (HIDDEN, shows_by_default)] {
            let styles: String = format!(
                "<w:docDefaults><w:rPrDefault><w:rPr>{defaults}</w:rPr></w:rPrDefault></w:docDefaults>{styles}"
            );
            assert_eq!(
                printed_with(&body, "styles", &styles),
                [if shows { "|text|" } else { "||" }],
                "{defaults} {table_style} {paragraph_style} {run_style} {direct}"
            );
        }
    }
}

/// Where a table style hides the text of some cells, Word shows what a character style
/// hides there too. Which cells these are is not known, so nothing of it may be lost.
#[test]
fn a_table_style_that_varies_loses_no_text() {
    let styles: &str = r#"<w:style w:type="table" w:styleId="T"><w:tblStylePr w:type="firstRow"><w:rPr><w:vanish/></w:rPr></w:tblStylePr></w:style><w:style w:type="character" w:styleId="C"><w:rPr><w:vanish/></w:rPr></w:style>"#;
    let cell: String = paragraph(
        "",
        &[
            run_of(r#"<w:rStyle w:val="C"/>"#, "<w:t>shown</w:t>"),
            hidden("gone"),
        ]
        .concat(),
    );
    let body: String = format!(
        r#"<w:tbl><w:tblPr><w:tblStyle w:val="T"/></w:tblPr><w:tblGrid/><w:tr><w:tc>{cell}</w:tc></w:tr></w:tbl>"#
    );
    assert_eq!(printed_with(&body, "styles", styles), ["|shown|"]);
}

/// A paragraph without a style, or with one the document does not define, has the default
/// paragraph style. A run does not take the default character style.
#[test]
fn the_default_paragraph_style_hides_and_the_default_character_style_does_not() {
    let body: String = [
        text("bare"),
        run_of(r#"<w:vanish w:val="0"/>"#, "<w:t>shown</w:t>"),
    ]
    .concat();
    let body: String =
        format!("<w:p>{body}</w:p>") + &paragraph(r#"<w:pStyle w:val="Undefined"/>"#, &body);
    let default_style = |kind: &str| {
        format!(
            r#"<w:style w:type="{kind}" w:default="1" w:styleId="Default"><w:rPr><w:vanish/></w:rPr></w:style>"#
        )
    };
    assert_eq!(
        printed_with(&body, "styles", &default_style("paragraph")),
        ["shown", "shown"]
    );
    assert_eq!(
        printed_with(&body, "styles", &default_style("character")),
        ["bareshown", "bareshown"]
    );
}

#[test]
fn a_hidden_run_shows_nothing_that_it_holds() {
    let text_box: &str = r#"<w:drawing><wp:anchor behindDoc="0"><wp:positionH relativeFrom="column"><wp:posOffset>0</wp:posOffset></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV><wp:extent cx="1270000" cy="635000"/><wp:wrapNone/><a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp><wps:txbx><w:txbxContent><w:p><w:r><w:t>box</w:t></w:r></w:p></w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing>"#;
    let shown: String = paragraph("", &[text("a"), run_of("", text_box), text("b")].concat());
    assert!(
        printed(&shown).contains(&"{box}".to_string()),
        "{:?}",
        printed(&shown)
    );

    for content in [
        "<w:tab/>",
        "<w:br/>",
        "<w:cr/>",
        r#"<w:br w:type="page"/>"#,
        r#"<w:br w:type="column"/>"#,
        "<w:noBreakHyphen/>",
        r#"<w:sym w:font="Wingdings" w:char="F0A8"/>"#,
        text_box,
    ] {
        let body: String = paragraph(
            "",
            &[text("a"), run_of(HIDDEN, content), text("b")].concat(),
        );
        assert_eq!(printed(&body), ["ab"], "{content}");
    }
}

#[test]
fn runs_in_other_elements_of_a_paragraph_are_hidden() {
    for (start, end) in [
        (r#"<w:hyperlink w:anchor="there">"#, "</w:hyperlink>"),
        (r#"<w:ins w:id="1" w:author="a">"#, "</w:ins>"),
        ("<w:sdt><w:sdtContent>", "</w:sdtContent></w:sdt>"),
        (r#"<w:smartTag w:element="e">"#, "</w:smartTag>"),
    ] {
        let body: String = paragraph(
            "",
            &format!("{}{start}{}{}{end}", text("a"), hidden("b"), text("c")),
        );
        assert_eq!(printed(&body), ["ac"], "{start}");
    }
}

#[test]
fn an_equation_is_hidden_run_by_run() {
    let math_run = |properties: &str, text: &str| {
        format!("<m:r><w:rPr>{properties}</w:rPr><m:t>{text}</m:t></m:r>")
    };
    let part: String = math_run("", "x") + &math_run(HIDDEN, "y");
    let whole: String = math_run(HIDDEN, "x") + &math_run(HIDDEN, "y");
    let body: String = [
        paragraph("", &format!("{}<m:oMath>{part}</m:oMath>", text("a"))),
        paragraph("", &format!("{}<m:oMath>{whole}</m:oMath>", text("b"))),
        paragraph(
            "",
            &format!(
                "{}<m:oMathPara><m:oMath>{whole}</m:oMath></m:oMathPara>",
                text("c")
            ),
        ),
    ]
    .concat();
    assert_eq!(printed(&body), ["a{$x$}", "b", "c"]);
}

#[test]
fn text_is_hidden_in_every_story() {
    let line: String = format!("<w:p>{}{}</w:p>", hidden("gone"), text("shown"));
    let body: String = format!(
        concat!(
            r#"<w:p><w:r><w:t>text</w:t></w:r><w:r><w:footnoteReference w:id="2"/></w:r><w:r><w:endnoteReference w:id="2"/></w:r></w:p>"#,
            "{table}",
            r#"<w:sectPr><w:headerReference w:type="default" r:id="header1"/><w:footerReference w:type="default" r:id="footer1"/></w:sectPr>"#,
        ),
        table = table(&[&line]),
    );
    let note = |kind: &str| format!(r#"<w:{kind} w:id="2">{line}</w:{kind}>"#);
    let document: Document = parse(&package(
        &body,
        &[
            ("header1", "header", "w:hdr", &line),
            ("footer1", "footer", "w:ftr", &line),
            ("footnotes", "footnotes", "w:footnotes", &note("footnote")),
            ("endnotes", "endnotes", "w:endnotes", &note("endnote")),
        ],
    ));
    assert_eq!(body_lines(&document), ["text[shown][shown]", "|shown|"]);
    let Page::Flow(page) = &document.pages[0] else {
        panic!("a DOCX section is a flow page");
    };
    for story in [&page.header, &page.footer] {
        let paragraphs = &story.as_ref().expect("the section has both").paragraphs;
        let texts: Vec<&str> = paragraphs[0]
            .elements
            .iter()
            .map(|element| match element {
                HFInline::Run(run) => run.text.as_str(),
                other => panic!("the story holds text: {other:?}"),
            })
            .collect();
        assert_eq!(texts, ["shown"]);
    }
}

/// Word prints the note of a hidden reference, and counts it, but not its mark.
#[test]
fn a_hidden_note_reference_leaves_its_note() {
    let notes: &str = r#"<w:footnote w:id="2"><w:p><w:r><w:t>first</w:t></w:r></w:p></w:footnote><w:footnote w:id="3"><w:p><w:r><w:t>second</w:t></w:r></w:p></w:footnote>"#;
    let reference = |properties: &str, id: u32| {
        run_of(
            properties,
            &format!(r#"<w:footnoteReference w:id="{id}"/>"#),
        )
    };
    let body: String = paragraph(
        "",
        &[
            text("a"),
            reference(HIDDEN, 2),
            text("b"),
            reference(r#"<w:vanish w:val="0"/>"#, 3),
        ]
        .concat(),
    );
    assert_eq!(
        printed_with(&body, "footnotes", notes),
        ["a(first)b[second]"]
    );

    let body: String = [
        paragraph("", &text("a")),
        paragraph(
            HIDDEN_MARK,
            &[hidden("gone"), reference(HIDDEN, 2)].concat(),
        ),
        paragraph("", &[text("b"), reference("", 3)].concat()),
    ]
    .concat();
    assert_eq!(
        printed_with(&body, "footnotes", notes),
        ["a", "(first)b[second]"]
    );
}

#[test]
fn a_hidden_field_shows_nothing_and_still_counts() {
    let header: String = [
        paragraph("", &[text("a"), hidden_field("PAGE")].concat()),
        paragraph(
            "",
            &format!(
                r#"{}<w:fldSimple w:instr=" PAGE ">{}</w:fldSimple>"#,
                text("b"),
                hidden("7")
            ),
        ),
        // Word shows the number when only the old result is hidden.
        paragraph(
            "",
            &(text("c")
                + &field([
                    "",
                    &run_of("", "<w:instrText> PAGE </w:instrText>"),
                    "",
                    &hidden("7"),
                    "",
                ])),
        ),
    ]
    .concat();
    let document: Document = parse(&package(
        r#"<w:p/><w:sectPr><w:headerReference w:type="default" r:id="header1"/></w:sectPr>"#,
        &[("header1", "header", "w:hdr", &header)],
    ));
    let Page::Flow(page) = &document.pages[0] else {
        panic!("a DOCX section is a flow page");
    };
    let header: Vec<String> = page
        .header
        .as_ref()
        .expect("the section has a header")
        .paragraphs
        .iter()
        .map(|paragraph| {
            paragraph
                .elements
                .iter()
                .map(|element| match element {
                    HFInline::Run(run) => run.text.clone(),
                    HFInline::PageNumber(_) => "#".to_string(),
                    other => panic!("the header holds text and numbers: {other:?}"),
                })
                .collect()
        })
        .collect();
    assert_eq!(header, ["a", "b", "c#"]);

    let sequence: String = run_of("", "<w:instrText> SEQ Figure </w:instrText>");
    let number: String = field(["", &sequence, "", "", ""]);
    let body: String = [
        paragraph("", &[text("Figure "), number.clone()].concat()),
        paragraph(
            "",
            &[text("Figure "), hidden_field("SEQ Figure \\* ARABIC")].concat(),
        ),
        paragraph(HIDDEN_MARK, &hidden_field("SEQ Figure")),
        paragraph("", &[text("Figure "), number].concat()),
    ]
    .concat();
    assert_eq!(printed(&body), ["Figure 1", "Figure ", "Figure 4"]);
}

/// Word sets the result of some fields anew when it prints, with the look of their code.
#[test]
fn an_old_result_does_not_hide_the_new_one() {
    let cases: [(&str, &str, &str); 7] = [
        ("", "PAGE", "(7)"),
        ("", " REF target \\h ", "(7)"),
        ("", "PAGE \\* MERGEFORMAT", "()"),
        ("", "AUTHOR", "()"),
        ("", r#"HYPERLINK "https://example.com/""#, "()"),
        ("", "SEQ Figure", "(1)"),
        (HIDDEN, "PAGE", "()"),
    ];
    for (properties, instruction, expected) in cases {
        let code: String = run_of(
            properties,
            &format!("<w:instrText>{instruction}</w:instrText>"),
        );
        let result: String = field([properties, &code, properties, &hidden("7"), ""]);
        assert_eq!(
            printed(&paragraph("", &[text("("), result, text(")")].concat())),
            [expected],
            "{instruction}"
        );
    }
}

/// A contents list whose entries and marks are all hidden leaves no line, and is not made
/// anew either.
#[test]
fn a_hidden_table_of_contents_leaves_nothing() {
    let body: String = [
        paragraph("", &text("a")),
        paragraph(
            HIDDEN_MARK,
            &[
                run_of(HIDDEN, r#"<w:fldChar w:fldCharType="begin"/>"#),
                run_of(HIDDEN, r#"<w:instrText> TOC \o "1-3" </w:instrText>"#),
                run_of(HIDDEN, r#"<w:fldChar w:fldCharType="separate"/>"#),
                hidden("Chapter 1"),
            ]
            .concat(),
        ),
        paragraph(HIDDEN_MARK, &hidden("Chapter 2")),
        paragraph(
            HIDDEN_MARK,
            &run_of(HIDDEN, r#"<w:fldChar w:fldCharType="end"/>"#),
        ),
        paragraph("", &text("b")),
    ]
    .concat();
    assert_eq!(printed(&body), ["a", "b"]);
}

/// The settings of a hidden paragraph do nothing either, such as a page break before it.
#[test]
fn a_hidden_paragraph_leaves_no_line() {
    let a: String = paragraph("", &text("a"));
    let b: String = paragraph("", &text("b"));
    let hidden_style: &str =
        r#"<w:style w:type="paragraph" w:styleId="Hidden"><w:rPr><w:vanish/></w:rPr></w:style>"#;
    let in_control: String = format!(
        "<w:sdt><w:sdtContent>{}{b}</w:sdtContent></w:sdt>",
        hidden_paragraph("")
    );
    let cases: [(String, &[&str]); 9] = [
        (hidden_paragraph("") + &b, &["a", "b"]),
        (hidden_paragraph("").repeat(3) + &b, &["a", "b"]),
        (hidden_paragraph("<w:pageBreakBefore/>") + &b, &["a", "b"]),
        (paragraph(HIDDEN_MARK, "") + &b, &["a", "b"]),
        (
            paragraph(r#"<w:pStyle w:val="Hidden"/>"#, &text("gone")) + &b,
            &["a", "b"],
        ),
        (hidden_paragraph("") + &table(&[&b]), &["a", "|b|"]),
        (table(&[&b]) + &hidden_paragraph(""), &["a", "|b|"]),
        (in_control, &["a", "b"]),
        (hidden_paragraph(""), &["a"]),
    ];
    for (rest, expected) in cases {
        assert_eq!(
            printed_with(&format!("{a}{rest}"), "styles", hidden_style),
            expected,
            "{rest}"
        );
    }
}

/// Word never hides the end of a cell, so its last paragraph keeps its line.
#[test]
fn the_last_paragraph_of_a_cell_keeps_its_line() {
    let shown: String = paragraph("", &text("a"));
    let gone: String = hidden_paragraph("");
    let inner: String = table(&[&gone]);
    let body: String = table(&[
        &gone,
        &format!("{gone}{shown}"),
        &format!("{shown}{gone}{gone}"),
        &format!("{gone}{inner}{gone}"),
    ]);
    assert_eq!(printed(&body), ["||", "|a|", "|a/|", "|||/|"]);
}

/// A paragraph that shows something, or whose mark is not hidden, keeps its line.
#[test]
fn a_paragraph_with_only_its_text_or_its_mark_hidden_keeps_its_line() {
    let a: String = paragraph("", &text("a"));
    let shown_mark: &str = r#"<w:rPr><w:vanish w:val="0"/></w:rPr>"#;
    for (properties, content, line) in [
        ("", hidden("gone"), ""),
        (shown_mark, hidden("gone"), ""),
        (shown_mark, String::new(), ""),
        (HIDDEN_MARK, text("text"), "text"),
        (HIDDEN_MARK, run_of("", "<w:tab/>") + &hidden("gone"), "\t"),
    ] {
        let body: String = format!("{a}{}{a}", paragraph(properties, &content));
        assert_eq!(printed(&body), ["a", line, "a"], "{properties}{content}");
    }
}

/// A level whose numbers stand in the line of the text, `1.`, with a second level `1.1`.
const NUMBERING: &str = r#"<w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/><w:pPr><w:ind w:left="0" w:firstLine="0"/></w:pPr><w:rPr>PROPERTIES</w:rPr></w:lvl><w:lvl w:ilvl="1"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1.%2"/><w:pPr><w:ind w:left="0" w:firstLine="0"/></w:pPr></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>"#;

fn numbered(level: u32) -> String {
    format!(r#"<w:numPr><w:ilvl w:val="{level}"/><w:numId w:val="1"/></w:numPr>"#)
}

#[test]
fn a_hidden_list_paragraph_counts() {
    let item: String = paragraph(&numbered(0), &text("item"));
    let gone: String = hidden_paragraph(&numbered(0));
    let numbering: String = NUMBERING.replace("PROPERTIES", "");
    let body: String = format!("{item}{gone}{item}{}", table(&[&format!("{gone}{item}")]));
    assert_eq!(
        printed_with(&body, "numbering", &numbering),
        ["1.\titem", "3.\titem", "|5.\titem|"]
    );
}

/// The items around a hidden paragraph share a list block, which numbers them one after the
/// other unless it is told where to go on. It has no item for a hidden parent.
#[test]
fn a_list_block_goes_on_after_a_hidden_paragraph() {
    let numbering: String = NUMBERING.replace("PROPERTIES", "").replace(
        r#"w:left="0" w:firstLine="0""#,
        r#"w:left="720" w:hanging="360""#,
    );
    let item = |level: u32, name: &str| paragraph(&numbered(level), &text(name));
    let gone = |level: u32| hidden_paragraph(&numbered(level));
    let body: String = [
        item(0, "a"),
        gone(0),
        item(0, "c"),
        item(1, "ca"),
        gone(1),
        item(1, "cc"),
        gone(0),
        item(1, "da"),
        item(0, "e"),
        item(1, "ea"),
    ]
    .concat();
    let document: Document = parse(&package(
        &body,
        &[("numbering", "numbering", "w:numbering", &numbering)],
    ));
    let Page::Flow(page) = &document.pages[0] else {
        panic!("a DOCX section is a flow page");
    };
    let items: Vec<String> = page
        .content
        .iter()
        .flat_map(|block| match block {
            Block::List(list) => list
                .items
                .iter()
                .map(|item| {
                    let start: String = item.start_at.map_or("-".to_string(), |at| at.to_string());
                    format!("{start} {}", line(&item.content[0].runs))
                })
                .collect(),
            block => lines(std::slice::from_ref(block)),
        })
        .collect();
    assert_eq!(
        items,
        ["1 a", "3 c", "1 ca", "3 cc", "4.1\tda", "5 e", "1 ea"]
    );
}

/// A level with a hidden label counts, and a level below shows its number. The text is
/// where it is with an empty label: at the start of the line under an indent of nothing.
#[test]
fn a_hidden_list_label_leaves_the_text_of_its_item() {
    let body: String = [
        paragraph(&numbered(0), &text("one")),
        paragraph(&numbered(1), &text("below")),
        paragraph(&numbered(0), &text("two")),
    ]
    .concat();
    let labels = |properties: &str| {
        printed_with(
            &body,
            "numbering",
            &NUMBERING.replace("PROPERTIES", properties),
        )
    };
    assert_eq!(labels(HIDDEN), ["one", "1.1\tbelow", "two"]);
    assert_eq!(
        labels(r#"<w:vanish w:val="0"/>"#),
        ["1.\tone", "1.1\tbelow", "2.\ttwo"]
    );
}

/// Items of two definitions that follow each other share a list, but not a hidden label.
#[test]
fn a_hidden_list_label_does_not_hide_those_of_its_neighbours() {
    let definition = |id: u32, format: &str, label: &str, properties: &str| {
        format!(
            r#"<w:abstractNum w:abstractNumId="{id}"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="{format}"/><w:lvlText w:val="{label}"/><w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr><w:rPr>{properties}</w:rPr></w:lvl></w:abstractNum><w:num w:numId="{id}"><w:abstractNumId w:val="{id}"/></w:num>"#
        )
    };
    let numbering: String = [
        definition(1, "decimal", "%1.", ""),
        definition(2, "decimal", "%1.", HIDDEN),
        definition(3, "bullet", "-", HIDDEN),
    ]
    .concat();
    let body: String = [1, 2, 1, 3, 1]
        .map(|id| {
            paragraph(
                &format!(r#"<w:numPr><w:ilvl w:val="0"/><w:numId w:val="{id}"/></w:numPr>"#),
                &text("item"),
            )
        })
        .concat();
    let document: Document = parse(&package(
        &body,
        &[("numbering", "numbering", "w:numbering", &numbering)],
    ));
    let Page::Flow(page) = &document.pages[0] else {
        panic!("a DOCX section is a flow page");
    };
    let labels: Vec<(Option<u32>, String)> = page
        .content
        .iter()
        .map(|block| {
            let Block::List(list) = block else {
                panic!("each item has a list of its own: {block:?}");
            };
            assert_eq!(list.items.len(), 1);
            let style = &list.level_styles[&0];
            assert_eq!(style.marker_text, None);
            let pattern = style.numbering_pattern.as_ref().expect("a numbered level");
            (
                list.items[0].start_at,
                format!("{}{}", "#".repeat(pattern.pieces.len()), pattern.suffix),
            )
        })
        .collect();
    let label = |number: u32, label: &str| (Some(number), label.to_string());
    assert_eq!(
        labels,
        [
            label(1, "#."),
            label(1, ""),
            label(2, "#."),
            label(1, ""),
            label(3, "#.")
        ]
    );
}

#[test]
fn a_hidden_section_mark_ends_its_section_without_a_line() {
    let section: &str = r#"<w:sectPr><w:pgSz w:w="10000" w:h="10000"/></w:sectPr>"#;
    let body: String = [
        paragraph("", &text("a")),
        hidden_paragraph(section),
        paragraph("", &text("b")),
    ]
    .concat();
    let document: Document = parse(&package(&body, &[]));
    assert_eq!(document.pages.len(), 2);
    assert_eq!(body_lines(&document), ["a", "b"]);
}

/// Neither the marks nor a hidden paragraph depend on the prefix of the elements.
#[test]
fn the_prefix_of_the_elements_does_not_matter() {
    let hidden_text = super::HiddenText::new("");
    let part = |body: &str| format!("\u{FEFF}<document xmlns=\"w\"><body>{body}</body></document>");
    let shown: &str = "<p><r><t>a</t></r></p>";
    let gone: &str = "<p><pPr><rPr><vanish/></rPr></pPr><r><rPr><vanish/></rPr><t>b</t></r></p>";
    assert_eq!(
        hidden_text
            .remove_from(&part(&format!("{shown}{gone}{shown}")), true)
            .as_deref(),
        Some(part(&shown.repeat(2)).as_str())
    );
    assert_eq!(hidden_text.remove_from(&part(shown), true), None);
}

/// A `<w:p/>` that its style hides and numbers has no properties to keep its mark in.
#[test]
fn a_hidden_paragraph_without_content_counts() {
    let styles: &str = r#"<styles xmlns="w"><style type="paragraph" default="1" styleId="a"><pPr><numPr/></pPr><rPr><vanish/></rPr></style></styles>"#;
    let hidden_text = super::HiddenText::new(styles);
    let part = |body: &str| format!(r#"<document xmlns="w"><body>{body}</body></document>"#);
    assert_eq!(
        hidden_text
            .remove_from(&part(r#"<p id="1"/>"#), true)
            .as_deref(),
        Some(part(r#"<p id="1"><pPr><rPr><vanish/></rPr></pPr></p>"#).as_str())
    );
    assert_eq!(
        hidden_text
            .remove_from(&part(r#"<p id="1"/>"#), false)
            .as_deref(),
        Some(part("").as_str())
    );
}

#[cfg(not(target_arch = "wasm32"))]
#[test]
fn the_fixture_shows_none_of_its_hidden_words() {
    let document: Document = parse(include_bytes!(
        "../../../../tests/fixtures/docx/issue-2358-hidden-text.docx"
    ));
    let source = crate::render::typst_gen::generate_typst(&document).unwrap();
    let page: String = crate::render::pdf::compiled_text_runs(&source.source, 0)
        .unwrap()
        .iter()
        .flat_map(|run| run.text.chars().filter(|ch| !ch.is_whitespace()))
        .collect();
    for gone in ["HIDDEN", "BIG", "hiddenfirst", "hiddenlast"] {
        assert!(!page.contains(gone), "{gone:?} in {page}");
    }
    for shown in [
        "Headertext",
        "shownbyaderivedstyle",
        "shownshown",
        "thirditem",
        "anitemofalevelwithahiddenlabel",
        "thenoteofthehiddenreference",
        "boxtext",
        "Footertext",
    ] {
        assert!(page.contains(shown), "no {shown:?} in {page}");
    }
}

/// What the page shows, not only what the parser hands on.
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn a_hidden_note_mark_is_not_on_the_page() {
    let notes: &str = r#"<w:footnote w:id="2"><w:p><w:r><w:footnoteRef/><w:t>first</w:t></w:r></w:p></w:footnote><w:footnote w:id="3"><w:p><w:r><w:footnoteRef/><w:t>second</w:t></w:r></w:p></w:footnote>"#;
    let body: String = paragraph(
        "",
        &[
            text("a"),
            run_of(HIDDEN, r#"<w:footnoteReference w:id="2"/>"#),
            text("b"),
            run_of("", r#"<w:footnoteReference w:id="3"/>"#),
        ]
        .concat(),
    );
    let document: Document = parse(&package(
        &body,
        &[("footnotes", "footnotes", "w:footnotes", notes)],
    ));
    let source = crate::render::typst_gen::generate_typst(&document).unwrap();
    let page: String = crate::render::pdf::compiled_text_runs(&source.source, 0)
        .unwrap()
        .into_iter()
        .map(|run| run.text)
        .collect();
    assert_eq!(page, "ab21first2second");
}
