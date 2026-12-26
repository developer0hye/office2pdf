use super::*;
use crate::parser::docx_run_characters;

/// Paragraphs of `w:t` text, as docx-rs reads them.
fn shown(xml: &str) -> Vec<String> {
    let mut reader = Reader::from_str(xml);
    let mut paragraphs: Vec<String> = Vec::new();
    let mut in_text = false;
    loop {
        match reader.read_event().expect("well-formed") {
            Event::Start(element) if element.name().as_ref() == b"w:p" => {
                paragraphs.push(String::new());
            }
            Event::Start(element) => in_text = element.name().as_ref() == b"w:t",
            Event::End(_) => in_text = false,
            Event::Text(text) if in_text => paragraphs
                .last_mut()
                .expect("a paragraph")
                .push_str(std::str::from_utf8(&text).expect("UTF-8")),
            Event::Eof => return paragraphs,
            _ => {}
        }
    }
}

fn document(body: &str) -> String {
    format!(r#"<w:document xmlns:w="w" xmlns:mc="mc"><w:body>{body}</w:body></w:document>"#)
}

/// The field as Word writes it, with each part in a run of its own.
fn field(instruction: &str, stored: &str) -> String {
    let stored: String = match stored {
        "" => String::new(),
        stored => format!("<w:r><w:rPr><w:b/></w:rPr><w:t>{stored}</w:t></w:r>"),
    };
    format!(
        r#"<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> {instruction} </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>{stored}<w:r><w:fldChar w:fldCharType="end"/></w:r>"#
    )
}

fn paragraph(content: &str) -> String {
    format!("<w:p>{content}</w:p>")
}

fn styled(style: &str, content: &str) -> String {
    format!(r#"<w:p><w:pPr><w:pStyle w:val="{style}"/></w:pPr>{content}</w:p>"#)
}

fn levels() -> HeadingLevels {
    heading_levels(
        r#"<w:styles xmlns:w="w"><w:style w:styleId="Normal"><w:name w:val="Normal"/></w:style><w:style w:styleId="Heading1"><w:name w:val="heading 1"/></w:style><w:style w:styleId="Kop2"><w:name w:val="Heading 2"/></w:style><w:style w:styleId="Chapter"><w:name w:val="heading of a chapter"/><w:basedOn w:val="Heading1"/></w:style><w:style w:styleId="H10"><w:name w:val="heading 10"/></w:style></w:styles>"#,
    )
}

fn renewed(body: &str) -> String {
    let xml: String = document(body);
    with_current_numbers(&xml, &levels()).unwrap_or(xml)
}

/// Each instruction is one field in a paragraph of its own. The expected numbers follow
/// the rules of the module doc, which were measured in Word for Mac 16.118.1.
fn assert_numbers(fields: &[(&str, &str)]) {
    let body: String = fields
        .iter()
        .map(|(instruction, _)| paragraph(&field(instruction, "stored")))
        .collect();
    let expected: Vec<&str> = fields.iter().map(|(_, number)| *number).collect();
    assert_eq!(shown(&renewed(&body)), expected);
}

#[test]
fn heading_styles_are_the_built_in_ones() {
    let expected: HeadingLevels = [("Heading1".to_string(), 1), ("Kop2".to_string(), 2)].into();
    assert_eq!(levels(), expected);
}

#[test]
fn every_form_of_a_field_shows_one_number() {
    let begin = r#"<w:fldChar w:fldCharType="begin"/>"#;
    let separate = r#"<w:fldChar w:fldCharType="separate"/>"#;
    let end = r#"<w:fldChar w:fldCharType="end"/>"#;
    let code = "<w:instrText>SEQ Table</w:instrText>";
    let forms: [(&str, String); 10] = [
        ("stored in a run of its own", field("SEQ Table", "9")),
        ("nothing stored", field("SEQ Table", "")),
        (
            "no result",
            format!("<w:r>{begin}</w:r><w:r>{code}</w:r><w:r>{end}</w:r>"),
        ),
        (
            "one run",
            format!("<w:r>{begin}{code}{separate}<w:t>9</w:t>{end}</w:r>"),
        ),
        (
            "one run with nothing stored",
            format!("<w:r>{begin}{code}{separate}{end}</w:r>"),
        ),
        (
            "two result runs",
            field("SEQ Table", "9</w:t></w:r><w:r><w:t>9"),
        ),
        (
            "a split instruction",
            field(
                "SE</w:instrText></w:r><w:r><w:instrText>Q Ta</w:instrText></w:r><w:r><w:instrText>ble",
                "9",
            ),
        ),
        (
            "a simple field",
            r#"<w:fldSimple w:instr=" SEQ Table "><w:r><w:t>9</w:t></w:r></w:fldSimple>"#.into(),
        ),
        (
            "a simple field with nothing stored",
            r#"<w:fldSimple w:instr=" SEQ Table "></w:fldSimple>"#.into(),
        ),
        (
            "an empty simple field",
            r#"<w:fldSimple w:instr=" SEQ Table "/>"#.into(),
        ),
    ];
    let label = |text: &str| format!("<w:r><w:t>{text}</w:t></w:r>");
    for (name, form) in &forms {
        let caption = paragraph(&(label("Table ") + form + &label(" Costs")));
        let xml: String = renewed(&(caption.clone() + &caption));
        assert_eq!(
            shown(&xml),
            ["Table 1 Costs", "Table 2 Costs"],
            "{name}: {xml}"
        );
    }
    // The number keeps the formatting of the stored one.
    assert!(
        renewed(&paragraph(&field("SEQ Table", "9")))
            .contains("<w:r><w:rPr><w:b/></w:rPr><w:t>1</w:t></w:r>")
    );
}

#[test]
fn switches_count_as_in_word() {
    assert_numbers(&[
        (r"SEQ N \r 27", "27"),
        (r"SEQ N \* ARABIC", "28"),
        (r"SEQ N \* roman", "xxix"),
        (r"SEQ N \* ROMAN", "XXX"),
        (r"SEQ N \* alphabetic", "ee"),
        (r"SEQ N \* ALPHABETIC", "FF"),
        (r"SEQ N \* MERGEFORMAT", "33"),
        (r"SEQ N \* roman \* MERGEFORMAT", "xxxiv"),
        (r#"SEQ "N" \* ARABIC"#, "35"),
        ("SEQ &quot;N&quot;", "36"),
        ("SEQ n", "37"),
        ("seq N", "38"),
        (r"SEQ N \n", "39"),
        (r"SEQ N \h", ""),
        (r"SEQ N \h \* ARABIC", "41"),
        (r"SEQ N \h \* MERGEFORMAT", ""),
        (r"SEQ N \c", "42"),
        (r"SEQ N \c \r 7", "42"),
        (r"SEQ N \r0", "0"),
        ("SEQ N", "1"),
        (r"SEQ N \r3\* Roman", "III"),
        (r"SEQ N \* Alphabetic", "D"),
        (r"SEQ N \r X", "0"),
        (r"SEQ N \* Lower", "1"),
        (r"SEQ N \r -2", "2"),
        ("SEQ Other", "1"),
        (r"SEQ New \c", "0"),
    ]);
}

#[test]
fn a_number_that_is_not_understood_stays_as_stored() {
    assert_numbers(&[
        ("SEQ N", "1"),
        // Word counts these. It writes "2nd", "three" and "4.0".
        (r"SEQ N \* Ordinal", "stored"),
        (r"SEQ N \* CardText", "stored"),
        (r##"SEQ N \# "0.0""##, "stored"),
        ("SEQ N", "5"),
        // It prints an error for these and does not count them.
        ("SEQ N bookmark", "stored"),
        (r"SEQ N \q", "stored"),
        ("SEQ", "stored"),
        ("SEQUENCE N", "stored"),
        ("PAGE", "stored"),
        ("SEQ N", "6"),
    ]);
    // A document that stores nothing shows at least the number.
    let body: String = paragraph(&field(r"SEQ N \r 3 \* Ordinal", ""));
    assert_eq!(shown(&renewed(&body)), ["3"]);
}

#[test]
fn numbers_start_again_after_a_heading() {
    let number = |instruction: &str| paragraph(&field(instruction, "stored"));
    let text_box = |content: &str| {
        paragraph(&format!(
            "<w:r><w:pict><w:txbxContent>{content}</w:txbxContent></w:pict></w:r>"
        ))
    };
    let body = [
        number(r"SEQ C \s 1"),
        styled("Heading1", ""),
        number(r"SEQ C \s 1"),
        number(r"SEQ C \s 1"),
        styled("Kop2", ""),
        number(r"SEQ C \s 1"),
        number(r"SEQ D \s 2"),
        styled("Kop2", ""),
        number(r"SEQ D \s 2"),
        styled("Heading1", ""),
        number(r"SEQ C \s 1 \c"),
        number(r"SEQ C \s 1"),
        number(r"SEQ D \s 2"),
        styled("Chapter", ""),
        number(r"SEQ C \s 1"),
        // A heading before a tracked change is none now.
        r#"<w:p><w:pPr><w:pPrChange><w:pPr><w:pStyle w:val="Heading1"/></w:pPr></w:pPrChange></w:pPr></w:p>"#
            .to_string(),
        text_box(&styled("Heading1", "")),
        number(r"SEQ C \s 1"),
        styled("Heading1", &field(r"SEQ C \s 1", "stored")),
        number(r"SEQ C \s 1"),
        styled("Heading1", ""),
        number("SEQ C"),
        number(r"SEQ C \s 1"),
        styled("Heading1", ""),
        number(r"SEQ C \r 5 \s 1"),
        number(r"SEQ C \s 1"),
        number(r"SEQ C \s"),
        number(r"SEQ C \s 0"),
    ]
    .concat();
    let numbers: Vec<String> = shown(&renewed(&body))
        .into_iter()
        .filter(|text| !text.is_empty())
        .collect();
    assert_eq!(
        numbers,
        [
            "1", "1", "2", "3", "1", "1", "0", "1", "1", "2", "3", "1", "2", "3", "4", "5", "6",
            "7", "8"
        ]
    );
}

#[test]
fn numbers_follow_the_order_of_the_document() {
    let number = || field("SEQ N", "9");
    let text_box = |content: String| format!("<w:txbxContent>{content}</w:txbxContent>");
    let boxed: String = text_box(paragraph(&number()));
    let body = [
        paragraph(&format!(
            "{}<w:r><mc:AlternateContent><mc:Choice>{boxed}</mc:Choice><mc:Fallback>{boxed}</mc:Fallback></mc:AlternateContent></w:r>",
            number()
        )),
        format!(
            "<w:tbl><w:tr><w:tc>{0}</w:tc><w:tc>{0}</w:tc></w:tr></w:tbl>",
            paragraph(&number())
        ),
        paragraph(&format!("<w:hyperlink>{}</w:hyperlink>", number())),
        paragraph(&format!(r#"<w:ins w:id="1">{}</w:ins>"#, number())),
        paragraph(&format!(
            r#"<w:del w:id="2">{}</w:del>"#,
            field("SEQ N", "").replace("instrText", "delInstrText")
        )),
        paragraph(&format!(r#"<w:moveFrom w:id="3">{}</w:moveFrom>"#, number())),
        // A removed paragraph mark removes no text.
        styled("Normal", "").replace(
            "</w:pPr>",
            r#"<w:rPr><w:del w:id="4"/></w:rPr></w:pPr>"#,
        ),
        paragraph(&number()),
        paragraph(&field("SEQ N", "55").replacen("begin\"", "begin\" w:fldLock=\"true\"", 1)),
        paragraph(&number()),
    ]
    .concat();
    assert_eq!(
        shown(&renewed(&body)),
        [
            "1", "2", "2", "3", "4", "5", "6", "", "9", "", "7", "55", "9"
        ]
    );
}

#[test]
fn a_field_in_the_instruction_of_another_one_is_not_shown() {
    let inner: String = field("SEQ N", "");
    let outer: String = format!(
        r#"<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText>IF </w:instrText></w:r>{inner}<w:r><w:instrText> = 1 "one" "more"</w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>one</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>"#
    );
    let body: String = paragraph(&outer) + &paragraph(&field("SEQ N", ""));
    assert_eq!(shown(&renewed(&body)), ["one", "2"]);
}

#[test]
fn a_part_without_new_numbers_is_not_rewritten() {
    for body in [
        paragraph("<w:r><w:t>text</w:t></w:r>"),
        paragraph(&field("PAGE", "1")),
        // A stored number of another element is no number of this field.
        paragraph(&(field("SEQ N bookmark", "4") + "<w:r><w:t>5</w:t></w:r>")),
    ] {
        assert_eq!(with_current_numbers(&document(&body), &levels()), None);
    }
    assert_eq!(with_current_numbers("<w:document><w:p>", &levels()), None);
}

/// The part of a strict document can use another prefix, or none, and start with a byte
/// order mark.
#[test]
fn prefixes_and_a_byte_order_mark_change_nothing() {
    let body = document(&paragraph(&field("SEQ N", "9")));
    for prefix in ["", "x:"] {
        let xml: String = format!("\u{FEFF}{}", body.replace("w:", prefix));
        let expected: String = xml.replace(">9<", ">1<");
        assert_eq!(with_current_numbers(&xml, &levels()), Some(expected));
    }
}

#[test]
fn the_other_rewrites_leave_the_numbers_alone() {
    let body: String = document(&paragraph(
        &(field("SEQ N", "9") + "<w:r><w:noBreakHyphen/></w:r>"),
    ));
    let with_characters: String = docx_run_characters::as_text(&body).expect("a hyphen");
    let xml: String = with_current_numbers(&with_characters, &levels()).expect("a number");
    assert!(shown(&xml)[0].starts_with('1'), "{xml}");
}

/// The numbers of the page that Word for Mac 16.118.1 exports from the fixture. Each of
/// its fields but two also stores a number.
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn the_fixture_shows_each_number_once() {
    let data = include_bytes!("../../../../tests/fixtures/docx/issue-3002-caption-numbers.docx");
    let (document, _) = crate::parser::Parser::parse(
        &crate::parser::docx::DocxParser,
        data,
        &crate::config::ConvertOptions::default(),
    )
    .expect("a document");
    let source = crate::render::typst_gen::generate_typst(&document).expect("a source");
    let page: String = crate::render::pdf::compiled_text_runs(&source.source, 0)
        .expect("a page")
        .iter()
        .flat_map(|run| run.text.chars().filter(|ch| !ch.is_whitespace()))
        .collect();
    for caption in [
        "Table1Ships",
        "Table2Stored",
        "Table3One",
        "Table4A",
        "Figure1Counted",
        "Figure2In",
        "Figure3After",
        "Plan2-1The",
        "Plan2-2The",
        "Plan3-1The",
        "AnnexIIn",
        "AnnexiiIn",
        "AnnexCAs",
        "Note20Starts",
        "Note21Goes",
        "Note21Repeats",
        "Notewithout",
        "Note23After",
        "Note77Locked",
        "Note25After",
    ] {
        assert!(page.contains(caption), "no {caption:?} in {page}");
    }
}
