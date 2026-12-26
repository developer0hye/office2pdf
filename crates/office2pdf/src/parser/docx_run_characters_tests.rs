use super::*;

const NAMESPACE: &str = r#"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main""#;

fn rewritten(body: &str) -> Option<String> {
    let start: String = format!("<w:document {NAMESPACE}><w:body>");
    let end: &str = "</w:body></w:document>";
    let xml: String = as_text(&format!("{start}{body}{end}"))?;
    Some(
        xml.strip_prefix(&start)
            .and_then(|xml| xml.strip_suffix(end))
            .expect("the rest of the part stays as it is")
            .to_string(),
    )
}

#[test]
fn a_no_break_hyphen_becomes_text_of_its_run() {
    for hyphen in ["<w:noBreakHyphen/>", "<w:noBreakHyphen></w:noBreakHyphen>"] {
        assert_eq!(
            rewritten(&format!(
                "<w:p><w:r><w:rPr><w:b/></w:rPr><w:t>non</w:t>{hyphen}<w:t>return</w:t></w:r></w:p>"
            ))
            .as_deref(),
            Some(
                "<w:p><w:r><w:rPr><w:b/></w:rPr><w:t>non</w:t><w:t>-\u{2060}</w:t>\
                 <w:t>return</w:t></w:r></w:p>"
            )
        );
    }
}

#[test]
fn a_soft_hyphen_becomes_that_of_unicode() {
    assert_eq!(
        rewritten("<w:r><w:t>manu</w:t><w:softHyphen/><w:t>facture</w:t></w:r>").as_deref(),
        Some("<w:r><w:t>manu</w:t><w:t>\u{AD}</w:t><w:t>facture</w:t></w:r>")
    );
}

#[test]
fn a_soft_hyphen_without_text_after_it_on_its_line_stays_out_of_the_text() {
    for after in [
        "</w:r></w:p>",
        "<w:softHyphen/></w:r><w:r><w:rPr><w:b/></w:rPr></w:r></w:p><w:p><w:r><w:t>b</w:t></w:r></w:p>",
        "<w:br/><w:t>b</w:t></w:r></w:p>",
        "</w:r><w:r><w:tab/><w:t>b</w:t></w:r></w:p>",
    ] {
        let body: String = format!("<w:p><w:r><w:t>a</w:t><w:softHyphen/>{after}");
        assert_eq!(rewritten(&body), None, "{after}");
    }
    assert!(
        rewritten("<w:p><w:r><w:t>a</w:t><w:softHyphen/></w:r><w:r><w:t>b</w:t></w:r></w:p>")
            .is_some()
    );
}

#[test]
fn the_special_hyphens_of_unicode_are_written_like_a_no_break_hyphen() {
    assert_eq!(
        rewritten("<w:r><w:t>non\u{2011}return, </w:t></w:r><w:r><w:t>19\u{AD}45</w:t></w:r>")
            .as_deref(),
        Some("<w:r><w:t>non-\u{2060}return, </w:t></w:r><w:r><w:t>19-\u{2060}45</w:t></w:r>")
    );
}

#[test]
fn a_symbol_becomes_a_run_in_its_font_with_the_properties_of_its_run() {
    assert_eq!(
        rewritten(
            r#"<w:r w:rsidR="1"><w:rPr><w:rStyle w:val="A"/><w:rFonts w:ascii="Arial"/><w:b/></w:rPr><w:t>a</w:t><w:sym w:font="Wingdings" w:char="F0A8"/><w:t>b</w:t></w:r>"#
        )
        .as_deref(),
        Some(concat!(
            r#"<w:r w:rsidR="1"><w:rPr><w:rStyle w:val="A"/><w:rFonts w:ascii="Arial"/><w:b/></w:rPr><w:t>a</w:t></w:r>"#,
            r#"<w:r w:rsidR="1"><w:rPr><w:rFonts w:ascii="Wingdings" w:hAnsi="Wingdings" w:eastAsia="Wingdings" w:cs="Wingdings"/><w:rStyle w:val="A"/><w:b/></w:rPr>"#,
            "<w:t xml:space=\"preserve\">\u{F0A8}</w:t></w:r>",
            r#"<w:r w:rsidR="1"><w:rPr><w:rStyle w:val="A"/><w:rFonts w:ascii="Arial"/><w:b/></w:rPr><w:t>b</w:t></w:r>"#,
        ))
    );
}

#[test]
fn a_symbol_needs_no_run_properties() {
    for properties in ["", "<w:rPr/>", "<w:rPr></w:rPr>"] {
        let xml: String = rewritten(&format!(
            r#"<w:r>{properties}<w:sym w:font="A &amp; B" w:char="0026"/></w:r>"#
        ))
        .expect("the symbol is rewritten");
        assert!(
            xml.contains(r#"<w:rPr><w:rFonts w:ascii="A &amp; B" "#),
            "{xml}"
        );
        assert!(xml.contains(">&amp;</w:t>"), "{xml}");
    }
}

#[test]
fn a_part_may_bind_wordprocessingml_to_any_prefix() {
    let root: &str = "xmlns=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" \
                      xmlns:x=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"";
    let xml: String = as_text(&format!(
        "\u{FEFF}<ftr {root}><p><r><noBreakHyphen/><sym x:char=\"F061\" x:font=\"Symbol\"/></r></p></ftr>"
    ))
    .expect("the characters are rewritten");
    assert!(xml.starts_with("\u{FEFF}<ftr "), "{xml}");
    assert!(xml.contains("<r><t>-\u{2060}</t></r><r>"), "{xml}");
    assert!(xml.contains("<rFonts x:ascii=\"Symbol\""), "{xml}");
    assert!(xml.contains(">\u{F061}</t></r><r></r></p>"), "{xml}");
}

#[test]
fn a_character_that_is_not_shown_stays_out() {
    for body in [
        // The instruction of a field is not text.
        r#"<w:r><w:fldChar w:fldCharType="begin"/><w:noBreakHyphen/></w:r><w:r><w:sym w:font="Symbol" w:char="F061"/></w:r>"#,
        // An equation has its own runs.
        "<m:oMath><m:r><w:noBreakHyphen/></m:r></m:oMath>",
        // docx-rs reports a broken part.
        "<w:r><w:noBreakHyphen/></w:p>",
        r#"<w:r><w:sym w:font="Symbol"/><w:sym w:char="F061"/><w:sym w:font="Symbol" w:char="x"/></w:r>"#,
        "<w:p><w:r><w:t>a symbol</w:t></w:r></w:p>",
        "<w:r><w:fldChar w:fldCharType=\"begin\"/><w:instrText>REF a\u{2011}b</w:instrText></w:r>",
    ] {
        assert_eq!(rewritten(body), None, "{body}");
    }
    // Its result is.
    let shown: String = rewritten(
        r#"<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:noBreakHyphen/><w:fldChar w:fldCharType="separate"/><w:noBreakHyphen/><w:fldChar w:fldCharType="end"/></w:r>"#,
    )
    .expect("the result is rewritten");
    assert_eq!(shown.matches("noBreakHyphen").count(), 1);
    assert_eq!(shown.matches("-\u{2060}").count(), 1);
}

#[test]
fn a_run_inside_another_keeps_its_own_properties() {
    let xml: String = rewritten(
        r#"<w:r><w:rPr><w:b/></w:rPr><w:drawing><w:p><w:r><w:rPr><w:i/></w:rPr><w:sym w:font="Symbol" w:char="F061"/></w:r></w:p></w:drawing><w:sym w:font="Symbol" w:char="F062"/></w:r>"#,
    )
    .expect("the symbols are rewritten");
    assert!(
        xml.contains("/><w:i/></w:rPr><w:t xml:space=\"preserve\">\u{F061}"),
        "{xml}"
    );
    assert!(
        xml.contains("/><w:b/></w:rPr><w:t xml:space=\"preserve\">\u{F062}"),
        "{xml}"
    );
}
