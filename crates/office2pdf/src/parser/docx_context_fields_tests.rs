use super::*;

#[test]
fn each_identifier_counts_independently_from_one() {
    let fields = FieldContext::default();
    assert_eq!(fields.next_in_sequence("Table"), 1);
    assert_eq!(fields.next_in_sequence("Figure"), 1);
    assert_eq!(fields.next_in_sequence("Table"), 2);
    assert_eq!(fields.next_in_sequence("Table"), 3);
    assert_eq!(fields.next_in_sequence("Figure"), 2);
}

#[test]
fn reads_the_identifier_out_of_the_instruction() {
    assert_eq!(seq_identifier("SEQ Table"), Some("Table"));
    assert_eq!(seq_identifier("  SEQ Figure  "), Some("Figure"));
    assert_eq!(seq_identifier("SEQ Table \\* ARABIC"), Some("Table"));
}

#[test]
fn ignores_an_instruction_that_is_not_a_sequence() {
    assert_eq!(seq_identifier("PAGE"), None);
    assert_eq!(seq_identifier("TOC \\o \"1-3\""), None);
    assert_eq!(seq_identifier("SEQUENCE Table"), None);
    // A `SEQ` with no identifier counts nothing.
    assert_eq!(seq_identifier("SEQ"), None);
    assert_eq!(seq_identifier("SEQ \\* ARABIC"), None);
}

#[test]
fn reads_the_outline_depth_a_toc_collects() {
    assert_eq!(toc_heading_depth(r#"TOC \h \o "1-3""#), Some(3));
    assert_eq!(toc_heading_depth(r#"TOC \o "1-9""#), Some(9));
    assert_eq!(toc_heading_depth(r#"TOC \o "2-2""#), Some(2));
    // `\o` with no range, and a bare `TOC`, both take the whole outline.
    assert_eq!(toc_heading_depth(r"TOC \o"), Some(9));
    assert_eq!(toc_heading_depth("TOC"), Some(9));
}

#[test]
fn a_caption_list_is_not_a_heading_outline() {
    assert_eq!(toc_heading_depth(r#"TOC \a "Figure" \h"#), None);
    assert_eq!(toc_heading_depth(r#"TOC \a "Table" \h"#), None);
}

#[test]
fn ignores_an_instruction_that_is_not_a_contents_field() {
    assert_eq!(toc_heading_depth("PAGE"), None);
    assert_eq!(toc_heading_depth("SEQ Table"), None);
    assert_eq!(toc_heading_depth("TOCX"), None);
}

#[test]
fn reads_the_sequence_a_caption_list_collects() {
    assert_eq!(
        toc_caption_identifier(r#"TOC \a "Figure" \h"#).as_deref(),
        Some("Figure")
    );
    assert_eq!(
        toc_caption_identifier(r#"TOC \a "Table" \h"#).as_deref(),
        Some("Table")
    );
    // The quotes are conventional, not required.
    assert_eq!(
        toc_caption_identifier(r"TOC \a Figure").as_deref(),
        Some("Figure")
    );
}

#[test]
fn a_heading_outline_is_not_a_caption_list() {
    assert_eq!(toc_caption_identifier(r#"TOC \h \o "1-3""#), None);
    assert_eq!(toc_caption_identifier("TOC"), None);
    assert_eq!(toc_caption_identifier("SEQ Table"), None);
    // `\a` with no identifier lists nothing.
    assert_eq!(toc_caption_identifier(r"TOC \a"), None);
}

/// The result of a `TOC` field can begin in the paragraph of its instruction or in the
/// next one, and its entries are links with fields of their own.
#[test]
fn the_entries_of_a_contents_field_are_found_wherever_they_are_stored() {
    const BEGIN: &str = r#"<w:r><w:fldChar w:fldCharType="begin"/></w:r>"#;
    const SEPARATE: &str = r#"<w:r><w:fldChar w:fldCharType="separate"/></w:r>"#;
    const END: &str = r#"<w:r><w:fldChar w:fldCharType="end"/></w:r>"#;
    let instruction =
        |code: &str| format!("<w:r><w:instrText> {code} </w:instrText></w:r>{SEPARATE}");
    let page = format!(
        "{BEGIN}{}<w:r><w:t>4</w:t></w:r>{END}",
        instruction("PAGEREF _Toc1 \\h")
    );
    let entry = format!("<w:hyperlink><w:r><w:t>Tides</w:t></w:r>{page}</w:hyperlink>");
    let headings = instruction("TOC \\o &quot;1-3&quot; \\h");
    // Word can split an instruction into several runs.
    let figures = instruction("TOC \\a &quot;Figure&quot;")
        .replace("TOC", "T</w:instrText></w:r><w:r><w:instrText>OC");
    let xml = format!(
        "<w:document><w:body>\
         <w:p>{page}</w:p>\
         <w:p>{BEGIN}{headings}{entry}</w:p><w:p>{END}</w:p>\
         <w:p>{BEGIN}{headings}</w:p><w:p>{END}</w:p>\
         <w:p>{BEGIN}{figures}</w:p><w:p>{entry}</w:p><w:p>{END}</w:p>\
         <w:p>{BEGIN}{figures}{END}</w:p><w:p>{entry}</w:p>\
         </w:body></w:document>"
    );
    let fields = FieldContext::for_body(Some(&xml));
    let stored: Vec<bool> = (0..5).map(|_| fields.next_contents_are_stored()).collect();
    assert_eq!(stored, [true, false, true, false, false]);
}
