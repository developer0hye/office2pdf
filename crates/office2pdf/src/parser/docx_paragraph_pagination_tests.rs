//! Page boundaries reported for Word for Mac 16.118 in #3146.

use super::*;

const STYLES: &str = r#"<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
    <w:style w:type="paragraph" w:styleId="Base"><w:pPr><w:keepNext/><w:keepLines/></w:pPr></w:style>
    <w:style w:type="paragraph" w:styleId="Title"><w:basedOn w:val="Base"/><w:pPr><w:outlineLvl w:val="0"/></w:pPr></w:style>
    <w:style w:type="paragraph" w:styleId="Off"><w:basedOn w:val="Base"/><w:pPr><w:keepNext w:val="false"/><w:keepLines w:val="off"/></w:pPr></w:style>
</w:styles>"#;
const HEADING: &str = r#"<w:pStyle w:val="Title"/>"#;
const KEEP_NEXT: &str = "<w:keepNext/>";
const KEEP_LINES: &str = "<w:keepLines/>";
const ALLOW_SINGLE: &str = r#"<w:widowControl w:val="0"/>"#;

fn paragraph(flags: &str, lines: &str) -> String {
    let text = lines
        .split_whitespace()
        .collect::<Vec<_>>()
        .join("</w:t><w:br/><w:t>");
    format!(
        r#"<w:p><w:pPr>{flags}<w:spacing w:before="0" w:after="0" w:line="300" w:lineRule="exact"/></w:pPr><w:r><w:rPr><w:sz w:val="24"/></w:rPr><w:t>{text}</w:t></w:r></w:p>"#
    )
}

fn pages(data: &[u8]) -> Vec<String> {
    let result =
        crate::convert_bytes(data, crate::Format::Docx, &ConvertOptions::default()).unwrap();
    pdf_extract::extract_text_from_mem_by_pages(&result.pdf)
        .unwrap()
        .iter()
        .map(|text| text.split_whitespace().collect())
        .collect()
}

// Ten 15pt lines fit, with 8pt to spare. Change just the height of the lead-in.
fn with_room(lines: u32, body: &str, styles: &str) -> Vec<String> {
    let lead = 300 * (10 - lines);
    let document = format!(
        r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>
        <w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="{lead}" w:lineRule="exact"/></w:pPr><w:r><w:t>Lead</w:t></w:r></w:p>
        {body}
        <w:sectPr><w:pgSz w:w="4800" w:h="3960"/><w:pgMar w:top="400" w:bottom="400" w:left="400" w:right="400" w:header="0" w:footer="0" w:gutter="0"/></w:sectPr>
    </w:body></w:document>"#
    );
    pages(&build_docx_with_styles_xml(&document, styles))
}

#[test]
fn the_following_paragraph_decides_how_many_lines_stay_with_a_heading() {
    let body = |flags| paragraph(HEADING, "Title") + &paragraph(flags, "A B C D E");
    assert_eq!(with_room(3, &body(""), STYLES), ["LeadTitleAB", "CDE"]);
    assert_eq!(with_room(2, &body(""), STYLES), ["Lead", "TitleABCDE"]);
    assert_eq!(
        with_room(2, &body(ALLOW_SINGLE), STYLES),
        ["LeadTitleA", "BCDE"]
    );
    assert_eq!(
        with_room(3, &body(KEEP_LINES), STYLES),
        ["Lead", "TitleABCDE"]
    );
}

#[test]
fn direct_and_derived_style_overrides_break_the_chain() {
    for flags in [
        r#"<w:pStyle w:val="Title"/><w:keepNext w:val="0"/>"#,
        r#"<w:pStyle w:val="Off"/>"#,
    ] {
        let body = paragraph(flags, "Title") + &paragraph("", "A B C D E");
        assert_eq!(with_room(2, &body, STYLES), ["LeadTitle", "ABCDE"]);
    }
}

#[test]
fn widow_control_can_be_disabled_at_either_edge_and_restored_locally() {
    let styles = format!(
        r#"<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
        <w:docDefaults><w:pPrDefault><w:pPr>{ALLOW_SINGLE}</w:pPr></w:pPrDefault></w:docDefaults>
    </w:styles>"#
    );
    let body = |flags| paragraph(flags, "A B C D");
    assert_eq!(with_room(3, &body(""), STYLES), ["LeadAB", "CD"]);
    assert_eq!(with_room(3, &body(ALLOW_SINGLE), STYLES), ["LeadABC", "D"]);
    assert_eq!(with_room(1, &body(""), &styles), ["LeadA", "BCD"]);
    assert_eq!(
        with_room(1, &body("<w:widowControl/>"), &styles),
        ["Lead", "ABCD"]
    );
}

#[test]
fn keep_lines_moves_a_paragraph_once_even_when_taller_than_a_page() {
    let normal = "A B C D";
    assert_eq!(
        with_room(2, &paragraph("", normal), STYLES),
        ["LeadAB", "CD"]
    );
    assert_eq!(
        with_room(2, &paragraph(KEEP_LINES, normal), STYLES),
        ["Lead", "ABCD"]
    );
    for flags in [
        r#"<w:pStyle w:val="Base"/><w:keepLines w:val="false"/><w:keepNext w:val="off"/>"#,
        r#"<w:pStyle w:val="Off"/>"#,
    ] {
        assert_eq!(
            with_room(2, &paragraph(flags, normal), STYLES),
            ["LeadAB", "CD"]
        );
    }
    let long = paragraph(KEEP_LINES, "A B C D E F G H I J K L M");
    assert_eq!(with_room(3, &long, STYLES), ["Lead", "ABCDEFGHIJ", "KLM"]);
}

#[test]
fn consecutive_keeps_move_together_and_split_only_on_a_full_page() {
    let chain = |names: &str| {
        names
            .split_whitespace()
            .map(|s| paragraph(KEEP_NEXT, s))
            .collect::<String>()
            + &paragraph("", "X Y Z Q")
    };
    assert_eq!(with_room(4, &chain("A B C"), STYLES), ["Lead", "ABCXYZQ"]);
    assert_eq!(
        with_room(3, &chain("A B C D E F G H I J K L"), STYLES),
        ["Lead", "ABCDEFGHIJ", "KLXYZQ"]
    );
}

#[test]
fn a_heading_stays_with_the_first_row_of_a_table() {
    let table = format!(
        r#"<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>{}</w:tc></w:tr></w:tbl>"#,
        paragraph("", "Row")
    );
    assert_eq!(
        with_room(1, &(paragraph(KEEP_NEXT, "Title") + &table), STYLES),
        ["Lead", "TitleRow"]
    );
}

#[test]
fn a_splittable_keep_next_paragraph_takes_its_last_pair_to_the_next_page() {
    let body = paragraph(KEEP_NEXT, "A B C D E F") + &paragraph("", "Next");
    assert_eq!(with_room(1, &body, STYLES), ["Lead", "ABCDEFNext"]);
    assert_eq!(with_room(3, &body, STYLES), ["LeadABC", "DEFNext"]);
    assert_eq!(with_room(5, &body, STYLES), ["LeadABCD", "EFNext"]);
    assert_eq!(with_room(6, &body, STYLES), ["LeadABCD", "EFNext"]);
    assert_eq!(with_room(7, &body, STYLES), ["LeadABCDEFNext"]);
    let single =
        paragraph(&format!("{KEEP_NEXT}{ALLOW_SINGLE}"), "A B C D E F") + &paragraph("", "Next");
    assert_eq!(with_room(6, &single, STYLES), ["LeadABCDE", "FNext"]);
}

#[test]
fn the_printed_heading_in_the_visual_fixture_begins_page_two() {
    let data =
        include_bytes!("../../../../tests/fixtures/docx/issue-3146-paragraph-pagination.docx");
    assert_eq!(
        pages(data),
        [
            "FieldnotesMondayTuesdayWednesdayThursdayFridaySaturdaySunday",
            "NextstepsChecktheequipment.Listthesupplies.Plantheroute.Packthemaps.Confirmthedate."
        ]
    );
}

#[test]
fn a_paragraph_that_fits_with_keep_lines_does_not_keep_the_next_one() {
    let body = paragraph(KEEP_LINES, "A B C D") + &paragraph("", "Next");
    assert_eq!(with_room(4, &body, STYLES), ["LeadABCD", "Next"]);
}

#[test]
fn a_hard_page_break_ends_a_keep_chain() {
    let body = paragraph(KEEP_NEXT, "Title") + &paragraph("<w:pageBreakBefore/>", "Next");
    assert_eq!(with_room(1, &body, STYLES), ["LeadTitle", "Next"]);
}

#[test]
fn a_wrapped_paragraph_keeps_only_its_last_pair_with_the_following_text() {
    // Each word fits alone within the 200pt measure.
    let words = ["MMMMMMMMMMM", "WWWWWWWWWWW", "MMMMMMMMMMMM", "WWWWWWWWWWWW"];
    let body = paragraph(KEEP_NEXT, &words.join(" ")).replace("</w:t><w:br/><w:t>", " ")
        + &paragraph("", "Next");
    assert_eq!(
        with_room(5, &body, STYLES),
        [format!("Lead{}Next", words.concat())]
    );
    assert_eq!(
        with_room(4, &body, STYLES),
        [
            format!("Lead{}", words[..2].concat()),
            format!("{}Next", words[2..].concat())
        ]
    );
}

#[test]
fn when_everything_fits_keep_next_preserves_indents_baselines_and_collapsed_gaps() {
    let positions = |flags: &str| {
        let first = paragraph(flags, "First Second Third Fourth")
            .replace(r#"w:after="0""#, r#"w:after="120""#)
            .replace("</w:pPr>", r#"<w:ind w:left="240"/></w:pPr>"#);
        let second = paragraph("", "Next Last").replace(r#"w:before="0""#, r#"w:before="200""#);
        let xml = format!(
            r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>
            {first}{second}<w:sectPr/></w:body></w:document>"#
        );
        let data = build_docx_with_styles_xml(&xml, STYLES);
        let (parsed, _) = DocxParser.parse(&data, &ConvertOptions::default()).unwrap();
        let source = crate::render::typst_gen::generate_typst(&parsed)
            .unwrap()
            .source;
        let runs = crate::render::pdf::compiled_text_runs(&source, 0).unwrap();
        assert_eq!(runs.len(), 6);
        runs.into_iter()
            .map(|run| (run.text, run.left_pt, run.baseline_pt))
            .collect::<Vec<_>>()
    };
    assert_eq!(positions(KEEP_NEXT), positions(""));
}

#[test]
fn a_three_line_follower_needs_all_three_lines_unless_single_lines_are_allowed() {
    let body = |flags| paragraph(KEEP_NEXT, "Title") + &paragraph(flags, "A B C");
    assert_eq!(with_room(3, &body(""), STYLES), ["Lead", "TitleABC"]);
    assert_eq!(
        with_room(3, &body(ALLOW_SINGLE), STYLES),
        ["LeadTitleAB", "C"]
    );
}

#[test]
fn a_cell_ignores_pagination_and_leaves_the_next_paragraph_in_step() {
    let cell = paragraph(&format!("{KEEP_NEXT}{KEEP_LINES}{ALLOW_SINGLE}"), "Cell");
    let xml = format!(
        r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>
        <w:tbl><w:tr><w:tc>{cell}</w:tc></w:tr></w:tbl>{}<w:sectPr/></w:body></w:document>"#,
        paragraph(HEADING, "Title")
    );
    let (parsed, _) = DocxParser
        .parse(
            &build_docx_with_styles_xml(&xml, STYLES),
            &ConvertOptions::default(),
        )
        .unwrap();
    let Page::Flow(flow) = &parsed.pages[0] else {
        panic!("expected body")
    };
    let [Block::Table(table), Block::Paragraph(title)] = flow.content.as_slice() else {
        panic!("expected table and title")
    };
    let Block::Paragraph(cell) = &table.rows[0].cells[0].content[0] else {
        panic!("expected cell paragraph")
    };
    assert_eq!(cell.style.pagination, ParagraphPagination::default());
    assert!(title.style.pagination.keep_next && title.style.pagination.keep_lines);
    assert!(!title.style.pagination.allow_single_lines);
}
