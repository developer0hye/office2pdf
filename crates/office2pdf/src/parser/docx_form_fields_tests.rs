//! Check boxes and drop-down lists of legacy form fields, as Word for Mac 16.118.1
//! shows them (issue #3000).

use crate::ir::{Block, CHECKED_BOX_CHAR, EMPTY_BOX_CHAR, HFInline, Page, Run};
use crate::parser::docx_math::tests::{package, parse};

/// A run of `size` half points.
fn run(size: u32, content: &str) -> String {
    format!(
        r#"<w:r><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="{size}"/></w:rPr>{content}</w:r>"#
    )
}

fn text(content: &str) -> String {
    run(22, &format!(r#"<w:t xml:space="preserve">{content}</w:t>"#))
}

fn begin(data: &str) -> String {
    format!(
        r#"<w:fldChar w:fldCharType="begin"><w:ffData><w:name w:val="Field"/><w:enabled/><w:calcOnExit w:val="0"/>{data}</w:ffData></w:fldChar>"#
    )
}

fn instruction(content: &str) -> String {
    format!(r#"<w:instrText xml:space="preserve">{content}</w:instrText>"#)
}

const BARE_BEGIN: &str = r#"<w:fldChar w:fldCharType="begin"/>"#;
const SEPARATE: &str = r#"<w:fldChar w:fldCharType="separate"/>"#;
const END: &str = r#"<w:fldChar w:fldCharType="end"/>"#;

/// A field as Word writes it, with a run for each of its parts.
fn field(data: &str, code: &str, result: &str) -> String {
    [
        run(22, &begin(data)),
        run(22, &instruction(&format!(" {code} "))),
        run(22, SEPARATE),
        result.to_string(),
        run(22, END),
    ]
    .concat()
}

fn check_box(state: &str) -> String {
    field(
        &format!("<w:checkBox><w:sizeAuto/>{state}</w:checkBox>"),
        "FORMCHECKBOX",
        "",
    )
}

fn list(choice: &str, entries: &[&str]) -> String {
    let entries: String = entries
        .iter()
        .map(|entry| format!(r#"<w:listEntry w:val="{entry}"/>"#))
        .collect();
    field(
        &format!("<w:ddList>{choice}{entries}</w:ddList>"),
        "FORMDROPDOWN",
        "",
    )
}

/// The text of `runs` with `o` for an empty box and `x` for a checked one, and behind
/// a box the size of its run unless that is 11pt.
fn describe<'a>(runs: impl IntoIterator<Item = &'a Run>) -> String {
    let mut described = String::new();
    for run in runs {
        for character in run.text.chars() {
            match character {
                EMPTY_BOX_CHAR => described.push('o'),
                CHECKED_BOX_CHAR => described.push('x'),
                other => {
                    described.push(other);
                    continue;
                }
            }
            if let Some(size) = run.style.font_size.filter(|size| *size != 11.0) {
                described.push_str(&format!("@{size}"));
            }
        }
    }
    described
}

/// What a paragraph with `content` between brackets shows.
fn shown(content: &str) -> String {
    shown_with_styles(content, "")
}

fn shown_with_styles(content: &str, styles: &str) -> String {
    let body: String = format!("<w:p>{}{content}{}</w:p>", text("["), text("]"));
    let document = parse(&package(&body, &[("styles", "styles", "w:styles", styles)]));
    let Page::Flow(page) = &document.pages[0] else {
        panic!("a DOCX body is a flow page");
    };
    let Block::Paragraph(paragraph) = &page.content[0] else {
        panic!("the body holds a paragraph");
    };
    describe(&paragraph.runs)
}

#[test]
fn a_check_box_shows_its_state() {
    for (state, expected) in [
        ("", "[o]"),
        (r#"<w:default w:val="0"/>"#, "[o]"),
        (r#"<w:default w:val="1"/>"#, "[x]"),
        ("<w:default/>", "[x]"),
        (r#"<w:default w:val="0"/><w:checked/>"#, "[x]"),
        (r#"<w:default w:val="1"/><w:checked w:val="0"/>"#, "[o]"),
        (
            r#"<w:default w:val="true"/><w:checked w:val="false"/>"#,
            "[o]",
        ),
        (r#"<w:default w:val="off"/><w:checked w:val="on"/>"#, "[x]"),
    ] {
        assert_eq!(shown(&check_box(state)), expected, "{state}");
    }
    assert_eq!(shown(&field("<w:checkBox/>", "FORMCHECKBOX", "")), "[o]");
}

#[test]
fn a_check_box_is_as_large_as_its_text_or_as_stated() {
    for (size, expected) in [
        (r#"<w:sizeAuto/>"#, "[o]"),
        ("", "[o]"),
        ("<w:size/>", "[o]"),
        (r#"<w:size w:val="40"/>"#, "[o@20]"),
        (r#"<w:size w:val="60"/><w:sizeAuto/>"#, "[o]"),
        (r#"<w:sizeAuto w:val="0"/><w:size w:val="60"/>"#, "[o@30]"),
    ] {
        let data: String = format!("<w:checkBox>{size}</w:checkBox>");
        assert_eq!(shown(&field(&data, "FORMCHECKBOX", "")), expected, "{size}");
    }
}

#[test]
fn a_list_shows_the_chosen_entry() {
    const RESULT_2: &str = r#"<w:result w:val="2"/>"#;
    const DEFAULT_1: &str = r#"<w:default w:val="1"/>"#;
    let entries = ["a", "b &amp; c", "d"];
    for (choice, expected) in [
        ("", "[a]"),
        (DEFAULT_1, "[b & c]"),
        (RESULT_2, "[d]"),
        (&format!("{RESULT_2}{DEFAULT_1}"), "[d]"),
        // An index past the entries counts as none.
        (r#"<w:result w:val="7"/>"#, "[a]"),
        (&format!(r#"<w:result w:val="7"/>{DEFAULT_1}"#), "[b & c]"),
        (
            r#"<w:default w:val="7"/>"#,
            "[\u{2002}\u{2002}\u{2002}\u{2002}\u{2002}]",
        ),
    ] {
        assert_eq!(shown(&list(choice, &entries)), expected, "{choice}");
    }
    assert_eq!(
        shown(&list("", &[])),
        "[\u{2002}\u{2002}\u{2002}\u{2002}\u{2002}]"
    );
}

/// A list in a run of capitals keeps the letters of its entry.
#[test]
fn a_list_takes_no_capitals_from_its_run() {
    let field: String = list("", &["Small"]).replace("<w:sz ", "<w:caps/><w:smallCaps/><w:sz ");
    let document = parse(&package(&format!("<w:p>{field}</w:p>"), &[]));
    let Page::Flow(page) = &document.pages[0] else {
        panic!("a DOCX body is a flow page");
    };
    let Block::Paragraph(paragraph) = &page.content[0] else {
        panic!("the body holds a paragraph");
    };
    let run: &Run = paragraph
        .runs
        .iter()
        .find(|run| run.text == "Small")
        .expect("the entry is in a run");
    assert_ne!(run.style.all_caps, Some(true));
    assert_ne!(run.style.small_caps, Some(true));
}

#[test]
fn the_run_that_starts_the_instruction_gives_the_properties() {
    const DATA: &str = "<w:checkBox><w:sizeAuto/></w:checkBox>";
    let parts = |separate: &str| -> String {
        [
            run(20, &begin(DATA)),
            run(30, &instruction(" ")),
            run(40, &instruction("FORMCHECK")),
            run(50, &instruction("BOX ")),
            separate.to_string(),
            run(70, END),
        ]
        .concat()
    };
    assert_eq!(shown(&parts(&run(60, SEPARATE))), "[o@15]");
    assert_eq!(shown(&parts("")), "[o@15]");
}

#[test]
fn a_field_can_share_its_runs_with_text() {
    let checked: String = begin(r#"<w:checkBox><w:default w:val="1"/></w:checkBox>"#);
    let empty: String = begin("<w:checkBox/>");
    let code: String = instruction("formcheckbox \\* MERGEFORMAT");
    let one_run: String = run(
        22,
        &format!(
            "<w:t>a</w:t>{checked}{code}{SEPARATE}{END}<w:t>b</w:t>{empty}{code}{END}<w:t>c</w:t>"
        ),
    );
    assert_eq!(shown(&one_run), "[axboc]");
}

/// Word shows neither the result that a file states for such a field nor, without the
/// data of the field, anything else.
#[test]
fn a_stated_result_is_ignored() {
    const DATA: &str = r#"<w:checkBox><w:default w:val="1"/></w:checkBox>"#;
    let result: String = text("result") + &check_box("") + &text("more");
    assert_eq!(shown(&field(DATA, "FORMCHECKBOX", &result)), "[x]");
    for code in ["FORMCHECKBOX", "FORMDROPDOWN"] {
        let bare: String = field("", code, &result).replace(&begin(""), BARE_BEGIN);
        assert_eq!(shown(&bare), "[]", "{code}");
    }
}

#[test]
fn other_fields_keep_their_result() {
    const TEXT: &str = r#"<w:textInput><w:default w:val="default"/></w:textInput>"#;
    let box_data: &str = "<w:checkBox/>";
    assert_eq!(shown(&field(TEXT, "FORMTEXT", &text("typed"))), "[typed]");
    assert_eq!(
        shown(&field(box_data, "FORMTEXT", &text("typed"))),
        "[typed]"
    );
    // A box in the result of another field shows, one in its instruction does not.
    let quote: String = field("", "QUOTE q", &(text("q") + &check_box("") + &text("q")));
    assert_eq!(shown(&quote), "[qoq]");
    let condition: String = [
        run(22, BARE_BEGIN),
        run(22, &instruction(" IF ")),
        check_box(""),
        run(22, &instruction("= 1 a b ")),
        run(22, SEPARATE),
        text("a"),
        run(22, END),
    ]
    .concat();
    assert_eq!(shown(&condition), "[a]");
}

#[test]
fn a_hidden_field_shows_nothing() {
    for field in [check_box(""), list("", &["a"])] {
        assert_eq!(shown(&field.replace("<w:sz ", "<w:vanish/><w:sz ")), "[]");
        let visible: String = field.replace("<w:sz ", r#"<w:vanish w:val="0"/><w:sz "#);
        assert_ne!(shown(&visible), "[]");
        const STYLES: &str = r#"<w:style w:type="character" w:styleId="Aside"><w:name w:val="Aside"/><w:rPr><w:vanish/></w:rPr></w:style>"#;
        let styled: String = field.replace("<w:rFonts ", r#"<w:rStyle w:val="Aside"/><w:rFonts "#);
        assert_eq!(shown_with_styles(&styled, STYLES), "[]");
    }
}

#[test]
fn form_fields_reach_every_place_that_text_does() {
    let fields: String = text("[")
        + &check_box("")
        + &check_box(r#"<w:checked/>"#)
        + &list("", &["entry"])
        + &text("]");
    let paragraph: String = format!("<w:p>{fields}</w:p>");
    let text_box: String = format!(
        r#"<w:p><w:r><w:drawing><wp:inline><wp:extent cx="1270000" cy="635000"/><wp:docPr id="1" name="Box"/><a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1270000" cy="635000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></wps:spPr><wps:txbx><w:txbxContent>{paragraph}</w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>"#
    );
    let body: String = format!(
        concat!(
            "{paragraph}",
            r#"<w:p><w:hyperlink w:anchor="there">{fields}</w:hyperlink></w:p>"#,
            r#"<w:p><w:ins w:id="7" w:author="a">{fields}</w:ins></w:p>"#,
            "<w:p><w:sdt><w:sdtContent>{fields}</w:sdtContent></w:sdt></w:p>",
            "<w:tbl><w:tblGrid><w:gridCol w:w=\"4000\"/></w:tblGrid>",
            "<w:tr><w:tc>{paragraph}</w:tc></w:tr></w:tbl>",
            "{text_box}",
            r#"<w:p><w:r><w:footnoteReference w:id="2"/></w:r></w:p>"#,
            r#"<w:p><w:r><w:endnoteReference w:id="2"/></w:r></w:p>"#,
            r#"<w:sectPr><w:headerReference w:type="default" r:id="header1"/><w:footerReference w:type="default" r:id="footer1"/></w:sectPr>"#,
        ),
        paragraph = paragraph,
        fields = fields,
        text_box = text_box,
    );
    let document = parse(&package(
        &body,
        &[
            ("header1", "header", "w:hdr", &paragraph),
            ("footer1", "footer", "w:ftr", &paragraph),
            (
                "footnotes",
                "footnotes",
                "w:footnotes",
                &format!(r#"<w:footnote w:id="2">{paragraph}</w:footnote>"#),
            ),
            (
                "endnotes",
                "endnotes",
                "w:endnotes",
                &format!(r#"<w:endnote w:id="2">{paragraph}</w:endnote>"#),
            ),
        ],
    ));

    let Page::Flow(page) = &document.pages[0] else {
        panic!("a DOCX section is a flow page");
    };
    let mut places: Vec<String> = Vec::new();
    collect(&page.content, &mut places);
    for story in [&page.header, &page.footer] {
        let story = story
            .as_ref()
            .expect("the section has a header and a footer");
        places.push(describe(story.paragraphs[0].elements.iter().filter_map(
            |element| match element {
                HFInline::Run(run) => Some(run),
                _ => None,
            },
        )));
    }
    places.retain(|place| !place.is_empty());
    assert_eq!(places, vec!["[oxentry]"; 10], "{places:?}");
}

/// What the paragraphs in `blocks` show, those of cells, boxes and notes with them.
fn collect(blocks: &[Block], places: &mut Vec<String>) {
    for block in blocks {
        match block {
            Block::Paragraph(paragraph) => {
                for run in &paragraph.runs {
                    if let Some(note) = &run.footnote {
                        places.push(describe(&note.content));
                    }
                    if let Some(inline_box) = &run.inline_box {
                        collect(&inline_box.content, places);
                    }
                }
                places.push(describe(&paragraph.runs));
            }
            Block::Table(table) => {
                for cell in table.rows.iter().flat_map(|row| &row.cells) {
                    collect(&cell.content, places);
                }
            }
            _ => {}
        }
    }
}

/// Without the measures of its font, a box is as high as a line in Arial.
#[test]
fn a_box_in_an_unknown_font_has_a_size() {
    let run = Run {
        text: EMPTY_BOX_CHAR.to_string(),
        style: crate::ir::TextStyle {
            font_size: Some(20.0),
            ..Default::default()
        },
        href: None,
        footnote: None,
        inline_box: None,
    };
    let side_pt: f64 = crate::render::typst_gen::check_box_side_pt(&run);
    assert!((side_pt - 23.0).abs() < 1e-9, "{side_pt}pt");
}

/// What the page holds, measured against Word's PDF of the same text.
#[cfg(not(target_arch = "wasm32"))]
mod page {
    use super::*;
    use crate::render::pdf::{
        PaintedPrimitive, PlacedTextRun, compiled_paint_sequence, compiled_text_runs,
    };

    struct Printed {
        text: Vec<PlacedTextRun>,
        /// The outlines of the boxes, then the lines of their crosses.
        outlines: Vec<PaintedPrimitive>,
        crosses: Vec<PaintedPrimitive>,
    }

    impl Printed {
        fn baseline_pt(&self, text: &str) -> f64 {
            self.run(text).baseline_pt
        }

        fn run(&self, text: &str) -> &PlacedTextRun {
            self.text
                .iter()
                .find(|run| run.text.trim() == text)
                .unwrap_or_else(|| panic!("no {text:?} on the page: {:?}", self.text))
        }
    }

    fn source(body: &str) -> String {
        let document = parse(&package(
            &format!(
                r#"{body}<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>"#
            ),
            &[],
        ));
        crate::render::typst_gen::generate_typst(&document)
            .unwrap()
            .source
    }

    fn print(body: &str) -> Printed {
        let source: String = source(body);
        let strokes: Vec<PaintedPrimitive> = compiled_paint_sequence(&source, &[], 0)
            .unwrap()
            .into_iter()
            .filter(|primitive| primitive.stroke.is_some())
            .collect();
        let (outlines, crosses) = strokes.into_iter().partition(|primitive| {
            primitive
                .stroke
                .as_ref()
                .is_some_and(|stroke| (stroke.thickness_pt - 0.72).abs() < 1e-6)
        });
        Printed {
            text: compiled_text_runs(&source, 0).unwrap(),
            outlines,
            crosses,
        }
    }

    fn paragraph(properties: &str, content: &str) -> String {
        format!(
            r#"<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/>{properties}</w:pPr>{content}</w:p>"#
        )
    }

    fn sized_box(half_points: u32) -> String {
        field(
            &format!(r#"<w:checkBox><w:size w:val="{half_points}"/></w:checkBox>"#),
            "FORMCHECKBOX",
            "",
        )
    }

    fn assert_near(value: f64, expected: f64, what: &str) {
        assert!(
            (value - expected).abs() < 0.3,
            "{what}: {value:.2}pt, Word {expected}pt"
        );
    }

    /// The outline and its distance below the baseline, in letters of 10, 11 and 30pt
    /// of Arial, and the colour of the run.
    #[test]
    fn a_box_is_as_high_as_a_line_of_its_font() {
        for (half_points, side_pt, below_baseline_pt) in
            [(20, 9.36, 0.96), (22, 10.56, 1.2), (60, 32.4, 5.04)]
        {
            let box_field: String =
                sized_box(half_points).replace("<w:sz ", r#"<w:color w:val="FF0000"/><w:sz "#);
            let printed = print(&paragraph(
                "",
                &(text("before") + &box_field + &text("after")),
            ));
            let [outline] = printed.outlines.as_slice() else {
                panic!("one box: {:?}", printed.outlines);
            };
            let (left, top, right, bottom) = outline.bounds;
            assert_near(right - left, side_pt, "width");
            assert_near(bottom - top, side_pt, "height");
            let baseline_pt: f64 = printed.baseline_pt("before");
            assert_near(
                bottom - baseline_pt,
                below_baseline_pt,
                "below the baseline",
            );
            assert_near(printed.baseline_pt("after"), baseline_pt, "text behind");
            assert_near(printed.run("after").left_pt - right, 1.05, "gap behind");
            assert!(printed.crosses.is_empty());
            assert_eq!(
                outline.stroke.as_ref().unwrap().color,
                Some(typst::visualize::Color::from_u8(255, 0, 0, 255))
            );
        }
    }

    #[test]
    fn a_checked_box_is_crossed_from_corner_to_corner() {
        let printed = print(&paragraph("", &check_box("<w:checked/>")));
        let [outline] = printed.outlines.as_slice() else {
            panic!("one box: {:?}", printed.outlines);
        };
        assert_eq!(printed.crosses.len(), 2);
        for line in &printed.crosses {
            assert_near(line.stroke.as_ref().unwrap().thickness_pt, 0.48, "line");
            for (end, corner) in [
                (line.bounds.0, outline.bounds.0),
                (line.bounds.1, outline.bounds.1),
                (line.bounds.2, outline.bounds.2),
                (line.bounds.3, outline.bounds.3),
            ] {
                assert_near(end, corner, "corner");
            }
        }
        assert!(printed.text.is_empty(), "{:?}", printed.text);
    }

    /// Any other line grows to hold the box; an exact one keeps its height, and the box
    /// reaches out of it.
    #[test]
    fn only_an_exact_line_keeps_its_height() {
        for (rule, distance_pt) in [("auto", 30.3), ("exact", 12.0)] {
            let lines: String = (paragraph("", &text("first"))
                + &paragraph("", &(text("second") + &sized_box(60))))
                .replace(r#"w:lineRule="auto""#, &format!(r#"w:lineRule="{rule}""#));
            let printed = print(&lines);
            let second_pt: f64 = printed.baseline_pt("second");
            assert_near(second_pt - printed.baseline_pt("first"), distance_pt, rule);
            let bounds = printed.outlines[0].bounds;
            assert_near(bounds.3 - bounds.1, 32.4, "height");
            assert_near(bounds.3 - second_pt, 5.04, "below the baseline");
        }
    }

    /// Word ends a line before and after a box, also between a box and a letter.
    #[test]
    fn a_line_can_end_at_either_side_of_a_box() {
        const NARROW: &str = r#"<w:ind w:right="7360"/>"#;
        let boxes: String = check_box("").repeat(10);
        let tops: Vec<f64> = print(&paragraph(NARROW, &boxes))
            .outlines
            .iter()
            .map(|outline| outline.bounds.1)
            .collect();
        let first_line: usize = tops.iter().filter(|top| **top < tops[0] + 1.0).count();
        assert_eq!((first_line, tops.len()), (7, 10));

        let word: String = "m".repeat(10);
        let printed = print(&paragraph(
            NARROW,
            &(check_box("").repeat(2) + &text(&word)),
        ));
        assert_near(
            printed.baseline_pt(&word) - printed.outlines[1].bounds.3,
            12.72 - 1.2,
            "the word stands on the next line",
        );
    }

    /// A column of a table is never narrower than a box in it.
    #[test]
    fn a_table_column_holds_its_box() {
        let cell = |width: u32, content: &str| {
            format!(
                r#"<w:tc><w:tcPr><w:tcW w:w="{width}" w:type="dxa"/></w:tcPr><w:p>{content}</w:p></w:tc>"#
            )
        };
        let table: String = format!(
            r#"<w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="600"/><w:gridCol w:w="5400"/></w:tblGrid><w:tr>{}{}</w:tr></w:tbl>"#,
            cell(600, &sized_box(60)),
            cell(6000, &text("a")),
        );
        let document = parse(&package(&table, &[]));
        let Page::Flow(page) = &document.pages[0] else {
            panic!("a DOCX body is a flow page");
        };
        let Some(Block::Table(table)) = page.content.first() else {
            panic!("the body holds a table");
        };
        // The box and the margins of the cell.
        assert_near(table.column_widths[0], 34.5 + 10.8, "column");
    }

    /// The letter that gives a box its line stays out of the bookmark of a heading.
    #[test]
    fn a_box_adds_nothing_to_a_bookmark() {
        const STYLES: &str = r#"<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:pPr><w:outlineLvl w:val="0"/></w:pPr></w:style>"#;
        let heading: String = format!(
            r#"<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr>{}{}{}</w:p>"#,
            text("Heading "),
            check_box(""),
            text(" end"),
        );
        let data: Vec<u8> = package(&heading, &[("styles", "styles", "w:styles", STYLES)]);
        let pdf: Vec<u8> = crate::convert_bytes(
            &data,
            crate::config::Format::Docx,
            &crate::config::ConvertOptions::default(),
        )
        .unwrap()
        .pdf;
        let titles: Vec<String> = pdf_extract::Document::load_mem(&pdf)
            .unwrap()
            .objects
            .values()
            .filter_map(|object| object.as_dict().ok())
            .filter(|item| item.has(b"Parent"))
            .filter_map(|item| item.get(b"Title").ok()?.as_str().ok())
            .map(|title| String::from_utf8_lossy(title).into_owned())
            .collect();
        assert_eq!(titles, ["Heading  end"]);
    }

    /// Every field of a form in Word's own layout: 39 boxes, 22 of them checked, and the
    /// entries of its lists.
    #[test]
    fn a_form_shows_all_its_fields() {
        let document = parse(include_bytes!(
            "../../../../tests/fixtures/docx/issue-3000-form-fields.docx"
        ));
        let source: String = crate::render::typst_gen::generate_typst(&document)
            .unwrap()
            .source;
        let widths = |width_pt: f64| -> usize {
            compiled_paint_sequence(&source, &[], 0)
                .unwrap()
                .iter()
                .filter_map(|primitive| primitive.stroke.as_ref())
                .filter(|stroke| (stroke.thickness_pt - width_pt).abs() < 1e-6)
                .count()
        };
        assert_eq!((widths(0.72), widths(0.48)), (39, 2 * 22));
        let printed: String = compiled_text_runs(&source, 0)
            .unwrap()
            .iter()
            .map(|run| run.text.as_str())
            .collect();
        for entry in ["Sailing boat", "32 A", "daily", "by card", "summer"] {
            assert!(printed.contains(entry), "{entry}: {printed}");
        }
    }

    /// The characters that stand for boxes never reach the page: not in the text, and not
    /// in the lists of headings and captions.
    #[test]
    fn a_box_is_no_text() {
        const CONTENTS: [&str; 2] = [r#"TOC \o "1-3""#, r#"TOC \a "Figure""#];
        let number: &str =
            r#"<w:fldSimple w:instr=" SEQ Figure "><w:r><w:t>1</w:t></w:r></w:fldSimple>"#;
        let body: String = CONTENTS
            .map(|code| {
                let field: String = [
                    run(22, BARE_BEGIN),
                    run(22, &instruction(code)),
                    run(22, SEPARATE),
                    text("old"),
                    run(22, END),
                ]
                .concat();
                paragraph("", &field)
            })
            .concat()
            + &paragraph(
                r#"<w:outlineLvl w:val="0"/>"#,
                &(text("Heading ") + &check_box("") + &text(" end")),
            )
            + &paragraph(
                "",
                &(text("Figure ") + number + &text(" caption ") + &check_box("")),
            );
        let source: String = source(&body);
        assert!(!source.contains([EMPTY_BOX_CHAR, CHECKED_BOX_CHAR]));
        let printed: String = compiled_text_runs(&source, 0)
            .unwrap()
            .iter()
            .map(|run| run.text.as_str())
            .collect();
        assert!(printed.contains("Heading"), "{printed}");
        assert!(!printed.contains(['x', '\u{FFFD}']), "{printed}");
    }
}
