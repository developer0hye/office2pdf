//! Conversion options must affect section geometry before the first object uses it (#3221).
use super::*;
use crate::config::PaperSize;
use crate::render::pdf::compiled_text_runs_with_images;

#[test]
fn rotation_leaves_room_for_all_three_lines_in_the_fixed_box() {
    let data = include_bytes!("../../../../tests/fixtures/docx/issue-3221-paper-text-box.docx");
    let options = ConvertOptions {
        landscape: Some(true),
        ..Default::default()
    };
    // Half of the page width after subtracting 36pt and 60pt of margin.
    assert_eq!(places_of(data, (60.0, 52.0)), [(1, 24.0, 42.0)]);
    let output = render_with_options(data, &options);
    assert_eq!(places_in(&output, (168.0, 52.0)), [(1, 24.0, 42.0)]);
    let runs = compiled_text_runs_with_images(&output.source, &output.images, 0).unwrap();
    let last = runs.iter().find(|r| r.text.contains("five")).unwrap();
    assert!(last.baseline_pt < last.clip_bottom_pt.unwrap());
}

#[test]
fn custom_paper_is_oriented_before_applying_the_gutter_and_both_percentages() {
    let section = PAGE.replace(r#"w:gutter="0""#, r#"w:gutter="400""#);
    let run = relative_box(("margin", "50000"), ("margin", "25000"));
    let data = package(&second_paragraph(&run), &section, &[]);
    let options = ConvertOptions {
        paper_size: Some(PaperSize::Custom {
            width: 880.0,
            height: 500.0,
        }),
        landscape: Some(false),
        ..Default::default()
    };
    // Printable area after the 20pt gutter is 320 × 740pt. The box is aligned
    // to the physical right edge, independently of its margin-relative size.
    let output = render_with_options(&data, &options);
    assert_eq!(places_in(&output, (160.0, 185.0)), [(1, 340.0, 42.0)]);
}

#[test]
fn a_shared_story_uses_each_sections_margins_on_the_requested_sheet() {
    let header = relative_box(("margin", "50000"), ("page", "0"));
    let stories = [("header1", "hdr", paragraph(0, 0, &header))];
    let first = format!(r#"<w:headerReference w:type="default" r:id="header1"/>{PAGE}"#);
    let second = PAGE.replace(r#"w:left="2000""#, r#"w:left="800""#);
    let body =
        paragraph(0, 0, &text("One")) + &section_mark(&first) + &paragraph(0, 0, &text("Two"));
    let data = package(&body, &second, &stories);
    let options = ConvertOptions {
        paper_size: Some(PaperSize::Letter),
        ..Default::default()
    };
    let output = render_with_options(&data, &options);
    assert_eq!(places_in(&output, (226.0, HEIGHT_PT)), [(1, 386.0, 42.0)]);
    assert_eq!(places_in(&output, (256.0, HEIGHT_PT)), [(2, 356.0, 42.0)]);
}

#[test]
fn a_break_before_a_relative_box_distinguishes_continuous_and_new_page_sections() {
    let box_run = relative_box(("margin", "50000"), ("page", "0"));
    let opening = paragraph(0, 0, &box_run).replace("<w:pPr>", "<w:pPr><w:pageBreakBefore/>");
    let rows = paragraph(0, 0, &text("Departure")).repeat(12);
    let continuous = format!(r#"<w:type w:val="continuous"/>{PAGE}"#);
    let body = format!(
        "{opening}{rows}{mark}{opening}{rows}{mark}{opening}{rows}",
        mark = section_mark(&continuous)
    );
    let data = package(&body, PAGE, &[]);
    let options = ConvertOptions {
        paper_size: Some(PaperSize::Letter),
        ..Default::default()
    };
    let output = render_with_options(&data, &options);
    // The second section needs the break. The others already start a page.
    assert_eq!(
        places_in(&output, (226.0, HEIGHT_PT)),
        [(1, 386.0, 42.0), (2, 386.0, 42.0), (3, 386.0, 42.0)]
    );
}

#[test]
fn a_right_aligned_paragraph_frame_follows_the_new_margin_without_relative_drawings() {
    let body = r#"<w:p><w:pPr><w:framePr w:w="2400" w:h="640" w:wrap="none"
        w:hAnchor="margin" w:vAnchor="page" w:xAlign="right" w:y="840"/></w:pPr>
        <w:r><w:t>Gate</w:t></w:r></w:p><w:p/>"#;
    let data = package(body, PAGE, &[]);
    let options = ConvertOptions {
        paper_size: Some(PaperSize::Legal),
        landscape: Some(true),
        ..Default::default()
    };
    let output = render_with_options(&data, &options);
    let runs = compiled_text_runs_with_images(&output.source, &output.images, 0).unwrap();
    let frame = runs.iter().find(|r| r.text == "Gate").unwrap();
    let left = 1008.0 - 60.0 - 120.0;
    assert!((frame.left_pt - left).abs() < TOLERANCE_PT, "{frame:?}");
}

#[test]
fn floating_tables_move_with_the_right_edge_in_body_header_and_footer() {
    let files: [&[u8]; 3] = [
        include_bytes!("../../../../tests/fixtures/docx/issue-3223-right-table-gap.docx"),
        include_bytes!("../../../../tests/fixtures/docx/issue-3224-header-cell-margin.docx"),
        include_bytes!("../../../../tests/fixtures/docx/issue-3224-footer-cell-margin.docx"),
    ];
    let options = ConvertOptions {
        paper_size: Some(PaperSize::Letter),
        ..Default::default()
    };
    for data in files {
        // Only the sheet changes. The table's wrap distances and cell
        // insets differ across the three documents.
        let original = places_of(data, (120.0, 32.0));
        let [(page, x, y)] = original[..] else {
            panic!("{original:?}")
        };
        let output = render_with_options(data, &options);
        assert_eq!(places_in(&output, (120.0, 32.0)), [(page, x + 180.0, y)]);
    }
}

#[test]
fn a_continuous_section_aligns_text_to_the_requested_right_margin() {
    let data = include_bytes!("../../../../tests/fixtures/docx/issue-3221-continuous-paper.docx");
    for (paper_size, landscape, width) in [
        (None, None, 432.0),
        (None, Some(false), 216.0),
        (Some(PaperSize::Letter), None, 612.0),
        (Some(PaperSize::Legal), Some(true), 1008.0),
    ] {
        let options = ConvertOptions {
            paper_size,
            landscape,
            ..Default::default()
        };
        let output = render_with_options(data, &options);
        let runs = compiled_text_runs_with_images(&output.source, &output.images, 0).unwrap();
        let row = runs.iter().find(|r| r.text.contains("pears")).unwrap();
        assert!(
            (row.ink_end_pt - (width - 24.0)).abs() < TOLERANCE_PT,
            "{width} {row:?}"
        );
    }
}
