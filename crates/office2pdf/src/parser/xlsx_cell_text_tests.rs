use super::*;

/// The font of issue #1263, whose advances the module holds itself: 6pt for a
/// digit or a hash and 4pt for a comma or a parenthesis.
fn trebuchet() -> TextStyle {
    TextStyle {
        font_family: Some("Trebuchet MS".to_string()),
        font_size: Some(10.0),
        bold: Some(true),
        ..TextStyle::default()
    }
}

fn seated(code: &str, value: f64, usable_width_pt: f64) -> SeatedText {
    let formatted: Formatted = NumberFormats::new(false).number(code, value);
    SeatedText::new(formatted, &trebuchet(), None, usable_width_pt)
}

fn pieces(code: &str, value: f64, usable_width_pt: f64) -> Vec<String> {
    seated(code, value, usable_width_pt).pieces
}

/// The width a format keeps empty behind the number counts as well.
#[test]
fn a_number_that_does_not_fit_turns_into_whole_hashes() {
    let code: &str = "#,##0_);[Red](#,##0)";
    assert_eq!(pieces(code, 9_999.0, 35.0), ["9,999"]);
    assert_eq!(pieces(code, 10_000.0, 35.0), ["#####"]);
    assert_eq!(pieces(code, 19_150.0, 37.0), ["######"]);
    assert_eq!(pieces(code, 19_150.0, 38.0), ["19,150"]);
    assert_eq!(pieces(code, -10_000.0, 41.0), ["######"]);
    assert_eq!(pieces(code, -10_000.0, 42.0), ["(10,000)"]);
    assert_eq!(pieces("0", 5.0, 1.0), ["#"]);
}

#[test]
fn a_number_that_only_just_fits_stays_on_its_line() {
    // Three digits and a space take 22pt.
    assert!(!seated("0 00", 123.0, 29.0).fills_column);
    assert!(seated("0 00", 123.0, 25.0).fills_column);
    assert!(seated("0*#", 15.0, 100.0).fills_column);
    assert!(seated("0", 15.0, 6.0).fills_column);
    // Text wraps where the cell says so.
    assert!(!seated("@", 123.0, 18.0).fills_column);
}

#[test]
fn a_date_without_a_text_fills_the_cell() {
    assert_eq!(pieces("yyyy", -1.0, 60.0), ["##########"]);
    let seat = seated(r#"yyyy_)"#, 1e9, 60.0);
    assert_eq!(seat.trailing_reserve, "");
}

#[test]
fn text_and_general_numbers_are_left_as_they_are() {
    assert_eq!(pieces("@", 123_456.0, 10.0), ["123456"]);
    assert_eq!(pieces("General", 123_456.0, 10.0), ["123456"]);
    assert!(pieces(";;", 5.0, 10.0).is_empty());
}

/// The free width of `* ` parts the text: what stands before it at the left
/// edge of the cell, what stands behind it at the right one.
#[test]
fn a_blank_fill_parts_the_text() {
    let accounting: &str = r#"_("$"* #,##0.00_)"#;
    let seat = seated(accounting, 1234.5, 200.0);
    assert_eq!(seat.pieces, ["$", "1,234.50"]);
    assert_eq!(seat.alignment, Some(Alignment::Right));
    assert_eq!(seat.leading_reserve, "(");
    assert_eq!(seat.trailing_reserve, ")");

    let seat = seated("_(* #,##0_)", 1234.0, 200.0);
    assert_eq!(seat.pieces, ["1,234"]);
    assert_eq!(seat.alignment, Some(Alignment::Right));

    let seat = seated("0* ", 5.0, 200.0);
    assert_eq!(seat.pieces, ["5"]);
    assert_eq!(seat.alignment, Some(Alignment::Left));

    assert_eq!(seated("0", 5.0, 200.0).alignment, None);
}

#[test]
fn a_visible_fill_repeats_its_character_over_the_free_width() {
    // Two digits take 12pt of 30pt, which leaves three hashes of 6pt.
    let seat = seated("0*#", 15.0, 30.0);
    assert_eq!(seat.pieces, ["15###"]);
    assert_eq!(seat.alignment, None);
    assert_eq!(pieces("0*#", 15.0, 12.0), ["15"]);
    // What stands behind the fill ends at the right edge.
    let seat = seated("0*#0", 15.0, 35.9);
    assert_eq!(seat.pieces, ["1###", "5"]);
    assert_eq!(seat.alignment, Some(Alignment::Right));
}

#[test]
fn palette_colours_come_from_the_workbook_or_the_defaults() {
    let green = Some(Color::new(0, 128, 0));
    assert_eq!(section_color(SectionInk::Palette(10), None), green);
    assert_eq!(
        section_color(SectionInk::Named(255, 0, 0), None),
        Some(Color::new(255, 0, 0))
    );
    let mut palette: Vec<Option<Color>> = vec![None; 64];
    palette[17] = Some(Color::new(18, 52, 86));
    assert_eq!(
        section_color(SectionInk::Palette(10), Some(&palette)),
        Some(Color::new(18, 52, 86))
    );
    // A palette of the workbook does not fall back to the default one.
    assert_eq!(section_color(SectionInk::Palette(3), Some(&palette)), None);
}
