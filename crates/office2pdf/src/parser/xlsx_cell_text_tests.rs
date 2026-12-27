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
    let formats = NumberFormats::new(false);
    let formatted: Formatted = formats.number(code, value);
    SeatedText::new(
        formatted,
        &trebuchet(),
        None,
        usable_width_pt,
        0.0,
        |characters| formats.number_in(code, value, characters),
    )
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
    assert!(seated("0-00", 123.0, 22.0).fills_column);
    // Neither digits nor hashes break, and the box would move them off the
    // whole points that a centred line starts on.
    assert!(!seated("0", 123.0, 18.0).fills_column);
    assert!(!seated("0", -123.0, 22.0).fills_column);
    assert!(!seated("0", 123.0, 13.0).fills_column);
    // Only what is wider than the column needs a clip.
    assert!(seated("0", 15.0, 5.0).fills_column);
    assert!(seated("General", 5.0, 5.0).fills_column);
}

#[test]
fn a_date_without_a_text_fills_the_cell() {
    assert_eq!(pieces("yyyy", -1.0, 60.0), ["##########"]);
    let seat = seated(r#"yyyy_)"#, 1e9, 60.0);
    assert_eq!(seat.trailing_reserve, "");
}

#[test]
fn text_is_left_as_it_is() {
    let text: Formatted = NumberFormats::new(false).text("@", "123456");
    let seat = SeatedText::new(text, &trebuchet(), None, 10.0, 0.0, |_| unreachable!());
    assert_eq!(seat.pieces, ["123456"]);
    // Text wraps where the cell says so.
    assert!(!seat.fills_column);
    assert!(pieces(";;", 5.0, 10.0).is_empty());
}

/// Issue #2549, as Excel for Mac 16.118 printed the values in columns of 12 to
/// 78pt, of which the cell keeps 5pt free.
#[test]
fn a_general_number_is_shortened_to_its_column() {
    const COLUMNS_PT: [f64; 10] = [12.0, 18.0, 24.0, 30.0, 36.0, 42.0, 48.0, 54.0, 66.0, 78.0];
    #[rustfmt::skip]
    let printed: [(f64, [&str; 10]); 12] = [
        (0.333333333333333, ["0", "0", "0.3", "0.33", "0.333", "0.3333", "0.33333", "0.333333", "0.33333333", "0.333333333"]),
        (-0.333333333333333, ["#", "-0", "-0", "-0.3", "-0.33", "-0.333", "-0.3333", "-0.33333", "-0.3333333", "-0.333333333"]),
        (123456789012.0, ["#", "##", "###", "####", "1E+11", "1E+11", "1.2E+11", "1.23E+11", "1.2346E+11", "1.23457E+11"]),
        (1.2345678E-05, ["0", "0", "0", "0", "1E-05", "1E-05", "1.2E-05", "1.23E-05", "1.2346E-05", "1.23457E-05"]),
        (0.00012345678, ["0", "0", "0", "0", "1E-04", "0.0001", "0.00012", "0.000123", "0.00012346", "0.000123457"]),
        (1234.5678, ["#", "##", "###", "1235", "1235", "1234.6", "1234.57", "1234.568", "1234.5678", "1234.5678"]),
        (-1234567.891, ["#", "##", "###", "####", "#####", "-1E+06", "-1E+06", "-1234568", "-1234567.9", "-1234567.891"]),
        (99999.99999999, ["#", "##", "###", "####", "1E+05", "100000", "100000", "100000", "100000", "100000"]),
        (1E+100, ["#", "##", "###", "####", "#####", "1E+100", "1E+100", "1E+100", "1E+100", "1E+100"]),
        (100.0, ["#", "##", "100", "100", "100", "100", "100", "100", "100", "100"]),
        (0.99999, ["1", "1", "1", "1", "1", "1", "0.99999", "0.99999", "0.99999", "0.99999"]),
        (45000.54524, ["#", "##", "###", "####", "45001", "45001", "45000.5", "45000.55", "45000.5452", "45000.54524"]),
    ];
    for (value, texts) in printed {
        for (column_pt, text) in COLUMNS_PT.into_iter().zip(texts) {
            for code in ["General", "@"] {
                let pieces: Vec<String> = pieces(code, value, column_pt - 5.0);
                assert_eq!(pieces, [text], "{code} {value} in {column_pt}pt");
            }
        }
    }
}

/// The literals of the section take their own room, the hidden ones as well.
#[test]
fn the_literals_beside_a_general_number_leave_less_room() {
    // Two parentheses take 4pt each and leave 24pt, four digits.
    assert_eq!(pieces("(General)", 0.123456, 32.0), ["(0.12)"]);
    assert_eq!(pieces("General_)", 0.123456, 28.0), ["0.12"]);
    assert_eq!(pieces("General_)", 12345.0, 28.0), ["####"]);
}

/// The shortest exponent form counts with its own width: `E` and `+` take 6pt
/// here, but `-` only 4pt.
#[test]
fn an_exponent_fits_by_its_own_width() {
    assert_eq!(pieces("General", 1E-100, 34.0), ["1E-100"]);
    assert_eq!(pieces("General", 1E+100, 34.0), ["#####"]);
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

/// An indent leaves the digits of a `General` number alone and only counts
/// against the finished text, whose hashes ignore it again.
#[test]
fn an_indent_does_not_round_a_general_number() {
    let formats = NumberFormats::new(false);
    let indented = |code: &str, value: f64, usable_width_pt: f64| {
        SeatedText::new(
            formats.number(code, value),
            &trebuchet(),
            None,
            usable_width_pt,
            9.0,
            |characters| formats.number_in(code, value, characters),
        )
    };
    let seat = indented("General", 1234.5678, 43.0);
    assert_eq!(seat.pieces, ["#######"]);
    assert_eq!(seat.alignment, Some(Alignment::Center));
    assert!(seat.is_too_wide);
    assert_eq!(indented("General", 1234.5678, 34.0).pieces, ["1235"]);
    assert_eq!(indented("General", 0.25, 15.0).pieces, ["0"]);
    assert_eq!(indented("General", 0.25, 14.0).pieces, ["##"]);
    assert_eq!(indented("0", 1234.0, 33.0).pieces, ["1234"]);
    assert_eq!(indented("0", 1234.0, 32.0).pieces, ["#####"]);
}
