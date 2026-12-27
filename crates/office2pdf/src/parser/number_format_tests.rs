use super::*;

/// What Excel for Mac 16.118 prints, one line for each value: the date system,
/// the format code, the value, and the text. The text ends in `|`, so that its
/// spaces show, and is `#` where Excel has no text for the value.
const EXCEL: &str = include_str!("number_format_excel.tsv");

const BUILT_IN_44: &str = r#"_("$"* #,##0.00_);_("$"* \(#,##0.00\);_("$"* "-"??_);_(@_)"#;

fn number(code: &str, value: f64) -> Formatted {
    NumberFormats::new(false).number(code, value)
}

fn text(code: &str, text: &str) -> Formatted {
    NumberFormats::new(false).text(code, text)
}

#[test]
fn every_measured_value_prints_as_in_excel() {
    let systems: [NumberFormats; 2] = [NumberFormats::new(false), NumberFormats::new(true)];
    let mut count: usize = 0;
    let mut wrong: Vec<String> = Vec::new();
    for line in EXCEL.lines() {
        let fields: Vec<&str> = line.split('\t').collect();
        let [system, code, value, expected] = fields[..] else {
            panic!("a line has four fields: {line}");
        };
        let formats: &NumberFormats = &systems[usize::from(system == "1904")];
        let formatted: Formatted = formats.number(code, value.parse().unwrap());
        let printed: String = match formatted.fit {
            Fit::Unprintable => "#".to_string(),
            _ => format!("{}|", formatted.plain()),
        };
        count += 1;
        if printed != expected {
            wrong.push(format!("{line} but prints {printed}"));
        }
    }
    assert!(count > 4000, "the table is cut short: {count} lines");
    assert!(
        wrong.is_empty(),
        "{} of {count} differ:\n{}",
        wrong.len(),
        wrong[..wrong.len().min(20)].join("\n")
    );
}

/// Excel for Mac turns the marks of the 1904 system's negative dates into a
/// minus sign; the 1900 system has no such dates.
#[test]
fn only_the_1904_system_has_dates_below_zero() {
    let code: &str = "yyyy-mm-dd";
    assert_eq!(number(code, -1.0).fit, Fit::Unprintable);
    assert_eq!(
        NumberFormats::new(true).number(code, -1.0).text,
        "-1904-01-02"
    );
}

#[test]
fn a_format_code_is_read_once() {
    let formats = NumberFormats::new(false);
    formats.number("0.00", 1.0);
    formats.number("0.00", 2.0);
    formats.text("0.00", "x");
    formats.number("0.0", 1.0);
    assert_eq!(formats.codes.borrow().len(), 2);
}

/// A code that Excel does not accept prints as `General`: an open quote, five
/// sections, a digit beside a date.
#[test]
fn a_refused_code_prints_general() {
    for code in [
        "",
        r#"0"open"#,
        "0;0;0;0;0",
        "0 d",
        "0e+0",
        "@0",
        "0;@;@",
        "0\\",
    ] {
        let formatted = number(code, 1234.5);
        assert_eq!(formatted.text, "1234.5", "{code}");
        assert_eq!(formatted.fit, Fit::General, "{code}");
    }
}

/// `[$-F800]` is the long date of the system and `[$-F400]` its long time.
/// Both print as in the United States, whatever code stands behind the tag.
#[test]
fn a_system_date_ignores_its_code() {
    for (code, value, expected) in [
        (
            r"[$-F800]dddd\,\ mmmm\ dd\,\ yyyy",
            40242.0,
            "Friday, March 5, 2010",
        ),
        ("[$-x-sysdate]yyyy", 40242.0, "Friday, March 5, 2010"),
        ("[$-F400]hh:mm", 0.545243, "1:05:09 PM"),
        ("[$-x-systime]hh:mm", 0.545243, "1:05:09 PM"),
    ] {
        assert_eq!(number(code, value).text, expected, "{code}");
    }
}

#[test]
fn a_skipped_width_is_kept_beside_the_text() {
    let positive = number(BUILT_IN_44, 1234.5);
    assert_eq!(positive.text, "$1,234.50");
    assert_eq!(positive.leading_reserve, "(");
    assert_eq!(positive.trailing_reserve, ")");
    assert_eq!(
        positive.fill,
        Some(RepeatFill {
            offset: 1,
            character: ' '
        })
    );
    let negative = number(BUILT_IN_44, -1234.5);
    assert_eq!(negative.text, "$(1,234.50)");
    assert_eq!(negative.trailing_reserve, "");
    // The character is any, and a space stands for it between other text.
    assert_eq!(number("#,##0_-", 5.0).trailing_reserve, "-");
    assert_eq!(number(r#"0"a"_W"b""#, 5.0).text, "5a b");
    // A `?` without a digit is as wide as one, so that the points of a column
    // stand below each other.
    let blanks = number("???.??", 5.5);
    assert_eq!(blanks.text, "5.5");
    assert_eq!(blanks.leading_reserve, "00");
    assert_eq!(blanks.trailing_reserve, "0");
    assert_eq!(number("# ??/??", 5.0).trailing_reserve, " 00/00");
    // A quoted, escaped or repeated underscore is none.
    for code in [r#"0"_)""#, r"0\_\)", "0*_"] {
        assert_eq!(number(code, 5.0).trailing_reserve, "", "{code}");
    }
}

#[test]
fn the_selected_section_names_the_colour() {
    let red = Some(SectionInk::Named(255, 0, 0));
    // Built-in 8, and a code with a currency tag before the colour.
    let currency = r##""$"#,##0.00_);[Red]\("$"#,##0.00\)"##;
    for (code, value, ink) in [
        (currency, -123.0, red),
        (currency, 123.0, None),
        ("[$$-409]#,##0.00;[$$-409][Red]-#,##0.00", -123.0, red),
        // A name in quotes or behind a backslash is text, and `_[` takes the
        // bracket for itself.
        (r#"0.00;"[Red]"0.00"#, -123.0, None),
        (r"0.00;\[R\e\d\]0.00", -123.0, None),
        ("[>100][Red]0.00;0.00", 200.0, red),
        ("[>100][Red]0.00;0.00", 50.0, None),
        ("[Red]General", 5.0, red),
        ("[color 10]0.00", 5.0, Some(SectionInk::Palette(10))),
        ("[Color0]0.00", 5.0, None),
        ("[Color57]0.00", 5.0, None),
        // The section for text does not colour a number.
        ("[Red]@", 5.0, None),
    ] {
        assert_eq!(number(code, value).ink, ink, "{code} of {value}");
    }
    assert_eq!(text("[Red]@", "abc").ink, red);
    assert_eq!(text("0;0;0;[Red]@", "abc").ink, red);
    assert_eq!(text("[Red]0", "abc").ink, None);
}

#[test]
fn text_takes_the_section_with_an_at_sign_or_the_fourth() {
    for (code, expected) in [
        ("@", "abc"),
        (r#""x"@"y"@"#, "xabcyabc"),
        (r#"0;0;0;"y""#, "y"),
        (";;;", ""),
        (";;", "abc"),
        ("0.00", "abc"),
        ("General", "abc"),
        (r#"0;"x"@"#, "xabc"),
    ] {
        assert_eq!(text(code, "abc").text, expected, "{code}");
        assert_eq!(text(code, "abc").fit, Fit::Text, "{code}");
    }
    let reserved = text(BUILT_IN_44, "abc");
    assert_eq!(reserved.leading_reserve, "(");
    assert_eq!(reserved.trailing_reserve, ")");
}

/// A `General` number gives up digits for a narrow column, also under a code
/// for text.
#[test]
fn the_fit_follows_the_kind_of_the_section() {
    for (code, value, fit) in [
        ("General", 1.5, Fit::General),
        ("0.00;General", -1.5, Fit::General),
        (r#"General" kg""#, 1.5, Fit::General),
        ("@", 1.5, Fit::General),
        ("0", 1.5, Fit::Fixed),
        ("yyyy", 1.5, Fit::Fixed),
        ("yyyy", 1e9, Fit::Unprintable),
        ("yyyy", -1.0, Fit::Unprintable),
        ("[<1]0;[>5]0", 3.0, Fit::Unprintable),
    ] {
        assert_eq!(number(code, value).fit, fit, "{code} of {value}");
    }
}

/// No value and no code may stop a conversion.
#[test]
fn extreme_numbers_print_without_a_panic() {
    let codes = EXCEL.lines().filter_map(|line| line.split('\t').nth(1));
    let formats: [NumberFormats; 2] = [NumberFormats::new(false), NumberFormats::new(true)];
    let mut previous: &str = "";
    for code in codes {
        if code == previous {
            continue;
        }
        previous = code;
        for value in [
            0.0,
            -0.0,
            f64::MAX,
            f64::MIN,
            f64::MIN_POSITIVE,
            5e-324,
            1e15,
            -1e300,
            2_958_465.999_999_9,
            f64::NAN,
            f64::INFINITY,
        ] {
            for formats in &formats {
                formats.number(code, value);
            }
        }
    }
    for code in [
        "\u{e9}",
        "[",
        "[]",
        "[$]",
        "[$-]",
        "[h",
        "[hé]0",
        "*",
        "_\u{1F600}0",
        "\"é\"0",
        "[DBNumé]0",
        "[dbnu]0",
        "0.,",
        ".",
        "%",
        "/",
        "0/",
        "/0",
        "0E+",
        "E+0",
    ] {
        formats[0].number(code, 12.5);
        formats[0].text(code, "é");
    }
}
