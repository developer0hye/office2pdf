//! OMML (Office Math Markup Language) to Typst math notation converter.
//!
//! Parses OMML XML elements (m:oMath, m:oMathPara) from DOCX documents
//! and converts them to Typst math notation strings.

mod linear;
mod text;
mod unicode;

use crate::parser::xml_util::OOXML_XML_VERSION;
use quick_xml::Reader;
use quick_xml::events::Event;
use typst::utils::default_math_class;

use super::xml_util;

pub(crate) use linear::omml_to_text;
use text::{LetterStyle, map_equation_array_text, map_math_text, quote_spaces};

// Re-export for test access via `use super::*`
#[cfg(test)]
use unicode::unicode_to_typst;

/// Convert an OMML XML fragment to Typst math notation.
///
/// The input should be the inner content of an `<m:oMath>` element.
/// Returns the Typst math notation string (without `$` delimiters). It holds
/// [`ARRAY_LINE_STYLE`] wherever it depends on the style the equation is set in,
/// and the caller has to replace each with that style's name.
pub(crate) fn omml_to_typst(xml: &str) -> String {
    let wrapped = format!(
        "<root xmlns:m=\"http://schemas.openxmlformats.org/officeDocument/2006/math\">{xml}</root>"
    );
    let mut reader = Reader::from_str(&wrapped);
    // `<m:e/>` is an operand like `<m:e></m:e>`: a matrix cell or an equation
    // of an array keeps its place when it is empty.
    reader.config_mut().expand_empty_elements = true;
    let mut result = String::new();

    // Skip the <root> wrapper start
    loop {
        match reader.read_event() {
            Ok(Event::Start(ref e)) if e.local_name().as_ref() == b"root" => break,
            Ok(Event::Eof) => return String::new(),
            Err(_) => return String::new(),
            _ => {}
        }
    }

    parse_omml_children(&mut reader, &mut result, b"root", map_math_text);
    result.trim().to_string()
}

/// Recursively parse OMML children and append Typst math notation. `map_text`
/// turns the text of the runs directly inside into Typst.
fn parse_omml_children(
    reader: &mut Reader<&[u8]>,
    out: &mut String,
    end_tag: &[u8],
    map_text: fn(&str, LetterStyle) -> String,
) {
    loop {
        match reader.read_event() {
            Ok(Event::Start(ref e)) => {
                let local = e.local_name();
                let name = local.as_ref();
                match name {
                    // Elements that produce multi-char identifiers at the start
                    // need a separator to prevent concatenation (e.g., n + op(...) → "nop(")
                    b"f" => {
                        ensure_math_separator(out);
                        parse_fraction(reader, out);
                    }
                    b"rad" => {
                        ensure_math_separator(out);
                        parse_radical(reader, out);
                    }
                    b"nary" => {
                        ensure_math_separator(out);
                        parse_nary(reader, out);
                    }
                    b"func" => {
                        ensure_math_separator(out);
                        parse_function(reader, out);
                    }
                    b"acc" => {
                        ensure_math_separator(out);
                        parse_accent(reader, out);
                    }
                    b"bar" => {
                        ensure_math_separator(out);
                        parse_bar(reader, out);
                    }
                    b"m" => {
                        ensure_math_separator(out);
                        parse_matrix(reader, out);
                    }
                    b"eqArr" => {
                        ensure_math_separator(out);
                        parse_eq_array(reader, out);
                    }
                    b"limLow" => {
                        ensure_math_separator(out);
                        parse_lim_low(reader, out);
                    }
                    b"limUpp" => {
                        ensure_math_separator(out);
                        parse_lim_upp(reader, out);
                    }
                    // Script elements can concatenate base chars with preceding output
                    b"sSup" => {
                        ensure_math_separator(out);
                        parse_superscript(reader, out);
                    }
                    b"sSub" => {
                        ensure_math_separator(out);
                        parse_subscript(reader, out);
                    }
                    b"sSubSup" => {
                        ensure_math_separator(out);
                        parse_sub_superscript(reader, out);
                    }
                    b"groupChr" => {
                        ensure_math_separator(out);
                        parse_group_chr(reader, out);
                    }
                    b"sPre" => {
                        ensure_math_separator(out);
                        parse_left_scripts(reader, out);
                    }
                    b"box" => {
                        ensure_math_separator(out);
                        parse_box(reader, out);
                    }
                    b"borderBox" => {
                        ensure_math_separator(out);
                        parse_border_box(reader, out);
                    }
                    b"phant" => {
                        ensure_math_separator(out);
                        parse_phantom(reader, out);
                    }
                    b"d" => parse_delimiter(reader, out),
                    b"r" => parse_math_run(reader, out, map_text),
                    name if holds_equation_parts(name) => {
                        parse_omml_children(reader, out, name, map_text);
                    }
                    name if name.ends_with(b"Pr") => xml_util::skip_element(reader, name),
                    name => {
                        tracing::debug!(
                            element = %String::from_utf8_lossy(name),
                            "element of an equation is not read"
                        );
                        xml_util::skip_element(reader, name);
                    }
                }
            }
            Ok(Event::End(ref e)) => {
                if e.local_name().as_ref() == end_tag {
                    return;
                }
            }
            Ok(Event::Eof) => return,
            Err(_) => return,
            _ => {}
        }
    }
}

/// Whether the element is only a wrapper: its parts stand in the equation as if
/// it were not there. The `w:` elements come between the parts of an equation as
/// they do between the runs of a paragraph. Those around deleted text and at the
/// place text was moved from (`w:del`, `w:moveFrom`) are not among them.
fn holds_equation_parts(local_name: &[u8]) -> bool {
    matches!(
        local_name,
        b"oMath"
            | b"oMathPara"
            | b"ins"
            | b"moveTo"
            | b"sdt"
            | b"sdtContent"
            | b"smartTag"
            | b"customXml"
            | b"hyperlink"
            | b"fldSimple"
            | b"dir"
            | b"bdo"
    )
}

/// Add a space separator if `out` ends with an alphanumeric character,
/// preventing identifier concatenation across OMML elements.
fn ensure_math_separator(out: &mut String) {
    if out.chars().last().is_some_and(|c| c.is_alphanumeric()) {
        out.push(' ');
    }
}

/// The blank Word leaves for an operand nobody filled in: the size of the dotted
/// square it shows on screen, U+2B1A of Cambria Math (1882 wide and 1593 high of
/// 2048 units).
///
/// Typst rejects `x^`, `frac(x, )` and `hat()`, and one invalid equation fails
/// the whole document, so every operand Typst needs goes through [`operand`].
/// An empty n-ary limit or radical degree is left out instead. The function
/// around the box ends the code expression, so that nothing written next to it
/// is read as part of it.
const EMPTY_OPERAND: &str = "upright(#box(width: 0.919em, height: 0.778em))";

/// Stands for the Typst function that sets a line of an equation array, a cell of
/// a matrix, or the content of a frame or of a phantom without width at the size of
/// the line it stands in: `display` or `inline`. Quoted, it is that function's name,
/// by which a fraction without a bar chooses its gap. Only the paragraph shows
/// which (issue #2859).
pub(crate) const ARRAY_LINE_STYLE: char = '\u{FDD2}';

/// The line box of Cambria, above and below the baseline in em. Word gives it to
/// every equation in a line, whatever the text around is set in (issue #2859), and
/// sets the rows of an equation array or a matrix at least that far apart. The top
/// of the first row and the bottom of the last are those of their characters (see
/// [`stacked_lines`]).
pub(crate) const EQUATION_LINE_ASCENT_EM: f64 = 0.9502;
pub(crate) const EQUATION_LINE_DESCENT_EM: f64 = 0.2222;

/// The `MathLeading` of Cambria Math, which Word keeps free above every equation in a
/// line. Most are low enough to have it within the line box.
pub(crate) const EQUATION_LEADING_EM: f64 = 300.0 / 2048.0;

/// `typst`, or the blank for an operand that holds nothing.
fn operand(typst: &str) -> &str {
    if typst.is_empty() {
        EMPTY_OPERAND
    } else {
        typst
    }
}

/// The Typst math of one operand, empty when it holds nothing.
fn parse_sub_element(reader: &mut Reader<&[u8]>, end_tag: &[u8]) -> String {
    let mut out = String::new();
    parse_omml_children(reader, &mut out, end_tag, map_math_text);
    out.trim().to_string()
}

fn parse_fraction(reader: &mut Reader<&[u8]>, out: &mut String) {
    let mut kind = FractionKind::Bar;
    let mut num = String::new();
    let mut den = String::new();

    loop {
        match reader.read_event() {
            Ok(Event::Start(ref e)) => match e.local_name().as_ref() {
                b"num" => num = parse_sub_element(reader, b"num"),
                b"den" => den = parse_sub_element(reader, b"den"),
                b"fPr" => kind = parse_fraction_props(reader),
                other => xml_util::skip_element(reader, other),
            },
            Ok(Event::End(ref e)) if e.local_name().as_ref() == b"f" => break,
            Ok(Event::Eof) | Err(_) => break,
            _ => {}
        }
    }

    let parts: String = format!("{}, {}", operand(&num), operand(&den));
    out.push_str(&match kind {
        FractionKind::Bar => format!("frac({parts})"),
        FractionKind::Linear => format!("frac({parts}, style: \"horizontal\")"),
        FractionKind::Skewed => format!("frac({parts}, style: \"skewed\")"),
        // Typst has no fraction without a bar but `binom`, which adds brackets. A
        // vector sets its two cells as small as a fraction does. The gaps put the
        // baselines as far apart as Word does, in a displayed equation and in a line.
        FractionKind::NoBar => format!(
            "vec(delim: #none, gap: #(if \"{ARRAY_LINE_STYLE}\" == \"display\" {{ 0.514em }} else {{ 0.153em }}), {parts})"
        ),
    });
}

/// How the two parts of an `m:f` stand to each other.
enum FractionKind {
    /// One above the other with a bar between them.
    Bar,
    /// One above the other, as in a binomial coefficient.
    NoBar,
    /// Side by side on the line, with a slash between them.
    Linear,
    /// The first raised and the second lowered, with a slash between them.
    Skewed,
}

fn parse_fraction_props(reader: &mut Reader<&[u8]>) -> FractionKind {
    let mut kind = FractionKind::Bar;
    loop {
        match reader.read_event() {
            Ok(Event::Start(ref e)) | Ok(Event::Empty(ref e)) => {
                if e.local_name().as_ref() == b"type" {
                    kind = match xml_util::get_attr_str(e, b"val").as_deref() {
                        Some("noBar") => FractionKind::NoBar,
                        Some("lin") => FractionKind::Linear,
                        Some("skw") => FractionKind::Skewed,
                        _ => FractionKind::Bar,
                    };
                }
            }
            Ok(Event::End(ref e)) if e.local_name().as_ref() == b"fPr" => return kind,
            Ok(Event::Eof) | Err(_) => return kind,
            _ => {}
        }
    }
}

fn parse_superscript(reader: &mut Reader<&[u8]>, out: &mut String) {
    let mut base = String::new();
    let mut sup = String::new();

    loop {
        match reader.read_event() {
            Ok(Event::Start(ref e)) => match e.local_name().as_ref() {
                b"e" => base = parse_sub_element(reader, b"e"),
                b"sup" => sup = parse_sub_element(reader, b"sup"),
                b"sSupPr" => xml_util::skip_element(reader, b"sSupPr"),
                other => xml_util::skip_element(reader, other),
            },
            Ok(Event::End(ref e)) if e.local_name().as_ref() == b"sSup" => break,
            Ok(Event::Eof) | Err(_) => break,
            _ => {}
        }
    }

    out.push_str(&scripted_base(operand(&base)));
    let _ = std::fmt::Write::write_fmt(out, format_args!("^{}", wrap_if_needed(operand(&sup))));
}

fn parse_subscript(reader: &mut Reader<&[u8]>, out: &mut String) {
    let mut base = String::new();
    let mut sub = String::new();

    loop {
        match reader.read_event() {
            Ok(Event::Start(ref e)) => match e.local_name().as_ref() {
                b"e" => base = parse_sub_element(reader, b"e"),
                b"sub" => sub = parse_sub_element(reader, b"sub"),
                b"sSubPr" => xml_util::skip_element(reader, b"sSubPr"),
                other => xml_util::skip_element(reader, other),
            },
            Ok(Event::End(ref e)) if e.local_name().as_ref() == b"sSub" => break,
            Ok(Event::Eof) | Err(_) => break,
            _ => {}
        }
    }

    out.push_str(&scripted_base(operand(&base)));
    let _ = std::fmt::Write::write_fmt(out, format_args!("_{}", wrap_if_needed(operand(&sub))));
}

fn parse_sub_superscript(reader: &mut Reader<&[u8]>, out: &mut String) {
    let mut base = String::new();
    let mut sub = String::new();
    let mut sup = String::new();

    loop {
        match reader.read_event() {
            Ok(Event::Start(ref e)) => match e.local_name().as_ref() {
                b"e" => base = parse_sub_element(reader, b"e"),
                b"sub" => sub = parse_sub_element(reader, b"sub"),
                b"sup" => sup = parse_sub_element(reader, b"sup"),
                b"sSubSupPr" => xml_util::skip_element(reader, b"sSubSupPr"),
                other => xml_util::skip_element(reader, other),
            },
            Ok(Event::End(ref e)) if e.local_name().as_ref() == b"sSubSup" => break,
            Ok(Event::Eof) | Err(_) => break,
            _ => {}
        }
    }

    out.push_str(&scripted_base(operand(&base)));
    let _ = std::fmt::Write::write_fmt(
        out,
        format_args!(
            "_{}^{}",
            wrap_if_needed(operand(&sub)),
            wrap_if_needed(operand(&sup))
        ),
    );
}

/// `m:sPre`: a subscript and a superscript to the left of the base.
fn parse_left_scripts(reader: &mut Reader<&[u8]>, out: &mut String) {
    let mut base = String::new();
    let mut sub = String::new();
    let mut sup = String::new();

    loop {
        match reader.read_event() {
            Ok(Event::Start(ref e)) => match e.local_name().as_ref() {
                b"e" => base = parse_sub_element(reader, b"e"),
                b"sub" => sub = parse_sub_element(reader, b"sub"),
                b"sup" => sup = parse_sub_element(reader, b"sup"),
                other => xml_util::skip_element(reader, other),
            },
            Ok(Event::End(ref e)) if e.local_name().as_ref() == b"sPre" => break,
            Ok(Event::Eof) | Err(_) => break,
            _ => {}
        }
    }

    let _ = std::fmt::Write::write_fmt(
        out,
        format_args!(
            "attach({}, bl: {}, tl: {})",
            operand(&base),
            operand(&sub),
            operand(&sup)
        ),
    );
}

/// `m:box`: content that Word can keep on one line or space as an operator,
/// which is not modelled.
fn parse_box(reader: &mut Reader<&[u8]>, out: &mut String) {
    let mut content = String::new();

    loop {
        match reader.read_event() {
            Ok(Event::Start(ref e)) => match e.local_name().as_ref() {
                b"e" => content = parse_sub_element(reader, b"e"),
                other => xml_util::skip_element(reader, other),
            },
            Ok(Event::End(ref e)) if e.local_name().as_ref() == b"box" => break,
            Ok(Event::Eof) | Err(_) => break,
            _ => {}
        }
    }
    out.push_str(operand(&content));
}

/// What an `m:borderBox` draws around and across its content.
#[derive(Default)]
struct BorderBoxLines {
    hide_top: bool,
    hide_bottom: bool,
    hide_left: bool,
    hide_right: bool,
    strike_horizontal: bool,
    strike_vertical: bool,
    strike_rising: bool,
    strike_falling: bool,
}

/// How thick Word draws the lines of a border box, in em: as thick as the bar of
/// a fraction in Cambria Math.
const BORDER_BOX_LINE_EM: f64 = 0.065;
/// How far the middle of a line of a border box is from the content, in em. Word
/// leaves 0.165em between the two, and nothing on a side without a line.
const BORDER_BOX_INSET_EM: f64 = 0.2;

fn parse_border_box(reader: &mut Reader<&[u8]>, out: &mut String) {
    let mut lines = BorderBoxLines::default();
    let mut content = String::new();

    loop {
        match reader.read_event() {
            Ok(Event::Start(ref e)) => match e.local_name().as_ref() {
                b"borderBoxPr" => lines = parse_border_box_props(reader),
                b"e" => content = parse_sub_element(reader, b"e"),
                other => xml_util::skip_element(reader, other),
            },
            Ok(Event::End(ref e)) if e.local_name().as_ref() == b"borderBox" => break,
            Ok(Event::Eof) | Err(_) => break,
            _ => {}
        }
    }
    out.push_str(&border_box(&lines, operand(&content)));
}

/// `content` in the frame of an `m:borderBox`.
fn border_box(lines: &BorderBoxLines, content: &str) -> String {
    let drawn_sides = |length_em: f64| -> String {
        let sides: Vec<String> = [
            ("top", lines.hide_top),
            ("bottom", lines.hide_bottom),
            ("left", lines.hide_left),
            ("right", lines.hide_right),
        ]
        .iter()
        .filter(|(_, is_hidden)| !is_hidden)
        .map(|(side, _)| format!("{side}: {length_em}em"))
        .collect();
        // Typst writes a dictionary without entries as `(:)`.
        if sides.is_empty() {
            "(:)".to_string()
        } else {
            format!("({})", sides.join(", "))
        }
    };
    let stroke: String = drawn_sides(BORDER_BOX_LINE_EM);
    let inset: String = drawn_sides(BORDER_BOX_INSET_EM);
    // The frame stands around the ink of the content, not around a line of text.
    let body: String = format!(
        "{{ set par(leading: 0pt); set text(top-edge: \"bounds\", bottom-edge: \"bounds\"); ${ARRAY_LINE_STYLE}({content})$ }}"
    );
    let strikes: String = [
        (
            lines.strike_horizontal,
            "(0pt, height / 2), end: (width, height / 2)",
        ),
        (
            lines.strike_vertical,
            "(width / 2, 0pt), end: (width / 2, height)",
        ),
        (lines.strike_rising, "(0pt, height), end: (width, 0pt)"),
        (lines.strike_falling, "(0pt, 0pt), end: (width, height)"),
    ]
    .iter()
    .filter(|(is_drawn, _)| *is_drawn)
    .map(|(_, ends)| format!("place(line(stroke: {BORDER_BOX_LINE_EM}em, start: {ends})); "))
    .collect();
    if strikes.is_empty() {
        return format!("class(\"normal\", #box(stroke: {stroke}, inset: {inset}, {body}))");
    }
    format!(
        "class(\"normal\", #context {{ let framed = box(inset: {inset}, {body}); let (width, height) = measure(framed); box(stroke: {stroke}, {{ {strikes}framed }}) }})"
    )
}

fn parse_border_box_props(reader: &mut Reader<&[u8]>) -> BorderBoxLines {
    let mut lines = BorderBoxLines::default();
    loop {
        match reader.read_event() {
            Ok(Event::Start(ref e)) | Ok(Event::Empty(ref e)) => {
                let is_set: bool = is_switched_on(e);
                match e.local_name().as_ref() {
                    b"hideTop" => lines.hide_top = is_set,
                    b"hideBot" => lines.hide_bottom = is_set,
                    b"hideLeft" => lines.hide_left = is_set,
                    b"hideRight" => lines.hide_right = is_set,
                    b"strikeH" => lines.strike_horizontal = is_set,
                    b"strikeV" => lines.strike_vertical = is_set,
                    b"strikeBLTR" => lines.strike_rising = is_set,
                    b"strikeTLBR" => lines.strike_falling = is_set,
                    _ => {}
                }
            }
            Ok(Event::End(ref e)) if e.local_name().as_ref() == b"borderBoxPr" => return lines,
            Ok(Event::Eof) | Err(_) => return lines,
            _ => {}
        }
    }
}

/// Whether an on/off element of an equation is on, which it is without a value.
fn is_switched_on(element: &quick_xml::events::BytesStart<'_>) -> bool {
    xml_util::get_attr_str(element, b"val")
        .is_none_or(|value| matches!(value.as_str(), "1" | "true" | "on"))
}

/// `m:phant`: content that only keeps its place, or that is drawn but takes no
/// width.
///
/// `m:zeroAsc` and `m:zeroDesc`, which take the height of the content from the
/// line, and `m:transp` are not modelled.
fn parse_phantom(reader: &mut Reader<&[u8]>, out: &mut String) {
    let mut is_shown: bool = true;
    let mut has_no_width: bool = false;
    let mut content = String::new();

    loop {
        match reader.read_event() {
            Ok(Event::Start(ref e)) => match e.local_name().as_ref() {
                b"phantPr" => {}
                b"show" => is_shown = is_switched_on(e),
                b"zeroWid" => has_no_width = is_switched_on(e),
                b"e" => content = parse_sub_element(reader, b"e"),
                other => xml_util::skip_element(reader, other),
            },
            Ok(Event::End(ref e)) if e.local_name().as_ref() == b"phant" => break,
            Ok(Event::Eof) | Err(_) => break,
            _ => {}
        }
    }

    let mut drawn: String = operand(&content).to_string();
    if !is_shown {
        drawn = format!("class(\"normal\", #hide(${drawn}$))");
    }
    if has_no_width {
        drawn = format!("class(\"normal\", #box(width: 0pt, ${ARRAY_LINE_STYLE}({drawn})$))");
    }
    out.push_str(&drawn);
}

fn parse_radical(reader: &mut Reader<&[u8]>, out: &mut String) {
    let mut deg = String::new();
    let mut content = String::new();
    let mut deg_hide = false;

    loop {
        match reader.read_event() {
            Ok(Event::Start(ref e)) => match e.local_name().as_ref() {
                b"radPr" => deg_hide = parse_radical_props(reader),
                b"deg" => deg = parse_sub_element(reader, b"deg"),
                b"e" => content = parse_sub_element(reader, b"e"),
                other => xml_util::skip_element(reader, other),
            },
            Ok(Event::End(ref e)) if e.local_name().as_ref() == b"rad" => break,
            Ok(Event::Eof) | Err(_) => break,
            _ => {}
        }
    }

    let radicand: &str = operand(&content);
    if deg_hide || deg.is_empty() {
        let _ = std::fmt::Write::write_fmt(out, format_args!("sqrt({radicand})"));
    } else {
        let _ = std::fmt::Write::write_fmt(out, format_args!("root({deg}, {radicand})"));
    }
}

fn parse_radical_props(reader: &mut Reader<&[u8]>) -> bool {
    let mut deg_hide = false;
    loop {
        match reader.read_event() {
            Ok(Event::Start(ref e)) | Ok(Event::Empty(ref e)) => {
                if e.local_name().as_ref() == b"degHide" {
                    for attr in e.attributes().flatten() {
                        if attr.key.local_name().as_ref() == b"val"
                            && let Ok(v) = attr.normalized_value(OOXML_XML_VERSION)
                        {
                            deg_hide = v == "1" || v == "true" || v == "on";
                        }
                    }
                }
            }
            Ok(Event::End(ref e)) if e.local_name().as_ref() == b"radPr" => break,
            Ok(Event::Eof) | Err(_) => break,
            _ => {}
        }
    }
    deg_hide
}

fn parse_delimiter(reader: &mut Reader<&[u8]>, out: &mut String) {
    let mut signs = DelimiterSigns {
        begin: "(".to_string(),
        separator: "|".to_string(),
        end: ")".to_string(),
    };
    let mut elements: Vec<String> = Vec::new();

    loop {
        match reader.read_event() {
            Ok(Event::Start(ref e)) => match e.local_name().as_ref() {
                b"dPr" => parse_delimiter_props(reader, &mut signs),
                b"e" => elements.push(parse_sub_element(reader, b"e")),
                other => xml_util::skip_element(reader, other),
            },
            Ok(Event::End(ref e)) if e.local_name().as_ref() == b"d" => break,
            Ok(Event::Eof) | Err(_) => break,
            _ => {}
        }
    }

    let begin: String = map_delimiter(&signs.begin);
    let end: String = map_delimiter(&signs.end);
    let separator: String = map_separator(&signs.separator);
    let mut content = String::new();
    for (index, element) in elements.iter().enumerate() {
        if index > 0 {
            push_math(&mut content, &separator);
        }
        push_math(&mut content, operand(element));
    }
    ensure_math_separator(out);
    if begin.is_empty() && end.is_empty() && elements.len() < 2 {
        out.push_str(&content);
        return;
    }
    // Word lets any two characters stand around the content, `[a;b[` included,
    // and grows them with it. `lr` does the same with escaped ones, while plain
    // ones would open and close Typst's own groups. It grows the first and the
    // last sign inside, so where Word draws no bracket an empty box keeps it
    // from growing a bracket of the content.
    let or_nothing = |sign: String, class: &str| {
        if sign.is_empty() {
            format!("class(\"{class}\", #box())")
        } else {
            sign
        }
    };
    let mut delimited: String = or_nothing(begin, "opening");
    push_math(&mut delimited, &content);
    push_math(&mut delimited, &or_nothing(end, "closing"));
    let _ = std::fmt::Write::write_fmt(
        out,
        format_args!("lr(size: #({BRACKET_SIZE}), {delimited})"),
    );
}

/// How much of the height of the content a bracket covers at least, the content taken
/// to reach as far above the axis of the line as below it. Word draws the smallest
/// bracket of the font that covers it: measured with brackets that cover 0.823 of it
/// or more, while one that would cover 0.821 is passed over (issue #2860).
///
/// Typst accepts a bracket 0.1em shorter than the size it is asked for.
const BRACKET_SIZE: &str = "82.2% + 0.1em";

/// The characters an `m:d` puts around and between its operands, each empty
/// where Word draws none.
struct DelimiterSigns {
    begin: String,
    separator: String,
    end: String,
}

/// Append `typst` to `out` without joining two names or numbers into one.
fn push_math(out: &mut String, typst: &str) {
    if typst.starts_with(char::is_alphanumeric) {
        ensure_math_separator(out);
    }
    out.push_str(typst);
}

/// The bracket `chr` names. A document can put any character there, and one
/// that is no bracket is text, as in a run.
fn map_delimiter(chr: &str) -> String {
    match chr {
        "||" | "\u{2225}" => "\u{2016}".to_string(),
        "<" | "\u{2329}" | "\u{3008}" => "\\\u{27E8}".to_string(),
        ">" | "\u{232A}" | "\u{3009}" => "\\\u{27E9}".to_string(),
        _ => map_math_text(chr, LetterStyle::default()),
    }
}

/// What stands between two operands of an `m:d`: a comma or another punctuation
/// mark as in text, or a sign as high as the brackets, without space around it as
/// Word sets a bar.
fn map_separator(chr: &str) -> String {
    let is_punctuation: bool = chr
        .chars()
        .all(|ch| default_math_class(ch) == default_math_class(','));
    if is_punctuation {
        map_math_text(chr, LetterStyle::default())
    } else {
        format!("class(\"normal\", mid({}))", map_delimiter(chr))
    }
}

fn parse_delimiter_props(reader: &mut Reader<&[u8]>, signs: &mut DelimiterSigns) {
    loop {
        match reader.read_event() {
            Ok(Event::Start(ref e)) | Ok(Event::Empty(ref e)) => {
                let sign: &mut String = match e.local_name().as_ref() {
                    b"begChr" => &mut signs.begin,
                    b"sepChr" => &mut signs.separator,
                    b"endChr" => &mut signs.end,
                    _ => continue,
                };
                if let Some(value) = xml_util::get_attr_str(e, b"val") {
                    *sign = value;
                }
            }
            Ok(Event::End(ref e)) if e.local_name().as_ref() == b"dPr" => break,
            Ok(Event::Eof) | Err(_) => break,
            _ => {}
        }
    }
}

/// The parts of `m:rPr` and `w:rPr` that say how the characters of a run are set.
#[derive(Default)]
struct RunProperties {
    alphabet: Option<&'static str>,
    style: String,
    is_text: bool,
    is_word_bold: bool,
    is_word_italic: bool,
    color: Option<[u8; 3]>,
    size_pt: Option<f64>,
}

impl RunProperties {
    /// Read one of the two elements. Neither has a child that the other one has too.
    fn read(&mut self, reader: &mut Reader<&[u8]>) {
        loop {
            match reader.read_event() {
                Ok(Event::Start(ref e)) => match e.local_name().as_ref() {
                    b"scr" => {
                        self.alphabet = match xml_util::get_attr_str(e, b"val").as_deref() {
                            Some("double-struck") => Some("bb"),
                            Some("script") => Some("cal"),
                            Some("fraktur") => Some("frak"),
                            Some("sans-serif") => Some("sans"),
                            Some("monospace") => Some("mono"),
                            _ => None,
                        };
                    }
                    b"sty" => self.style = xml_util::get_attr_str(e, b"val").unwrap_or_default(),
                    b"nor" => self.is_text = is_switched_on(e),
                    b"b" => self.is_word_bold = is_switched_on(e),
                    b"i" => self.is_word_italic = is_switched_on(e),
                    b"color" => {
                        self.color = xml_util::get_attr_str(e, b"val")
                            .and_then(|value| xml_util::parse_hex_color(&value))
                            .map(|color| [color.r, color.g, color.b]);
                    }
                    b"sz" => {
                        self.size_pt = xml_util::get_attr_str(e, b"val")
                            .and_then(|value| value.parse::<f64>().ok())
                            .map(|half_points| half_points / 2.0);
                    }
                    // It holds the `w:rPr` from before a tracked change.
                    b"rPrChange" => xml_util::skip_element(reader, b"rPrChange"),
                    _ => {}
                },
                Ok(Event::End(ref e)) if e.local_name().as_ref() == b"rPr" => return,
                Ok(Event::Eof) | Err(_) => return,
                _ => {}
            }
        }
    }

    /// Word sets math as `m:sty` says and ordinary text as `w:rPr` does.
    fn letter_style(&self) -> LetterStyle {
        if self.is_text {
            return LetterStyle {
                alphabet: None,
                is_upright: !self.is_word_italic,
                is_bold: self.is_word_bold,
                is_text: true,
                color: self.color,
                size_pt: self.size_pt,
            };
        }
        LetterStyle {
            alphabet: self.alphabet,
            is_upright: matches!(self.style.as_str(), "p" | "b"),
            is_bold: matches!(self.style.as_str(), "b" | "bi"),
            is_text: false,
            color: self.color,
            size_pt: self.size_pt,
        }
    }
}

fn parse_math_run(
    reader: &mut Reader<&[u8]>,
    out: &mut String,
    map_text: fn(&str, LetterStyle) -> String,
) {
    let mut in_text = false;
    let mut text_buf = String::new();
    let mut properties = RunProperties::default();

    loop {
        match reader.read_event() {
            Ok(Event::Start(ref e)) => match e.local_name().as_ref() {
                b"t" => in_text = true,
                b"rPr" => properties.read(reader),
                _ => {}
            },
            Ok(Event::Text(ref t)) if in_text => {
                if let Ok(s) = t.xml_content(OOXML_XML_VERSION) {
                    text_buf.push_str(s.as_ref());
                }
            }
            Ok(Event::GeneralRef(ref reference)) if in_text => {
                if let Some(character) = xml_util::decode_general_ref(reference) {
                    text_buf.push_str(&character);
                }
            }
            Ok(Event::End(ref e)) => match e.local_name().as_ref() {
                b"t" => in_text = false,
                b"r" => break,
                _ => {}
            },
            Ok(Event::Eof) | Err(_) => break,
            _ => {}
        }
    }

    if !text_buf.is_empty() {
        let mut mapped = map_text(&text_buf, properties.letter_style());
        // Every quoted text a run starts with is made of its typed spaces.
        if let Some((spaces, rest)) = mapped
            .strip_prefix('"')
            .and_then(|quoted| quoted.split_once('"'))
        {
            mapped = quote_spaces(out, spaces) + rest;
            // A separator next to quoted text would be set as one more space.
            out.truncate(out.trim_end_matches(' ').len());
        }
        // Prevent concatenation with preceding content
        if !mapped.is_empty()
            && out.chars().last().is_some_and(|c| c.is_alphanumeric())
            && mapped.chars().next().is_some_and(|c| c.is_alphanumeric())
        {
            out.push(' ');
        }
        out.push_str(&mapped);
        // Add trailing space after multi-char identifiers to prevent
        // cross-element concatenation (e.g., "plus.minus" + "sqrt" → "plus.minussqrt").
        // Single letters don't need this since they're separate tokens in Typst math.
        let chars: Vec<char> = mapped.chars().collect();
        let len = chars.len();
        if len >= 2 && chars[len - 1].is_alphabetic() && chars[len - 2].is_alphabetic() {
            out.push(' ');
        }
    }
}

/// `m:nary`: a large operator, its limits and what it applies to.
fn parse_nary(reader: &mut Reader<&[u8]>, out: &mut String) {
    let mut operator = String::new();
    let mut sub = String::new();
    let mut sup = String::new();
    let mut content = String::new();

    loop {
        match reader.read_event() {
            Ok(Event::Start(ref e)) => match e.local_name().as_ref() {
                b"naryPr" => operator = parse_nary_props(reader),
                b"sub" => sub = parse_sub_element(reader, b"sub"),
                b"sup" => sup = parse_sub_element(reader, b"sup"),
                b"e" => content = parse_sub_element(reader, b"e"),
                other => xml_util::skip_element(reader, other),
            },
            Ok(Event::End(ref e)) if e.local_name().as_ref() == b"nary" => break,
            Ok(Event::Eof) | Err(_) => break,
            _ => {}
        }
    }

    if operator.is_empty() {
        operator = map_nary_operator(DEFAULT_NARY_OPERATOR);
    }
    out.push_str(&operator);
    if !sub.is_empty() {
        let _ = std::fmt::Write::write_fmt(out, format_args!("_{}", wrap_if_needed(&sub)));
    }
    if !sup.is_empty() {
        let _ = std::fmt::Write::write_fmt(out, format_args!("^{}", wrap_if_needed(&sup)));
    }
    out.push(' ');
    out.push_str(operand(&content));
}

/// The sign of an `m:nary` that names none. Word leaves it out for an integral.
const DEFAULT_NARY_OPERATOR: &str = "\u{222B}";

/// The Typst math of the sign, with its limits where `m:limLoc` puts them.
fn parse_nary_props(reader: &mut Reader<&[u8]>) -> String {
    let mut chr: String = DEFAULT_NARY_OPERATOR.to_string();
    let mut limit_location: Option<String> = None;
    loop {
        match reader.read_event() {
            Ok(Event::Start(ref e)) | Ok(Event::Empty(ref e)) => match e.local_name().as_ref() {
                b"chr" => chr = xml_util::get_attr_str(e, b"val").unwrap_or_default(),
                b"limLoc" => limit_location = xml_util::get_attr_str(e, b"val"),
                _ => {}
            },
            Ok(Event::End(ref e)) if e.local_name().as_ref() == b"naryPr" => break,
            Ok(Event::Eof) | Err(_) => break,
            _ => {}
        }
    }
    let operator: String = map_nary_operator(&chr);
    // Without `m:limLoc` Word sets the limits of ∫ at its side and those of ∑ above
    // and below. Typst does the same, and treats every other integral sign like ∫
    // and every other large operator like ∑. In a line of text Word sets all
    // limits at the side, even with `undOvr`.
    match limit_location.as_deref() {
        Some("undOvr") => format!("limits({operator}, inline: #false)"),
        Some("subSup") => format!("scripts({operator})"),
        _ => operator,
    }
}

/// The Typst math of a large operator. Any character can be one, and Word draws none
/// where the document states an empty sign.
fn map_nary_operator(chr: &str) -> String {
    let name: &str = match chr {
        "\u{2211}" => "sum",
        "\u{220F}" => "product",
        "\u{222B}" => "integral",
        "\u{222C}" => "integral.double",
        "\u{222D}" => "integral.triple",
        "\u{222E}" => "integral.cont",
        "\u{22C3}" => "union.big",
        "\u{22C2}" => "inter.big",
        "\u{2210}" => "product.co",
        "\u{22C0}" => "and.big",
        "\u{22C1}" => "or.big",
        "" => "class(\"large\", #box())",
        // Typst takes a character of this class for an operator by itself.
        _ if chr
            .chars()
            .all(|ch| default_math_class(ch) == default_math_class('\u{2211}')) =>
        {
            chr
        }
        _ => {
            return format!(
                "class(\"large\", {})",
                operand(&map_math_text(chr, LetterStyle::default()))
            );
        }
    };
    name.to_string()
}

fn parse_function(reader: &mut Reader<&[u8]>, out: &mut String) {
    let mut name = String::new();
    let mut content = String::new();

    loop {
        match reader.read_event() {
            Ok(Event::Start(ref e)) => match e.local_name().as_ref() {
                b"fName" => name = parse_sub_element(reader, b"fName"),
                b"e" => content = parse_sub_element(reader, b"e"),
                b"funcPr" => xml_util::skip_element(reader, b"funcPr"),
                other => xml_util::skip_element(reader, other),
            },
            Ok(Event::End(ref e)) if e.local_name().as_ref() == b"func" => break,
            Ok(Event::Eof) | Err(_) => break,
            _ => {}
        }
    }

    let _ = std::fmt::Write::write_fmt(
        out,
        format_args!("op({}) {}", operand(&name), operand(&content)),
    );
}

/// `base` with `limit` centred below (`b`) or above (`t`) it. Word keeps it there in
/// a line of text too, where Typst moves it to the side of the base.
fn with_limit(base: &str, position: &str, limit: &str) -> String {
    format!("attach(limits({base}), {position}: {limit})")
}

/// `base` for an index or an exponent. One at the side of a base with a limit would
/// become another limit of it, so such a base is closed first.
fn scripted_base(base: &str) -> String {
    if base.contains("limits(") {
        format!("class(\"normal\", {base})")
    } else {
        base.to_string()
    }
}

fn parse_lim_low(reader: &mut Reader<&[u8]>, out: &mut String) {
    let mut base = String::new();
    let mut lim = String::new();

    loop {
        match reader.read_event() {
            Ok(Event::Start(ref e)) => match e.local_name().as_ref() {
                b"e" => base = parse_sub_element(reader, b"e"),
                b"lim" => lim = parse_sub_element(reader, b"lim"),
                b"limLowPr" => xml_util::skip_element(reader, b"limLowPr"),
                other => xml_util::skip_element(reader, other),
            },
            Ok(Event::End(ref e)) if e.local_name().as_ref() == b"limLow" => break,
            Ok(Event::Eof) | Err(_) => break,
            _ => {}
        }
    }

    let lim: &str = operand(&lim);
    if let Some(annotated) = annotate_group_chr(&base, "underbrace", lim) {
        out.push_str(&annotated);
        return;
    }
    out.push_str(&with_limit(operand(&base), "b", lim));
}

fn parse_lim_upp(reader: &mut Reader<&[u8]>, out: &mut String) {
    let mut base = String::new();
    let mut lim = String::new();

    loop {
        match reader.read_event() {
            Ok(Event::Start(ref e)) => match e.local_name().as_ref() {
                b"e" => base = parse_sub_element(reader, b"e"),
                b"lim" => lim = parse_sub_element(reader, b"lim"),
                b"limUppPr" => xml_util::skip_element(reader, b"limUppPr"),
                other => xml_util::skip_element(reader, other),
            },
            Ok(Event::End(ref e)) if e.local_name().as_ref() == b"limUpp" => break,
            Ok(Event::Eof) | Err(_) => break,
            _ => {}
        }
    }

    let lim: &str = operand(&lim);
    if let Some(annotated) = annotate_group_chr(&base, "overbrace", lim) {
        out.push_str(&annotated);
        return;
    }
    out.push_str(&with_limit(operand(&base), "t", lim));
}

fn parse_accent(reader: &mut Reader<&[u8]>, out: &mut String) {
    let mut chr = "\u{0302}".to_string();
    let mut content = String::new();

    loop {
        match reader.read_event() {
            Ok(Event::Start(ref e)) => match e.local_name().as_ref() {
                b"accPr" => parse_accent_props(reader, &mut chr),
                b"e" => content = parse_sub_element(reader, b"e"),
                other => xml_util::skip_element(reader, other),
            },
            Ok(Event::End(ref e)) if e.local_name().as_ref() == b"acc" => break,
            Ok(Event::Eof) | Err(_) => break,
            _ => {}
        }
    }

    let accent = map_accent(&chr);
    let content: &str = operand(&content);
    let _ = std::fmt::Write::write_fmt(out, format_args!("{accent}({content})"));
}

fn parse_accent_props(reader: &mut Reader<&[u8]>, chr: &mut String) {
    loop {
        match reader.read_event() {
            Ok(Event::Start(ref e)) | Ok(Event::Empty(ref e)) => {
                if e.local_name().as_ref() == b"chr" {
                    for attr in e.attributes().flatten() {
                        if attr.key.local_name().as_ref() == b"val"
                            && let Ok(v) = attr.normalized_value(OOXML_XML_VERSION)
                        {
                            *chr = v.to_string();
                        }
                    }
                }
            }
            Ok(Event::End(ref e)) if e.local_name().as_ref() == b"accPr" => break,
            Ok(Event::Eof) | Err(_) => break,
            _ => {}
        }
    }
}

fn map_accent(chr: &str) -> &str {
    match chr {
        "\u{0302}" | "^" => "hat",
        "\u{0303}" | "~" => "tilde",
        "\u{0304}" | "\u{00AF}" => "macron",
        "\u{0307}" | "\u{02D9}" => "dot",
        "\u{0308}" | "\u{00A8}" => "dot.double",
        "\u{20D7}" | "\u{2192}" => "arrow",
        "\u{0301}" => "acute",
        "\u{0300}" => "grave",
        "\u{0305}" => "macron",
        "\u{030A}" => "circle",
        "\u{030C}" => "caron",
        "\u{0306}" => "breve",
        _ => "hat",
    }
}

fn parse_bar(reader: &mut Reader<&[u8]>, out: &mut String) {
    let mut content = String::new();
    let mut pos = "top".to_string();

    loop {
        match reader.read_event() {
            Ok(Event::Start(ref e)) => match e.local_name().as_ref() {
                b"barPr" => parse_bar_props(reader, &mut pos),
                b"e" => content = parse_sub_element(reader, b"e"),
                other => xml_util::skip_element(reader, other),
            },
            Ok(Event::End(ref e)) if e.local_name().as_ref() == b"bar" => break,
            Ok(Event::Eof) | Err(_) => break,
            _ => {}
        }
    }

    let content: &str = operand(&content);
    if pos == "bot" {
        let _ = std::fmt::Write::write_fmt(out, format_args!("underline({content})"));
    } else {
        let _ = std::fmt::Write::write_fmt(out, format_args!("overline({content})"));
    }
}

fn parse_bar_props(reader: &mut Reader<&[u8]>, pos: &mut String) {
    loop {
        match reader.read_event() {
            Ok(Event::Start(ref e)) | Ok(Event::Empty(ref e)) => {
                if e.local_name().as_ref() == b"pos" {
                    for attr in e.attributes().flatten() {
                        if attr.key.local_name().as_ref() == b"val"
                            && let Ok(v) = attr.normalized_value(OOXML_XML_VERSION)
                        {
                            *pos = v.to_string();
                        }
                    }
                }
            }
            Ok(Event::End(ref e)) if e.local_name().as_ref() == b"barPr" => break,
            Ok(Event::Eof) | Err(_) => break,
            _ => {}
        }
    }
}

fn parse_group_chr(reader: &mut Reader<&[u8]>, out: &mut String) {
    let mut chr = "\u{23DF}".to_string(); // default: underbrace ⏟
    let mut content = String::new();

    loop {
        match reader.read_event() {
            Ok(Event::Start(ref e)) => match e.local_name().as_ref() {
                b"groupChrPr" => parse_group_chr_props(reader, &mut chr),
                b"e" => content = parse_sub_element(reader, b"e"),
                other => xml_util::skip_element(reader, other),
            },
            Ok(Event::End(ref e)) if e.local_name().as_ref() == b"groupChr" => break,
            Ok(Event::Eof) | Err(_) => break,
            _ => {}
        }
    }

    let content: &str = operand(&content);
    let func = match chr.as_str() {
        "\u{23DE}" => "overbrace",  // ⏞
        "\u{23DF}" => "underbrace", // ⏟
        _ => "underbrace",
    };
    let _ = std::fmt::Write::write_fmt(out, format_args!("{func}({content})"));
}

fn parse_group_chr_props(reader: &mut Reader<&[u8]>, chr: &mut String) {
    loop {
        match reader.read_event() {
            Ok(Event::Start(ref e)) | Ok(Event::Empty(ref e)) => {
                if e.local_name().as_ref() == b"chr" {
                    for attr in e.attributes().flatten() {
                        if attr.key.local_name().as_ref() == b"val"
                            && let Ok(v) = attr.normalized_value(OOXML_XML_VERSION)
                        {
                            *chr = v.to_string();
                        }
                    }
                }
            }
            Ok(Event::End(ref e)) if e.local_name().as_ref() == b"groupChrPr" => break,
            Ok(Event::Eof) | Err(_) => break,
            _ => {}
        }
    }
}

fn parse_matrix(reader: &mut Reader<&[u8]>, out: &mut String) {
    let mut rows: Vec<Vec<String>> = Vec::new();

    loop {
        match reader.read_event() {
            Ok(Event::Start(ref e)) => match e.local_name().as_ref() {
                b"mr" => rows.push(parse_matrix_row(reader)),
                b"mPr" => xml_util::skip_element(reader, b"mPr"),
                other => xml_util::skip_element(reader, other),
            },
            Ok(Event::End(ref e)) if e.local_name().as_ref() == b"m" => break,
            Ok(Event::Eof) | Err(_) => break,
            _ => {}
        }
    }

    // Word draws no bracket of its own around the cells. It leaves an em between
    // two columns.
    out.push_str(&stacked_lines(rows, "column-gap: #1em, "));
}

/// A Typst matrix of `rows`, for lines that Word stacks around the axis of the
/// line they stand in, at the size of that line.
///
/// Word sets two rows as far apart as two lines of Cambria, or farther where their
/// characters need it, and measures the whole from the top of the characters in the
/// first row to the bottom of those in the last (issue #2861).
///
/// A matrix stacks its rows so and aligns them at `&` too, but sets them smaller
/// and as close as their characters allow. The empty box in a row keeps it from
/// the rows next to it; as a closing sign it adds no space.
fn stacked_lines(rows: Vec<Vec<String>>, arguments: &str) -> String {
    let last: usize = rows.len().saturating_sub(1);
    let rows: Vec<String> = rows
        .iter()
        .enumerate()
        .map(|(index, row)| {
            let ascent_em: f64 = if index > 0 {
                EQUATION_LINE_ASCENT_EM
            } else {
                0.0
            };
            let descent_em: f64 = if index < last {
                EQUATION_LINE_DESCENT_EM
            } else {
                0.0
            };
            let strut: String = if last == 0 {
                String::new()
            } else {
                format!(
                    " class(\"closing\", #box(height: {}em, baseline: {descent_em}em))",
                    ascent_em + descent_em
                )
            };
            let cells: Vec<String> = row
                .iter()
                .enumerate()
                .map(|(column, cell)| {
                    let strut: &str = if column == 0 { &strut } else { "" };
                    format!("{ARRAY_LINE_STYLE}({}{strut})", operand(cell))
                })
                .collect();
            cells.join(", ")
        })
        .collect();
    format!(
        "mat(delim: #none, {arguments}row-gap: #0pt, {})",
        rows.join("; ")
    )
}

fn parse_matrix_row(reader: &mut Reader<&[u8]>) -> Vec<String> {
    let mut elements = Vec::new();

    loop {
        match reader.read_event() {
            Ok(Event::Start(ref e)) => {
                if e.local_name().as_ref() == b"e" {
                    elements.push(parse_sub_element(reader, b"e"));
                } else {
                    xml_util::skip_element(reader, e.local_name().as_ref());
                }
            }
            Ok(Event::End(ref e)) if e.local_name().as_ref() == b"mr" => break,
            Ok(Event::Eof) | Err(_) => break,
            _ => {}
        }
    }

    elements
}

fn parse_eq_array(reader: &mut Reader<&[u8]>, out: &mut String) {
    let mut equations: Vec<String> = Vec::new();

    loop {
        match reader.read_event() {
            Ok(Event::Start(ref e)) => match e.local_name().as_ref() {
                b"e" => {
                    let mut equation = String::new();
                    parse_omml_children(reader, &mut equation, b"e", map_equation_array_text);
                    equations.push(equation.trim().to_string());
                }
                b"eqArrPr" => xml_util::skip_element(reader, b"eqArrPr"),
                other => xml_util::skip_element(reader, other),
            },
            Ok(Event::End(ref e)) if e.local_name().as_ref() == b"eqArr" => break,
            Ok(Event::Eof) | Err(_) => break,
            _ => {}
        }
    }

    let lines: Vec<Vec<String>> = equations
        .into_iter()
        .map(|equation| vec![equation])
        .collect();
    out.push_str(&stacked_lines(lines, ""));
}

/// `func(body, lim)` when `base` is exactly one `func(body)` call.
///
/// Word centres a limit under an underbrace, or over an overbrace, and Typst
/// draws such a limit as the brace's annotation. Attached as `_lim`, it hangs
/// off the brace's corner in typst 0.14 and off the body's last glyph in
/// typst 0.15. Only the brace's own side qualifies, since an annotation is
/// drawn where the brace is.
fn annotate_group_chr(base: &str, func: &str, lim: &str) -> Option<String> {
    let body: &str = base
        .trim()
        .strip_prefix(func)?
        .strip_prefix('(')?
        .strip_suffix(')')?;
    if !closes_every_parenthesis(body) {
        return None;
    }
    Some(format!(
        "{func}({body}, {})",
        escape_top_level_commas(lim.trim())
    ))
}

/// Whether `argument` closes every parenthesis it opens without dipping below
/// its own level, so the call around it ends at its last character. Escaped
/// characters and string literals do not count.
fn closes_every_parenthesis(argument: &str) -> bool {
    let mut depth: i32 = 0;
    let mut in_string: bool = false;
    let mut characters = argument.chars();
    while let Some(character) = characters.next() {
        match character {
            '\\' => {
                characters.next();
            }
            '"' => in_string = !in_string,
            '(' if !in_string => depth += 1,
            ')' if !in_string => {
                depth -= 1;
                if depth < 0 {
                    return false;
                }
            }
            _ => {}
        }
    }
    depth == 0 && !in_string
}

/// `argument` with every comma outside a nested call escaped, so it stays a
/// single argument of the call it is placed in.
fn escape_top_level_commas(argument: &str) -> String {
    let mut escaped: String = String::with_capacity(argument.len());
    let mut depth: i32 = 0;
    let mut in_string: bool = false;
    let mut characters = argument.chars();
    while let Some(character) = characters.next() {
        match character {
            '\\' => {
                escaped.push(character);
                if let Some(next) = characters.next() {
                    escaped.push(next);
                }
                continue;
            }
            '"' => in_string = !in_string,
            '(' if !in_string => depth += 1,
            ')' if !in_string => depth -= 1,
            ',' if !in_string && depth == 0 => {
                escaped.push_str("\\,");
                continue;
            }
            _ => {}
        }
        escaped.push(character);
    }
    escaped
}

fn wrap_if_needed(s: &str) -> String {
    let trimmed = s.trim();
    if trimmed.chars().count() <= 1 {
        trimmed.to_string()
    } else {
        format!("({trimmed})")
    }
}

#[cfg(test)]
#[path = "../omml_tests.rs"]
mod tests;
