//! An equation as one line of plain text, for a reader who hears it (issue #3017).
//!
//! The form is the linear format of Word, UnicodeMath (Unicode Technical Note 28), without
//! the signs that only an editor needs: an array is `a; b` and not `█(a@b)`.

use quick_xml::Reader;
use quick_xml::events::Event;

use super::{DEFAULT_NARY_OPERATOR, holds_equation_parts};
use crate::parser::xml_util::{self, OOXML_XML_VERSION};

/// The text of the inner content of an `m:oMath`, empty when it draws nothing.
pub(crate) fn omml_to_text(xml: &str) -> String {
    let mut reader = Reader::from_str(xml);
    // An empty operand keeps its place, as in the Typst math.
    reader.config_mut().expand_empty_elements = true;
    let text: String = read_parts(&mut reader, None, false);
    text.split_whitespace().collect::<Vec<&str>>().join(" ")
}

/// A structure of an equation: the values that its properties state, and the text of its
/// operands, both by element name.
#[derive(Default)]
struct Structure {
    properties: Vec<(Vec<u8>, String)>,
    operands: Vec<(Vec<u8>, String)>,
}

impl Structure {
    fn property(&self, name: &[u8]) -> Option<&str> {
        let (_, value) = self.properties.iter().find(|(found, _)| found == name)?;
        Some(value)
    }

    fn operand(&self, name: &[u8]) -> &str {
        self.operands
            .iter()
            .find(|(found, _)| found == name)
            .map_or("", |(_, text)| text)
    }

    /// The operands that can stand any number of times, such as the rows of an array.
    fn join(&self, separator: &str) -> String {
        let texts: Vec<&str> = self
            .operands
            .iter()
            .map(|(_, text)| text.as_str())
            .collect();
        texts.join(separator)
    }
}

/// The text of the parts up to the end of the element `end`, or of the input. In a line of
/// an array, `&` is the place where the lines are aligned.
fn read_parts(reader: &mut Reader<&[u8]>, end: Option<&[u8]>, in_array: bool) -> String {
    let mut text = String::new();
    loop {
        match reader.read_event() {
            Ok(Event::Start(element)) => match element.local_name().as_ref() {
                b"r" => {
                    let run: String = read_run(reader);
                    if in_array {
                        text.push_str(&run.replace('&', ""));
                    } else {
                        text.push_str(&run);
                    }
                }
                name if holds_equation_parts(name) => {
                    text.push_str(&read_parts(reader, Some(name), in_array));
                }
                name if is_structure(name) => {
                    let structure: Structure = read_structure(reader, name);
                    push_structure(&mut text, name, &structure);
                }
                name => xml_util::skip_element(reader, name),
            },
            Ok(Event::End(element)) if Some(element.local_name().as_ref()) == end => return text,
            Ok(Event::Eof) | Err(_) => return text,
            Ok(_) => {}
        }
    }
}

fn is_structure(name: &[u8]) -> bool {
    matches!(
        name,
        b"f" | b"rad"
            | b"nary"
            | b"func"
            | b"acc"
            | b"bar"
            | b"m"
            | b"eqArr"
            | b"limLow"
            | b"limUpp"
            | b"sSup"
            | b"sSub"
            | b"sSubSup"
            | b"sPre"
            | b"groupChr"
            | b"box"
            | b"borderBox"
            | b"phant"
            | b"d"
    )
}

fn read_structure(reader: &mut Reader<&[u8]>, name: &[u8]) -> Structure {
    let mut structure = Structure::default();
    loop {
        match reader.read_event() {
            Ok(Event::Start(element)) => match element.local_name().as_ref() {
                // A row of a matrix holds the cells as its own operands.
                b"mr" => {
                    let row: Structure = read_structure(reader, b"mr");
                    structure.operands.push((b"mr".to_vec(), row.join(", ")));
                }
                part if part.ends_with(b"Pr") => {
                    read_properties(reader, part, &mut structure.properties);
                }
                part => {
                    let text: String = read_parts(reader, Some(part), name == b"eqArr");
                    structure
                        .operands
                        .push((part.to_vec(), text.trim().to_string()));
                }
            },
            Ok(Event::End(element)) if element.local_name().as_ref() == name => return structure,
            Ok(Event::Eof) | Err(_) => return structure,
            Ok(_) => {}
        }
    }
}

fn read_properties(
    reader: &mut Reader<&[u8]>,
    end: &[u8],
    properties: &mut Vec<(Vec<u8>, String)>,
) {
    loop {
        match reader.read_event() {
            Ok(Event::Start(element)) => {
                let value: String = xml_util::get_attr_str(&element, b"val").unwrap_or_default();
                properties.push((element.local_name().as_ref().to_vec(), value));
            }
            Ok(Event::End(element)) if element.local_name().as_ref() == end => return,
            Ok(Event::Eof) | Err(_) => return,
            Ok(_) => {}
        }
    }
}

fn read_run(reader: &mut Reader<&[u8]>) -> String {
    let mut text = String::new();
    let mut in_text = false;
    loop {
        match reader.read_event() {
            Ok(Event::Start(element)) => match element.local_name().as_ref() {
                b"t" => in_text = true,
                b"br" | b"tab" => text.push(' '),
                name if name.ends_with(b"Pr") => xml_util::skip_element(reader, name),
                _ => {}
            },
            Ok(Event::Text(part)) if in_text => {
                if let Ok(part) = part.xml_content(OOXML_XML_VERSION) {
                    text.push_str(&part);
                }
            }
            Ok(Event::GeneralRef(reference)) if in_text => {
                if let Some(character) = xml_util::decode_general_ref(&reference) {
                    text.push_str(&character);
                }
            }
            Ok(Event::End(element)) => match element.local_name().as_ref() {
                b"t" => in_text = false,
                b"r" => return text,
                _ => {}
            },
            Ok(Event::Eof) | Err(_) => return text,
            Ok(_) => {}
        }
    }
}

fn push_structure(out: &mut String, name: &[u8], structure: &Structure) {
    let base: &str = structure.operand(b"e");
    let property = |name: &[u8], default: &'static str| -> String {
        structure.property(name).unwrap_or(default).to_string()
    };
    let is_on = |name: &[u8]| -> Option<bool> {
        let value: &str = structure.property(name)?;
        Some(matches!(value, "" | "1" | "true" | "on"))
    };
    let text: String = match name {
        b"f" => {
            // Without a bar the two stand over each other, as in a binomial coefficient.
            let sign: char = if structure.property(b"type") == Some("noBar") {
                '\u{A6}'
            } else {
                '/'
            };
            let numerator: String = grouped(structure.operand(b"num"));
            format!("{numerator}{sign}{}", grouped(structure.operand(b"den")))
        }
        b"rad" => {
            let degree: &str = structure.operand(b"deg");
            match degree {
                _ if is_on(b"degHide") == Some(true) => format!("\u{221A}{}", grouped(base)),
                "" => format!("\u{221A}{}", grouped(base)),
                "3" => format!("\u{221B}{}", grouped(base)),
                "4" => format!("\u{221C}{}", grouped(base)),
                _ => format!("\u{221A}({degree}&{base})"),
            }
        }
        b"nary" => format!(
            "{}{} {base}",
            property(b"chr", DEFAULT_NARY_OPERATOR),
            scripts(structure)
        ),
        b"func" => {
            // `a sin x`, not `asin x`.
            if out.ends_with(char::is_alphanumeric) {
                out.push(' ');
            }
            format!("{} {base}", structure.operand(b"fName"))
        }
        b"acc" => format!("{}{}", grouped(base), property(b"chr", "\u{302}")),
        b"bar" if structure.property(b"pos") == Some("bot") => {
            format!("\u{2581}{}", grouped(base))
        }
        b"bar" => format!("\u{AF}{}", grouped(base)),
        b"groupChr" => format!("{}{}", property(b"chr", "\u{23DF}"), grouped(base)),
        b"m" | b"eqArr" => structure.join("; "),
        b"limLow" => format!("{base}_{}", grouped(structure.operand(b"lim"))),
        b"limUpp" => format!("{base}^{}", grouped(structure.operand(b"lim"))),
        b"sSup" | b"sSub" | b"sSubSup" => format!("{}{}", grouped(base), scripts(structure)),
        b"sPre" => format!("({}){}", scripts(structure), grouped(base)),
        b"phant" if is_on(b"show") == Some(false) => String::new(),
        b"d" => format!(
            "{}{}{}",
            property(b"begChr", "("),
            structure.join(&property(b"sepChr", "|")),
            property(b"endChr", ")")
        ),
        _ => base.to_string(),
    };
    out.push_str(&text);
}

/// The index and the exponent of a structure that has them.
fn scripts(structure: &Structure) -> String {
    let script = |sign: char, name: &[u8]| match structure.operand(name) {
        "" => String::new(),
        text => format!("{sign}{}", grouped(text)),
    };
    script('_', b"sub") + &script('^', b"sup")
}

/// `text` in parentheses, unless it is one name, one number or in parentheses already.
fn grouped(text: &str) -> String {
    let is_single: bool = text.chars().count() < 2 || text.chars().all(char::is_alphanumeric);
    if is_single || is_in_parentheses(text) {
        text.to_string()
    } else {
        format!("({text})")
    }
}

/// Whether the parenthesis that `text` starts with ends with it.
fn is_in_parentheses(text: &str) -> bool {
    let mut depth: usize = 0;
    for (index, character) in text.char_indices() {
        match character {
            '(' => depth += 1,
            ')' => depth = depth.saturating_sub(1),
            _ => {}
        }
        if depth == 0 {
            return index > 0 && index + character.len_utf8() == text.len();
        }
    }
    false
}

#[cfg(test)]
#[path = "linear_tests.rs"]
mod tests;
