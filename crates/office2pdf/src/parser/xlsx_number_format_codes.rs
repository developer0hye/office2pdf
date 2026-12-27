//! The format codes that umya-spreadsheet leaves out of a cell's style.
//!
//! The library drops the number format of a `cellXfs` entry that says
//! `applyNumberFormat="0"`, or whose cell style says so, and it does not know
//! some of the built-in numbers. Excel for Mac 16.118 prints a cell under the
//! `numFmtId` of its own entry whatever either flag says (issue #2556), and
//! knows all of them. So the codes are read from `xl/styles.xml` and given
//! back to the cells through the `s` index of the worksheets.

use std::collections::HashMap;
use std::rc::Rc;

use quick_xml::Reader;
use quick_xml::events::{BytesStart, Event};
use umya_spreadsheet::{NumberingFormat, Spreadsheet};

use super::cond_fmt_raw::read_zip_text;
use super::indent::{attr_number, attr_value, values_by_cell_style};

/// Give the cells of `book` the codes that the library left out.
pub(crate) fn restore_format_codes(book: &mut Spreadsheet, data: &[u8]) {
    let Ok(mut archive) = crate::parser::open_zip(data) else {
        return;
    };
    let Some(styles_xml) = read_zip_text(&mut archive, "xl/styles.xml") else {
        return;
    };
    let codes: Vec<Option<Rc<str>>> = left_out_codes(&styles_xml);
    for (sheet_name, cells) in values_by_cell_style(&mut archive, &codes) {
        let Some(sheet) = book.get_sheet_by_name_mut(&sheet_name) else {
            continue;
        };
        for (position, code) in cells {
            // `get_cell_mut` would make a cell where there is none.
            if sheet.get_cell(position).is_some() {
                sheet
                    .get_cell_mut(position)
                    .get_style_mut()
                    .get_number_format_mut()
                    .set_format_code(&*code);
            }
        }
    }
}

/// The entries of `cellXfs` whose code the library leaves out, by index.
fn left_out_codes(styles_xml: &str) -> Vec<Option<Rc<str>>> {
    let mut own_codes: HashMap<u32, Rc<str>> = HashMap::new();
    // `applyNumberFormat` of the `cellStyleXfs` entries.
    let mut style_flags: Vec<Option<bool>> = Vec::new();
    let mut codes: Vec<Option<Rc<str>>> = Vec::new();
    let mut is_in_cell_xfs: bool = false;
    let mut reader = Reader::from_str(styles_xml);
    loop {
        match reader.read_event() {
            Ok(Event::Start(element) | Event::Empty(element)) => {
                match element.local_name().as_ref() {
                    b"cellXfs" => is_in_cell_xfs = true,
                    b"numFmt" => {
                        if let (Some(id), Some(code)) = (
                            attr_number::<u32>(&reader, &element, b"numFmtId"),
                            attr_value(&reader, &element, b"formatCode"),
                        ) {
                            own_codes.insert(id, code.into());
                        }
                    }
                    b"xf" if is_in_cell_xfs => {
                        let id: u32 =
                            attr_number(&reader, &element, b"numFmtId").unwrap_or_default();
                        let style: usize =
                            attr_number(&reader, &element, b"xfId").unwrap_or_default();
                        let is_dropped: bool = apply_number_format(&reader, &element)
                            .or(style_flags.get(style).copied().flatten())
                            == Some(false);
                        codes.push(match own_codes.get(&id) {
                            Some(code) => is_dropped.then(|| Rc::clone(code)),
                            None => built_in_code(id, is_dropped),
                        });
                    }
                    b"xf" => style_flags.push(apply_number_format(&reader, &element)),
                    _ => {}
                }
            }
            Ok(Event::End(element)) if element.local_name().as_ref() == b"cellXfs" => break,
            Ok(Event::Eof) | Err(_) => break,
            _ => {}
        }
    }
    codes
}

fn apply_number_format(reader: &Reader<&[u8]>, element: &BytesStart<'_>) -> Option<bool> {
    attr_value(reader, element, b"applyNumberFormat")
        .map(|value| matches!(value.as_str(), "1" | "true"))
}

/// The code of a built-in number that the styles do not define, unless the
/// library finds it itself.
fn built_in_code(id: u32, is_dropped: bool) -> Option<Rc<str>> {
    // As in the US English Excel, whose built-in codes the library holds too.
    let missing: Option<&str> = match id {
        5 => Some(r##""$"#,##0_);\("$"#,##0\)"##),
        6 => Some(r##""$"#,##0_);[Red]\("$"#,##0\)"##),
        7 => Some(r##""$"#,##0.00_);\("$"#,##0.00\)"##),
        8 => Some(r##""$"#,##0.00_);[Red]\("$"#,##0.00\)"##),
        41 => Some(r##"_(* #,##0_);_(* \(#,##0\);_(* "-"_);_(@_)"##),
        42 => Some(r##"_("$"* #,##0_);_("$"* \(#,##0\);_("$"* "-"_);_(@_)"##),
        43 => Some(r##"_(* #,##0.00_);_(* \(#,##0.00\);_(* "-"??_);_(@_)"##),
        _ => None,
    };
    if let Some(code) = missing {
        return Some(code.into());
    }
    // The library panics on a number that it does not know.
    let is_known: bool = matches!(id, 1..=4 | 9..=22 | 27..=40 | 44..=62 | 67..=70);
    (is_dropped && is_known).then(|| {
        NumberingFormat::default()
            .set_number_format_id(id)
            .get_format_code()
            .into()
    })
}

#[cfg(test)]
#[path = "xlsx_number_format_codes_tests.rs"]
mod tests;
