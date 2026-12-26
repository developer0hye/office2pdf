//! What `word/fontTable.xml` says about the fonts of a document, for hosts that lack them.
//!
//! Word for Mac 16.118 paints a missing family in the face `w:altName` names, if it has
//! that one, else in Cambria when `w:family` is `roman` and in Calibri for any other value.
//! A family without an entry gets Cambria. PANOSE, `w:pitch` and the theme play no part.
//!
//! TODO(names Word knows): for some names without an entry Word has a stand-in of its own,
//! such as Tahoma for `Proxima Nova` and Arial for `Helvetica Neue LT Std`. We do not have
//! that list and go by the class the name suggests.

use std::collections::HashMap;

use quick_xml::Reader;
use quick_xml::events::Event;

use crate::ir::DeclaredFontClass;
use crate::parser::xml_util::get_attr_str;

/// The entries of a font table, keyed by lowercased family name.
#[derive(Debug, Default)]
pub(super) struct FontTable {
    pub(super) classes: HashMap<String, DeclaredFontClass>,
    pub(super) alternate_names: HashMap<String, String>,
}

#[derive(Default)]
struct Entry {
    family: String,
    class: Option<String>,
    alternate_name: Option<String>,
    charset: Option<u8>,
    is_fixed_pitch: bool,
}

pub(super) fn parse_font_table(xml: &str) -> FontTable {
    let mut table = FontTable::default();
    let mut reader: Reader<&[u8]> = Reader::from_str(xml);
    let mut entry: Option<Entry> = None;
    loop {
        match reader.read_event() {
            Ok(Event::Start(ref e)) if e.local_name().as_ref() == b"font" => {
                entry = get_attr_str(e, b"name").map(|family| Entry {
                    family: family.trim().to_ascii_lowercase(),
                    ..Entry::default()
                });
            }
            Ok(Event::Start(ref e) | Event::Empty(ref e)) => {
                let (Some(entry), Some(value)) = (entry.as_mut(), get_attr_str(e, b"val")) else {
                    continue;
                };
                match e.local_name().as_ref() {
                    b"altName" => entry.alternate_name = Some(value.trim().to_string()),
                    b"family" => entry.class = Some(value),
                    b"charset" => entry.charset = u8::from_str_radix(value.trim(), 16).ok(),
                    b"pitch" => entry.is_fixed_pitch = value == "fixed",
                    _ => {}
                }
            }
            Ok(Event::End(ref e)) if e.local_name().as_ref() == b"font" => {
                if let Some(entry) = entry.take() {
                    table.add(entry);
                }
            }
            Ok(Event::Eof) | Err(_) => break,
            _ => {}
        }
    }
    table
}

impl FontTable {
    fn add(&mut self, entry: Entry) {
        // `SYMBOL_CHARSET`: the codes of such a font mean its own signs, which no other
        // face has at the same place.
        if entry.family.is_empty() || entry.charset == Some(0x02) {
            return;
        }
        if let Some(name) = entry
            .alternate_name
            .filter(|name| !name.is_empty() && !name.eq_ignore_ascii_case(&entry.family))
        {
            self.alternate_names.insert(entry.family.clone(), name);
        }
        // East Asian fonts call themselves fixed for the width of their ideographs.
        let is_east_asian: bool = matches!(entry.charset, Some(0x80 | 0x81 | 0x86 | 0x88));
        let class: DeclaredFontClass = match entry.class.as_deref() {
            Some("roman") => DeclaredFontClass::Serif,
            // Word takes Calibri here too. We keep a fixed pitch, which the columns of a
            // listing need and which the author saw.
            Some("modern") if entry.is_fixed_pitch && !is_east_asian => {
                DeclaredFontClass::Monospace
            }
            Some(_) => DeclaredFontClass::SansSerif,
            None => return,
        };
        self.classes.insert(entry.family, class);
    }
}

#[cfg(test)]
#[path = "docx_font_table_tests.rs"]
mod tests;
