use crate::parser::xml_util::OOXML_XML_VERSION;
use std::collections::{HashMap, HashSet};
use std::io::Read;

use quick_xml::Reader;
use quick_xml::events::{BytesStart, Event};

fn attr_value(reader: &Reader<&[u8]>, element: &BytesStart<'_>, name: &[u8]) -> Option<String> {
    element
        .attributes()
        .flatten()
        .find(|attribute| attribute.key.local_name().as_ref() == name)
        .and_then(|attribute| {
            attribute
                .decoded_and_normalized_value(OOXML_XML_VERSION, reader.decoder())
                .ok()
                .map(|value| value.into_owned())
        })
}

pub(crate) fn read_zip_text(
    archive: &mut zip::ZipArchive<std::io::Cursor<&[u8]>>,
    path: &str,
) -> Option<String> {
    let mut file = archive.by_name(path).ok()?;
    let mut text = String::new();
    file.read_to_string(&mut text).ok()?;
    Some(text)
}

pub(super) fn parse_relationships(xml: &str) -> HashMap<String, String> {
    crate::parser::xml_util::parse_rels_id_target(xml)
}

pub(super) fn parse_sheet_relationships(xml: &str) -> Vec<(String, String)> {
    let mut sheets = Vec::new();
    let mut reader = Reader::from_str(xml);
    reader.config_mut().trim_text(true);

    loop {
        match reader.read_event() {
            Ok(Event::Start(element) | Event::Empty(element))
                if element.local_name().as_ref() == b"sheet" =>
            {
                if let (Some(name), Some(relationship_id)) = (
                    attr_value(&reader, &element, b"name"),
                    attr_value(&reader, &element, b"id"),
                ) {
                    sheets.push((name, relationship_id));
                }
            }
            Ok(Event::Eof) | Err(_) => break,
            _ => {}
        }
    }

    sheets
}

pub(super) fn worksheet_path(target: &str) -> String {
    let target = target.trim_start_matches('/');
    if target.starts_with("xl/") {
        target.to_string()
    } else {
        format!("xl/{target}")
    }
}

/// Whether `<worksheet>` has a direct child named one of `names`.
///
/// Only direct children count: saved custom views nest their own page setup,
/// and that view-local state must not read as the sheet's. `None` when the
/// part is malformed or has no `<worksheet>` root, so each caller can fail
/// closed to its established default instead of silently changing layout.
pub(super) fn worksheet_has_direct_child(worksheet_xml: &str, names: &[&[u8]]) -> Option<bool> {
    let mut reader = Reader::from_str(worksheet_xml);
    let mut depth: usize = 0;
    let mut saw_worksheet: bool = false;

    loop {
        match reader.read_event() {
            Ok(Event::Start(ref element)) => {
                if depth == 0 && element.local_name().as_ref() == b"worksheet" {
                    saw_worksheet = true;
                } else if depth == 1 && names.contains(&element.local_name().as_ref()) {
                    return Some(true);
                }
                depth += 1;
            }
            Ok(Event::Empty(ref element)) => {
                if depth == 1 && names.contains(&element.local_name().as_ref()) {
                    return Some(true);
                }
            }
            Ok(Event::End(_)) => depth = depth.saturating_sub(1),
            Ok(Event::Eof) => return saw_worksheet.then_some(false),
            Err(_) => return None,
            _ => {}
        }
    }
}

/// Names of the worksheets whose package part satisfies `predicate`.
pub(super) fn worksheets_where(data: &[u8], predicate: impl Fn(&str) -> bool) -> HashSet<String> {
    worksheets_map(data, |worksheet_xml| predicate(worksheet_xml).then_some(()))
        .into_keys()
        .collect()
}

/// Each worksheet name against whatever `extract` reads from its own part.
///
/// Walks `xl/workbook.xml` and its relationships so each sheet is matched to
/// its own part. A sheet whose part is missing, unreadable, or yields `None`
/// is left out of the map entirely, so the caller decides what an unreadable
/// package means rather than inheriting a silent default.
pub(crate) fn worksheets_map<T>(
    data: &[u8],
    extract: impl Fn(&str) -> Option<T>,
) -> HashMap<String, T> {
    let mut extracted: HashMap<String, T> = HashMap::new();
    let Ok(mut archive) = crate::parser::open_zip(data) else {
        return extracted;
    };
    let Some(workbook_xml) = read_zip_text(&mut archive, "xl/workbook.xml") else {
        return extracted;
    };
    let Some(relationships_xml) = read_zip_text(&mut archive, "xl/_rels/workbook.xml.rels") else {
        return extracted;
    };

    let relationships = parse_relationships(&relationships_xml);
    for (sheet_name, relationship_id) in parse_sheet_relationships(&workbook_xml) {
        let Some(target) = relationships.get(&relationship_id) else {
            continue;
        };
        let Some(worksheet_xml) = read_zip_text(&mut archive, &worksheet_path(target)) else {
            continue;
        };
        if let Some(value) = extract(&worksheet_xml) {
            extracted.insert(sheet_name, value);
        }
    }
    extracted
}

/// The workbook's `<definedName>` formulas, keyed by upper-case name.
///
/// A conditional-format expression names them rather than repeating their
/// formulas, and the whole Gantt bar area of #841 is written that way
/// (issue #852). umya-spreadsheet models a defined name as an *address*, which
/// loses one whose definition is an expression rather than a range, so the
/// text is read from `xl/workbook.xml` directly.
///
/// Sheet-scoped names (`localSheetId`) collapse into the same map: a workbook
/// that scopes two names alike to different sheets would resolve one of them
/// wrongly, which no template in the corpus does and which a range-aware
/// resolver would have to distinguish.
pub(crate) fn extract_defined_names(data: &[u8]) -> HashMap<String, String> {
    let mut names: HashMap<String, String> = HashMap::new();
    let Ok(mut archive) = crate::parser::open_zip(data) else {
        return names;
    };
    let Some(workbook_xml) = read_zip_text(&mut archive, "xl/workbook.xml") else {
        return names;
    };

    let mut reader = Reader::from_str(&workbook_xml);
    reader.config_mut().trim_text(true);
    loop {
        match reader.read_event() {
            Ok(Event::Start(element)) if element.local_name().as_ref() == b"definedName" => {
                let Some(name) = attr_value(&reader, &element, b"name") else {
                    continue;
                };
                // `read_text` gathers the element's whole content, entity
                // references included. Taking a single `Event::Text` truncated
                // every definition at its first `&gt;` — which is most of them
                // (issue #852).
                let tag = element.name().to_owned();
                if let Ok(raw) = reader.read_text(quick_xml::name::QName(tag.as_ref()))
                    && let Ok(raw) = raw.decode()
                    && let Ok(definition) = quick_xml::escape::unescape(&raw)
                {
                    names.insert(name.to_ascii_uppercase(), definition.into_owned());
                }
            }
            Ok(Event::Eof) | Err(_) => break,
            _ => {}
        }
    }
    names
}
