//! Collect printed boundary flags and active row formats in one worksheet
//! pass. umya retains the row's style but drops its `customFormat` switch.

use crate::parser::xml_util::OOXML_XML_VERSION;
use std::collections::HashMap;

use quick_xml::Reader;
use quick_xml::events::{BytesStart, Event};

use super::cond_fmt_raw::{
    parse_relationships, parse_sheet_relationships, read_zip_text, worksheet_path,
};

/// Extra printed points by 1-indexed row number.
pub(crate) type RowBoundaryPoints = HashMap<u32, u8>;

#[derive(Default)]
pub(super) struct RowProperties {
    pub(super) points: RowBoundaryPoints,
    pub(super) formatted: Vec<u32>,
}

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

fn attr_is_true(reader: &Reader<&[u8]>, element: &BytesStart<'_>, name: &[u8]) -> bool {
    attr_value(reader, element, name)
        .is_some_and(|value| value == "1" || value.eq_ignore_ascii_case("true"))
}

/// Parse row properties independently of whether the height is custom.
///
/// A non-custom row contributes one point to its own track for `thickTop` and
/// one point to the following row's track for `thickBot`. A custom row's
/// declared height already includes both boundaries, so its flags contribute
/// nothing further.
fn parse_worksheet_row_properties(xml: &str) -> RowProperties {
    let mut rows = RowProperties::default();
    let mut formatted_row = None;
    let mut reader = Reader::from_str(xml);
    reader.config_mut().trim_text(true);

    loop {
        let event = reader.read_event();
        let start = matches!(event, Ok(Event::Start(_)));
        match event {
            Ok(Event::Start(element) | Event::Empty(element))
                if element.local_name().as_ref() == b"row" =>
            {
                let Some(row_idx) =
                    attr_value(&reader, &element, b"r").and_then(|value| value.parse::<u32>().ok())
                else {
                    continue;
                };
                // Some exporters style thousands of empty rows. Their boundary
                // flags still count, but only a child cell can use the style.
                if start && attr_is_true(&reader, &element, b"customFormat") {
                    formatted_row = Some(row_idx);
                }
                if attr_is_true(&reader, &element, b"customHeight") {
                    continue;
                }
                if attr_is_true(&reader, &element, b"thickTop") {
                    *rows.points.entry(row_idx).or_default() += 1;
                }
                if attr_is_true(&reader, &element, b"thickBot")
                    && let Some(next_row_idx) = row_idx.checked_add(1)
                {
                    *rows.points.entry(next_row_idx).or_default() += 1;
                }
            }
            Ok(Event::Start(element) | Event::Empty(element))
                if formatted_row.is_some() && element.local_name().as_ref() == b"c" =>
            {
                rows.formatted.extend(formatted_row.take());
            }
            Ok(Event::End(element))
                if formatted_row.is_some() && element.local_name().as_ref() == b"row" =>
            {
                formatted_row = None;
            }
            Ok(Event::Eof) | Err(_) => break,
            _ => {}
        }
    }

    rows
}

/// Row properties keyed by worksheet name (issues #1228 and #3196).
pub(super) fn extract_row_properties(data: &[u8]) -> HashMap<String, RowProperties> {
    let Ok(mut archive) = crate::parser::open_zip(data) else {
        return HashMap::new();
    };
    let Some(workbook_xml) = read_zip_text(&mut archive, "xl/workbook.xml") else {
        return HashMap::new();
    };
    let Some(relationships_xml) = read_zip_text(&mut archive, "xl/_rels/workbook.xml.rels") else {
        return HashMap::new();
    };
    let relationships = parse_relationships(&relationships_xml);

    let mut result = HashMap::new();
    for (sheet_name, relationship_id) in parse_sheet_relationships(&workbook_xml) {
        let Some(target) = relationships.get(&relationship_id) else {
            continue;
        };
        let Some(worksheet_xml) = read_zip_text(&mut archive, &worksheet_path(target)) else {
            continue;
        };
        let rows = parse_worksheet_row_properties(&worksheet_xml);
        if !rows.points.is_empty() || !rows.formatted.is_empty() {
            result.insert(sheet_name, rows);
        }
    }
    result
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn automatic_flags_reserve_current_top_and_previous_bottom() {
        let rows = parse_worksheet_row_properties(
            r#"<worksheet><sheetData>
                <row r="1" thickTop="1" thickBot="1"/>
                <row r="2" thickTop="true"/>
                <row r="3"/>
            </sheetData></worksheet>"#,
        );

        assert_eq!(rows.points, HashMap::from([(1, 1), (2, 2)]));
    }

    #[test]
    fn only_rows_with_cells_need_an_inherited_font() {
        let rows = parse_worksheet_row_properties(
            r#"<worksheet><sheetData>
                <row r="1" s="1" customFormat="1" thickBot="1"/>
                <row r="2" s="1" customFormat="1"></row>
                <row r="3" s="1" customFormat="0"><c r="A3"/></row>
                <row r="4" s="0" customFormat="true" customHeight="1">
                    <c r="A4" s="1"/><c r="B4"><v>5</v></c>
                </row>
                <row r="5" s="1" customFormat="1"><c r="A5"/></row>
            </sheetData></worksheet>"#,
        );

        assert_eq!(rows.formatted, [4, 5]);
        assert_eq!(rows.points, HashMap::from([(2, 1)]));
    }

    #[test]
    fn custom_height_flags_add_no_second_reservation() {
        let rows = parse_worksheet_row_properties(
            r#"<worksheet><sheetData>
                <row r="1" customHeight="1" thickTop="1" thickBot="1"/>
                <row r="2" customHeight="true" thickTop="true"/>
            </sheetData></worksheet>"#,
        );

        assert!(rows.points.is_empty());
    }
}
