//! The date system of a workbook: which day its serial number 0 is.

use quick_xml::Reader;
use quick_xml::events::Event;

use super::cond_fmt_raw::read_zip_text;

/// Whether the workbook counts its days from 1904, as the first Excel for Mac
/// did: `<workbookPr date1904="1"/>` (ECMA-376 §18.2.28).
///
/// umya-spreadsheet does not keep the attribute, so it is read from the
/// archive.
pub(crate) fn uses_1904_dates(data: &[u8]) -> bool {
    crate::parser::open_zip(data)
        .ok()
        .and_then(|mut archive| read_zip_text(&mut archive, "xl/workbook.xml"))
        .is_some_and(|workbook_xml| states_1904_dates(&workbook_xml))
}

fn states_1904_dates(workbook_xml: &str) -> bool {
    let mut reader = Reader::from_str(workbook_xml);
    loop {
        match reader.read_event() {
            Ok(Event::Start(ref element) | Event::Empty(ref element))
                if element.local_name().as_ref() == b"workbookPr" =>
            {
                return element.attributes().flatten().any(|attribute| {
                    attribute.key.local_name().as_ref() == b"date1904"
                        && matches!(attribute.value.as_ref(), b"1" | b"true")
                });
            }
            Ok(Event::Eof) | Err(_) => return false,
            _ => {}
        }
    }
}

#[cfg(test)]
mod tests {
    use super::states_1904_dates;

    #[test]
    fn the_workbook_properties_name_the_date_system() {
        let states = |properties: &str| {
            states_1904_dates(&format!(
                r#"<workbook xmlns="main"><fileVersion/>{properties}<sheets/></workbook>"#
            ))
        };
        assert!(states(r#"<workbookPr date1904="1"/>"#));
        assert!(states(
            r#"<workbookPr codeName="a" date1904="true"></workbookPr>"#
        ));
        assert!(!states(r#"<workbookPr date1904="0"/>"#));
        assert!(!states(r#"<workbookPr date1904="false"/>"#));
        assert!(!states("<workbookPr/>"));
        assert!(!states(""));
    }
}
