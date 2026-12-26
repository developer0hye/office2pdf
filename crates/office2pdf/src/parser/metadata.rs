use crate::parser::xml_util::event_text;
use std::io::Read;

use quick_xml::Reader;
use quick_xml::events::Event;
use zip::ZipArchive;

use crate::ir::Metadata;

/// Parse Dublin Core metadata from OOXML `docProps/core.xml` inside a ZIP archive.
///
/// Returns `Metadata::default()` if the entry is missing or unparseable (no error).
pub fn extract_metadata_from_zip<R: Read + std::io::Seek>(archive: &mut ZipArchive<R>) -> Metadata {
    let xml = match archive.by_name("docProps/core.xml") {
        Ok(mut file) => {
            let mut content = String::new();
            if file.read_to_string(&mut content).is_err() {
                return Metadata::default();
            }
            content
        }
        Err(_) => return Metadata::default(),
    };
    parse_core_xml(&xml)
}

/// Parse Dublin Core metadata from `docProps/core.xml` content string.
///
/// Extracts: `dc:title`, `dc:creator`, `dc:subject`, `dc:description`,
/// `dcterms:created`, `dcterms:modified`.
pub fn parse_core_xml(xml: &str) -> Metadata {
    let mut metadata = Metadata::default();
    let mut reader = Reader::from_str(xml);

    #[derive(Clone, Copy, PartialEq, Eq)]
    enum Field {
        None,
        Title,
        Creator,
        Subject,
        Description,
        Created,
        Modified,
    }

    let mut current = Field::None;

    loop {
        match reader.read_event() {
            Ok(Event::Start(e)) | Ok(Event::Empty(e)) => {
                let local = e.local_name();
                current = match local.as_ref() {
                    b"title" => Field::Title,
                    b"creator" => Field::Creator,
                    b"subject" => Field::Subject,
                    b"description" => Field::Description,
                    b"created" => Field::Created,
                    b"modified" => Field::Modified,
                    _ => Field::None,
                };
            }
            Ok(ref event @ (Event::Text(_) | Event::GeneralRef(_) | Event::CData(_))) => {
                let value: &mut Option<String> = match current {
                    Field::Title => &mut metadata.title,
                    Field::Creator => &mut metadata.author,
                    Field::Subject => &mut metadata.subject,
                    Field::Description => &mut metadata.description,
                    Field::Created => &mut metadata.created,
                    Field::Modified => &mut metadata.modified,
                    Field::None => continue,
                };
                if let Some(text) = event_text(event).filter(|text| !text.is_empty()) {
                    value.get_or_insert_default().push_str(&text);
                }
            }
            Ok(Event::End(_)) => {
                current = Field::None;
            }
            Ok(Event::Eof) => break,
            Err(_) => break,
            _ => {}
        }
    }

    metadata
}

#[cfg(test)]
#[path = "metadata_tests.rs"]
mod tests;
