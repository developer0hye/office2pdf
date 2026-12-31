pub(crate) mod chart;
#[path = "chart_drawing.rs"]
pub(crate) mod chart_drawing;
pub(crate) mod chart_style;
pub(crate) mod cond_fmt;
pub mod docx;
mod docx_alt_chunk;
mod docx_auto_spacing;
mod docx_blank_runs;
mod docx_contents_links;
mod docx_form_fields;
mod docx_hidden_text;
mod docx_html_import;
mod docx_math;
mod docx_page_setup;
mod docx_paragraph_gaps;
mod docx_picture_extensions;
mod docx_raised_text;
mod docx_run_characters;
mod docx_sequence_fields;
mod docx_small_capitals;
mod docx_story_parts;
mod docx_story_scans;
mod docx_strict_forms;
mod docx_toggles;
mod docx_vml_pictures;
mod drawing_description;
pub(crate) mod drawingml;
pub(crate) mod embedded_fonts;
#[path = "pptx_emf.rs"]
mod emf;
pub(crate) mod metadata;
pub(crate) mod metafile;
pub(crate) mod number_format;
pub(crate) mod omml;
pub mod pptx;
pub(crate) mod smartart;
pub(crate) mod units;
mod wmf;
pub mod xlsx;
#[path = "xlsx_formula.rs"]
pub(crate) mod xlsx_formula;
pub(crate) mod xml_util;

use std::collections::HashMap;
use std::io::{Cursor, Write};

use zip::ZipArchive;

#[cfg(test)]
#[path = "units_tests.rs"]
mod units_tests;

use crate::config::ConvertOptions;
use crate::error::{ConvertError, ConvertWarning};
use crate::ir::Document;

/// Trait for parsing an input file format into the IR.
pub trait Parser {
    /// Parse raw file bytes into a Document IR and any non-fatal warnings.
    fn parse(
        &self,
        data: &[u8],
        options: &ConvertOptions,
    ) -> Result<(Document, Vec<ConvertWarning>), ConvertError>;
}

/// Open a byte slice as a ZIP archive, returning a `ConvertError::Parse` on failure.
pub(crate) fn open_zip(data: &[u8]) -> Result<ZipArchive<Cursor<&[u8]>>, ConvertError> {
    let cursor: Cursor<&[u8]> = Cursor::new(data);
    ZipArchive::new(cursor)
        .map_err(|error| parse_err(format!("Failed to open ZIP archive: {error}")))
}

/// The most grid columns, or rows, one table cell may span. Word stops at 63
/// columns and PowerPoint at 75 of either; a larger number is damage or an
/// attack, and reserving a track for each of its columns exhausts the memory.
pub(crate) const MAX_CELL_SPAN: u32 = 1024;

/// The package `archive` with the parts named in `parts` replaced.
pub(crate) fn replace_zip_parts(
    archive: &mut ZipArchive<Cursor<&[u8]>>,
    parts: &HashMap<String, Vec<u8>>,
) -> Result<Vec<u8>, ConvertError> {
    let mut writer = zip::ZipWriter::new(Cursor::new(Vec::new()));
    for index in 0..archive.len() {
        let entry = archive.by_index(index).map_err(parse_err)?;
        let name: String = entry.name().map_err(parse_err)?.into_owned();
        if let Some(part) = parts.get(&name) {
            let options =
                zip::write::SimpleFileOptions::default().compression_method(entry.compression());
            writer.start_file(name, options).map_err(parse_err)?;
            writer.write_all(part).map_err(parse_err)?;
        } else {
            // Unlike `raw_copy_file`, this leaves out the extra fields, some of
            // which the writer refuses. Only the parser reads this package.
            writer
                .raw_copy_file_touch(entry, zip::DateTime::default(), None)
                .map_err(parse_err)?;
        }
    }
    Ok(writer.finish().map_err(parse_err)?.into_inner())
}

/// Convenience constructor for `ConvertError::Parse`.
pub(crate) fn parse_err(msg: impl std::fmt::Display) -> ConvertError {
    ConvertError::Parse(msg.to_string())
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn open_zip_returns_archive_for_valid_zip() {
        // Build a minimal valid ZIP in memory
        let buf: Vec<u8> = Vec::new();
        let cursor = Cursor::new(buf);
        let mut writer = zip::ZipWriter::new(cursor);
        let options = zip::write::SimpleFileOptions::default();
        writer.start_file("hello.txt", options).unwrap();
        std::io::Write::write_all(&mut writer, b"world").unwrap();
        let cursor = writer.finish().unwrap();
        let zip_bytes: Vec<u8> = cursor.into_inner();

        let mut archive = open_zip(&zip_bytes).expect("should open valid ZIP");
        assert_eq!(archive.len(), 1);
        let file = archive.by_name("hello.txt");
        assert!(file.is_ok());
    }

    #[test]
    fn open_zip_returns_parse_error_for_invalid_data() {
        let result = open_zip(b"this is not a zip file");
        assert!(result.is_err());
        let err = result.unwrap_err();
        assert!(
            matches!(err, ConvertError::Parse(ref msg) if msg.contains("Failed to open ZIP archive")),
            "Expected Parse error with ZIP context, got: {err:?}"
        );
    }

    #[test]
    fn open_zip_returns_parse_error_for_empty_data() {
        let result = open_zip(b"");
        assert!(result.is_err());
        let err = result.unwrap_err();
        assert!(
            matches!(err, ConvertError::Parse(_)),
            "Expected Parse error, got: {err:?}"
        );
    }

    /// Info-ZIP, the `zip` command of Linux and macOS, writes the owner of a
    /// file into an extra field whose number the zip writer refuses to write.
    #[test]
    fn a_part_is_replaced_in_a_package_made_by_the_zip_command() {
        // An unassigned number of the same length, which the writer accepts,
        // stands for the "ux" field until the archive is complete.
        const STAND_IN: u16 = 0x7876;
        let mut options = zip::write::FullFileOptions::default();
        for central_directory_only in [false, true] {
            options
                .add_extra_field(
                    STAND_IN,
                    [1, 4, 0xF5, 1, 0, 0, 4, 20, 0, 0, 0],
                    central_directory_only,
                )
                .unwrap();
        }
        let mut writer = zip::ZipWriter::new(Cursor::new(Vec::new()));
        for (name, text) in [("kept.xml", "kept"), ("replaced.xml", "before")] {
            writer.start_file(name, options.clone()).unwrap();
            writer.write_all(text.as_bytes()).unwrap();
        }
        let mut package: Vec<u8> = writer.finish().unwrap().into_inner();
        for index in 0..package.len() - 1 {
            if package[index..index + 2] == STAND_IN.to_le_bytes() {
                package[index..index + 2].copy_from_slice(b"ux");
            }
        }

        let parts = HashMap::from([("replaced.xml".to_string(), b"after".to_vec())]);
        let replaced: Vec<u8> = replace_zip_parts(&mut open_zip(&package).unwrap(), &parts)
            .expect("the extra field does not matter");

        let mut archive = open_zip(&replaced).unwrap();
        for (name, expected) in [("kept.xml", "kept"), ("replaced.xml", "after")] {
            let mut entry = archive.by_name(name).unwrap();
            let mut text = String::new();
            std::io::Read::read_to_string(&mut entry, &mut text).unwrap();
            assert_eq!(text, expected);
            // Checked too because another crate of the workspace can turn on
            // the zip feature that lets the writer accept the field.
            assert!(entry.extra_data().is_none_or(|data| data.is_empty()));
        }
    }

    #[test]
    fn parse_err_creates_parse_variant_with_string_message() {
        let err = parse_err("something went wrong");
        match err {
            ConvertError::Parse(msg) => assert_eq!(msg, "something went wrong"),
            other => panic!("Expected Parse variant, got: {other:?}"),
        }
    }

    #[test]
    fn parse_err_works_with_format_display_types() {
        let io_error = std::io::Error::new(std::io::ErrorKind::NotFound, "file missing");
        let err = parse_err(format!("I/O failure: {io_error}"));
        match err {
            ConvertError::Parse(msg) => assert!(
                msg.contains("I/O failure") && msg.contains("file missing"),
                "Unexpected message: {msg}"
            ),
            other => panic!("Expected Parse variant, got: {other:?}"),
        }
    }

    #[test]
    fn parse_err_accepts_display_impl_directly() {
        // Verify it works with any Display implementor, not just String/&str
        let number: i32 = 42;
        let err = parse_err(number);
        match err {
            ConvertError::Parse(msg) => assert_eq!(msg, "42"),
            other => panic!("Expected Parse variant, got: {other:?}"),
        }
    }
}
