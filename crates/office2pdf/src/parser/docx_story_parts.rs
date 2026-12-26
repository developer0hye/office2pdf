//! Rewrite what docx-rs cannot read, or reads with other values than Word's, in the
//! parts that hold paragraphs.
//!
//! docx-rs and the raw-XML scans both read the rewritten package. They count the
//! same paragraphs and runs that way.

use std::borrow::Cow;
use std::collections::HashMap;
use std::io::{Cursor, Read};

use zip::ZipArchive;

use super::docx_math::Equations;
use super::{
    docx_contents_links, docx_page_setup, docx_run_characters, docx_sequence_fields,
    docx_vml_pictures,
};
use crate::error::ConvertError;

/// The package `data` with the characters of [`docx_run_characters`] as text, the shapes
/// of [`docx_vml_pictures`], the contents entries of [`docx_contents_links`] without their
/// link style, the numbers of [`docx_sequence_fields`], the page setup of
/// [`docx_page_setup`] and a mark for each of its equations.
pub(super) fn rewrite(data: &[u8]) -> Result<(Cow<'_, [u8]>, Equations), ConvertError> {
    let mut equations = Equations::default();
    let Ok(mut archive) = super::open_zip(data) else {
        return Ok((Cow::Borrowed(data), equations));
    };
    let mut parts: HashMap<String, Vec<u8>> = HashMap::new();
    let names: Vec<String> = (0..archive.len())
        .filter_map(|index| Some(archive.by_index_raw(index).ok()?.name().ok()?.into_owned()))
        .filter(|name| holds_story_text(name))
        .collect();
    let link_styles: Vec<String> = read_part(&mut archive, "word/styles.xml")
        .map(|styles| docx_contents_links::link_style_ids(&styles))
        .unwrap_or_default();
    for name in names {
        let Some(xml) = read_part(&mut archive, &name) else {
            continue;
        };
        let mut rewritten: Option<String> = docx_run_characters::as_text(&xml);
        let with_shapes: Option<String> =
            docx_vml_pictures::with_shapes(rewritten.as_deref().unwrap_or(&xml));
        rewritten = with_shapes.or(rewritten);
        rewritten = docx_contents_links::without_link_styles(
            rewritten.as_deref().unwrap_or(&xml),
            &link_styles,
        )
        .or(rewritten);
        if name == "word/document.xml" {
            if docx_sequence_fields::may_have_fields(&xml) {
                let headings = docx_sequence_fields::heading_levels(
                    &read_part(&mut archive, "word/styles.xml").unwrap_or_default(),
                );
                let with_numbers: Option<String> = docx_sequence_fields::with_current_numbers(
                    rewritten.as_deref().unwrap_or(&xml),
                    &headings,
                );
                rewritten = with_numbers.or(rewritten);
            }
            let with_page_setup: Option<String> =
                docx_page_setup::with_word_defaults(rewritten.as_deref().unwrap_or(&xml));
            rewritten = with_page_setup.or(rewritten);
        }
        let marked: Option<String> = equations.mark_part(rewritten.as_deref().unwrap_or(&xml));
        if let Some(rewritten) = marked.or(rewritten) {
            parts.insert(name, rewritten.into_bytes());
        }
    }
    if parts.is_empty() {
        return Ok((Cow::Borrowed(data), equations));
    }
    equations.set_default_alignment(read_part(&mut archive, "word/settings.xml").as_deref());
    tracing::debug!(
        format = "DOCX",
        equations = equations.len(),
        parts = parts.len(),
        "Rewrote parts for docx-rs"
    );
    let rewritten: Vec<u8> = super::replace_zip_parts(&mut archive, &parts)?;
    Ok((Cow::Owned(rewritten), equations))
}

fn read_part(archive: &mut ZipArchive<Cursor<&[u8]>>, name: &str) -> Option<String> {
    let mut xml = String::new();
    archive.by_name(name).ok()?.read_to_string(&mut xml).ok()?;
    Some(xml)
}

/// Whether the part `name` holds paragraphs that this converter reads.
fn holds_story_text(name: &str) -> bool {
    name.strip_prefix("word/")
        .and_then(|name| name.strip_suffix(".xml"))
        .is_some_and(|part| {
            matches!(part, "document" | "footnotes" | "endnotes")
                || part.starts_with("header")
                || part.starts_with("footer")
        })
}

#[cfg(test)]
#[path = "docx_story_parts_tests.rs"]
mod tests;
