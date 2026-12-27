//! Rewrite what docx-rs cannot read, or reads with other values than Word's: the forms of
//! [`docx_strict_forms`] in the parts of the package, what the parts that hold paragraphs
//! say otherwise than Word does, and the list levels that hide their labels.
//!
//! docx-rs and the raw-XML scans both read the rewritten package. They count the
//! same paragraphs and runs that way.

use std::borrow::Cow;
use std::collections::HashMap;
use std::io::{Cursor, Read};

use zip::ZipArchive;

use super::docx_auto_spacing::AutoSpacing;
use super::docx_hidden_text::{self, HiddenText};
use super::docx_math::Equations;
use super::docx_small_capitals::SmallCapitals;
use super::{
    docx_contents_links, docx_form_fields, docx_page_setup, docx_picture_extensions,
    docx_raised_text, docx_run_characters, docx_sequence_fields, docx_strict_forms,
    docx_vml_pictures,
};
use crate::error::ConvertError;

/// The package `data` without the forms of [`docx_strict_forms`], with the form fields of
/// [`docx_form_fields`] and the characters of [`docx_run_characters`] as text, the numbers
/// of [`docx_sequence_fields`], without the text of [`docx_hidden_text`], with the shapes of
/// [`docx_vml_pictures`], the contents entries of [`docx_contents_links`] without their link
/// style, the pictures without the extensions of [`docx_picture_extensions`], the page setup
/// of [`docx_page_setup`], the margins of [`AutoSpacing`], the marks of
/// [`super::docx_small_capitals`] and [`docx_raised_text`], and a mark for each of its
/// equations.
pub(super) fn rewrite(data: &[u8]) -> Result<(Cow<'_, [u8]>, Equations), ConvertError> {
    let mut equations = Equations::default();
    let Ok(mut archive) = super::open_zip(data) else {
        return Ok((Cow::Borrowed(data), equations));
    };
    let mut parts: HashMap<String, Vec<u8>> = HashMap::new();
    let names: Vec<String> = (0..archive.len())
        .filter_map(|index| Some(archive.by_index_raw(index).ok()?.name().ok()?.into_owned()))
        .collect();
    for name in names.iter().filter(|name| name.ends_with(".rels")) {
        if let Some(rewritten) = read_part(&mut archive, name)
            .and_then(|xml| docx_strict_forms::with_transitional_types(&xml))
        {
            parts.insert(name.clone(), rewritten.into_bytes());
        }
    }
    let styles: String =
        read_plain_part(&mut archive, "word/styles.xml", &mut parts).unwrap_or_default();
    let settings: String =
        read_plain_part(&mut archive, "word/settings.xml", &mut parts).unwrap_or_default();
    let hidden_text = HiddenText::new(&styles);
    let auto_spacing = AutoSpacing::new(&styles, &settings);
    let small_capitals = SmallCapitals::new(&styles);
    let link_styles: Vec<String> = docx_contents_links::link_style_ids(&styles);
    if let Some(rewritten) = docx_raised_text::mark(&styles) {
        parts.insert("word/styles.xml".to_string(), rewritten.into_bytes());
    }
    let numbering: &str = "word/numbering.xml";
    if let Some(rewritten) = read_plain_part(&mut archive, numbering, &mut parts)
        .and_then(|xml| docx_hidden_text::remove_labels(&xml))
    {
        parts.insert(numbering.to_string(), rewritten.into_bytes());
    }
    for name in names.into_iter().filter(|name| holds_story_text(name)) {
        let Some(xml) = read_plain_part(&mut archive, &name, &mut parts) else {
            continue;
        };
        let is_document: bool = name == "word/document.xml";
        // Before the hidden text goes, so that it takes the hidden ones along.
        let mut rewritten: Option<String> = docx_form_fields::as_text(&xml);
        // Before the hidden text goes, because its fields count.
        if is_document && docx_sequence_fields::may_have_fields(&xml) {
            let headings = docx_sequence_fields::heading_levels(&styles);
            rewritten = docx_sequence_fields::with_current_numbers(
                rewritten.as_deref().unwrap_or(&xml),
                &headings,
            )
            .or(rewritten);
        }
        // Before the rest, so that nothing is made of what is hidden.
        rewritten = hidden_text
            .remove_from(rewritten.as_deref().unwrap_or(&xml), is_document)
            .or(rewritten);
        rewritten =
            docx_run_characters::as_text(rewritten.as_deref().unwrap_or(&xml)).or(rewritten);
        rewritten =
            docx_vml_pictures::with_shapes(rewritten.as_deref().unwrap_or(&xml)).or(rewritten);
        rewritten = docx_contents_links::without_link_styles(
            rewritten.as_deref().unwrap_or(&xml),
            &link_styles,
        )
        .or(rewritten);
        rewritten =
            docx_picture_extensions::without_later_extensions(rewritten.as_deref().unwrap_or(&xml))
                .or(rewritten);
        if is_document {
            rewritten = docx_page_setup::with_word_defaults(rewritten.as_deref().unwrap_or(&xml))
                .or(rewritten);
        }
        // After the hidden text goes, because the margins depend on the neighbours.
        rewritten = auto_spacing
            .state_in(rewritten.as_deref().unwrap_or(&xml))
            .or(rewritten);
        // After the passes above, which look into the runs.
        rewritten = small_capitals
            .mark_runs(rewritten.as_deref().unwrap_or(&xml))
            .or(rewritten);
        rewritten = docx_raised_text::mark(rewritten.as_deref().unwrap_or(&xml)).or(rewritten);
        let marked: Option<String> = equations.mark_part(rewritten.as_deref().unwrap_or(&xml));
        if let Some(rewritten) = marked.or(rewritten) {
            parts.insert(name, rewritten.into_bytes());
        }
    }
    if parts.is_empty() {
        return Ok((Cow::Borrowed(data), equations));
    }
    equations.set_default_alignment(Some(&settings));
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

/// The part `name` with the values that the rest of the parser knows, which go into `parts`
/// where the package has others.
fn read_plain_part(
    archive: &mut ZipArchive<Cursor<&[u8]>>,
    name: &str,
    parts: &mut HashMap<String, Vec<u8>>,
) -> Option<String> {
    let xml: String = read_part(archive, name)?;
    let Some(plain) = docx_strict_forms::with_plain_values(&xml) else {
        return Some(xml);
    };
    parts.insert(name.to_string(), plain.clone().into_bytes());
    Some(plain)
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
