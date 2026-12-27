//! Write what a Strict package writes in its own way as a Transitional package does.
//!
//! ISO 29500 has two forms of WordprocessingML. Word can save either, and docx-rs and the
//! raw-XML scans know the names of the Transitional one.

use super::docx_toggles::{Edit, rewrite};

/// What the relationship types of a Strict package start with.
const STRICT_TYPES: &str = "http://purl.oclc.org/ooxml/officeDocument/relationships/";
const TRANSITIONAL_TYPES: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/";

/// The relationships part `xml` with the types of a Transitional package, or `None` when it
/// has no others. docx-rs finds the styles, the numbering, the headers, the footers and the
/// pictures by these types (issue #2243).
///
/// The types of the package properties differ in more than their start, so what they become
/// here is in neither form. Nothing looks for them.
pub(super) fn with_transitional_types(xml: &str) -> Option<String> {
    rewrite(xml, |xml| {
        let edits: Vec<Edit> = xml
            .match_indices(STRICT_TYPES)
            // The target of a link can be the same address.
            .filter(|(at, _)| {
                xml[..*at]
                    .trim_end_matches(['"', '\''])
                    .trim_end()
                    .strip_suffix('=')
                    .is_some_and(|name| name.trim_end().ends_with("Type"))
            })
            .map(|(at, types)| (at..at + types.len(), TRANSITIONAL_TYPES.to_string()))
            .collect();
        Some(edits)
    })
}

#[cfg(test)]
#[path = "docx_strict_forms_tests.rs"]
mod tests;
