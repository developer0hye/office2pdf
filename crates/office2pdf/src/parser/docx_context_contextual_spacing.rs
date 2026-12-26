//! Per-paragraph `w:contextualSpacing`, resolved from the raw document and
//! style XML (issue #1684).
//!
//! The flag is Word's "Don't add space between paragraphs of the same style",
//! on by default in the built-in `ListParagraph` style. Native Word exports of
//! one-factor probes fixed how it acts:
//!
//! - It acts on its own paragraph only. A flagged paragraph drops its
//!   `w:after` when the next paragraph has the same style, and its `w:before`
//!   when the previous one does; the neighbour's own flag does not matter.
//! - "Same style" compares effective style ids. A missing or undefined
//!   `w:pStyle` means the default paragraph style, and a `w:basedOn` child is
//!   a different style from its parent.
//! - The flag inherits down the `w:basedOn` chain from `w:pPrDefault`, and a
//!   paragraph's own `w:val="0"` overrides its style's.
//! - A dropped `w:after` still offsets a `w:before` that survives below it:
//!   dropping 10pt above a kept 15pt leaves 5pt, and dropping 20pt leaves
//!   none. Word collapses the two gaps to their maximum by subtracting the
//!   `w:after` from the `w:before`, and the subtraction outlives the drop.
//!   With `w:doNotUseHTMLParagraphAutoSpacing` the gaps add up, so nothing is
//!   subtracted (see `docx_paragraph_gaps`).
//! - Neighbours are neighbours in document order, also across the edges of
//!   table cells: the paragraph above a table and the table's first one, the
//!   last paragraph of a cell and the first one of the next cell in the row.
//!   The gaps on the two sides of such an edge add up instead of collapsing,
//!   so no offset applies there.
//! - A row ends with a mark in the default paragraph style. It stands between
//!   the last paragraph of the row and the first one of the next row or below
//!   the table (issue #2889).
//!
//! The published `docx-rs` parses none of this, and reading a fork field would
//! make the crate unpublishable (issue #1041), so the flag is scanned from the
//! XML like `w:wordWrap`, and adjacency is read off the same element tree.
//!
//! Paragraphs are counted in document order exactly as the converter reaches
//! them, using the skip set and the drift-guarded cursor of
//! [`super::paragraph_cursor`] (issue #1689). The walk is this module's own
//! because the flag also needs the edges of table cells and rows, which no
//! other paragraph property reads.

use std::cell::RefCell;
use std::collections::HashMap;

use quick_xml::Reader;
use quick_xml::events::Event;

use super::paragraph_cursor::{
    ParagraphCursor, ScannedParagraph, attribute_value, is_skipped_subtree,
};
use super::paragraph_flag::{ParagraphFlagStyles, on_off_value};

/// What stands beside a paragraph in document order.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
enum Neighbour {
    /// The paragraph directly beside this one in the same flow.
    Paragraph(usize),
    /// A paragraph on the other side of the edge of a cell. Word drops both
    /// gaps across the edge (probe c25), but adds them rather than collapsing
    /// them when they stand (c26).
    ParagraphAcrossEdge(usize),
    /// A table's end-of-row mark, which has the default paragraph style and
    /// stands between the last paragraph of a row and the first one of the next
    /// row or below the table: a flagged default-style paragraph drops its gap
    /// toward it (probes c29/c30), one of another style keeps it (c23).
    RowEnd,
}

/// A `w:p` as this module's flow-aware scan saw it.
#[derive(Default)]
struct BodyParagraph {
    /// The paragraph's own `w:pStyle`, unresolved.
    style_id: Option<String>,
    /// The paragraph's own `w:contextualSpacing`, if it states one.
    contextual_spacing: Option<bool>,
    /// What its `w:before` meets.
    above: Option<Neighbour>,
    /// What its `w:after` meets.
    below: Option<Neighbour>,
}

fn scan_paragraphs(xml: &str) -> Vec<BodyParagraph> {
    let mut reader = Reader::from_str(xml);
    reader.config_mut().trim_text(true);
    let mut paragraphs: Vec<BodyParagraph> = Vec::new();
    // What came last in each open story: the body, and a text box in it.
    let mut stories: Vec<Option<Neighbour>> = Vec::new();
    let mut open_paragraphs: Vec<usize> = Vec::new();
    let mut in_body = false;
    let mut in_paragraph_properties = false;
    let mut skipped_depth: usize = 0;

    // The next paragraph is on the other side of the edge of a cell.
    fn cross_edge(stories: &mut [Option<Neighbour>]) {
        if let Some(last) = stories.last_mut()
            && let Some(Neighbour::Paragraph(above)) = *last
        {
            *last = Some(Neighbour::ParagraphAcrossEdge(above));
        }
    }

    loop {
        let (element, is_empty) = match reader.read_event() {
            Ok(Event::Start(element)) => (element, false),
            Ok(Event::Empty(element)) => (element, true),
            Ok(Event::End(element)) => {
                let name = element.local_name();
                if skipped_depth > 0 {
                    skipped_depth -= usize::from(is_skipped_subtree(name.as_ref()));
                    continue;
                }
                match name.as_ref() {
                    b"body" => {
                        in_body = false;
                        stories.pop();
                    }
                    b"txbxContent" if in_body => {
                        stories.pop();
                    }
                    b"tc" if in_body => cross_edge(&mut stories),
                    b"tr" if in_body => {
                        if let Some(last) = stories.last_mut() {
                            if let Some(
                                Neighbour::Paragraph(above) | Neighbour::ParagraphAcrossEdge(above),
                            ) = *last
                            {
                                paragraphs[above].below = Some(Neighbour::RowEnd);
                            }
                            *last = Some(Neighbour::RowEnd);
                        }
                    }
                    b"p" if in_body => {
                        if let Some(index) = open_paragraphs.pop()
                            && let Some(last) = stories.last_mut()
                        {
                            *last = Some(Neighbour::Paragraph(index));
                        }
                        in_paragraph_properties = false;
                    }
                    b"pPr" => in_paragraph_properties = false,
                    _ => {}
                }
                continue;
            }
            Ok(Event::Eof) | Err(_) => break,
            _ => continue,
        };
        let name = element.local_name();
        if skipped_depth > 0 || is_skipped_subtree(name.as_ref()) {
            skipped_depth += usize::from(!is_empty && is_skipped_subtree(name.as_ref()));
            continue;
        }
        match name.as_ref() {
            b"body" if !is_empty => {
                in_body = true;
                stories.push(None);
            }
            b"txbxContent" if in_body && !is_empty => stories.push(None),
            b"tbl" if in_body => cross_edge(&mut stories),
            b"p" if in_body => {
                let index: usize = paragraphs.len();
                let above: Option<Neighbour> = stories.last().copied().flatten();
                match above {
                    Some(Neighbour::Paragraph(above)) => {
                        paragraphs[above].below = Some(Neighbour::Paragraph(index));
                    }
                    Some(Neighbour::ParagraphAcrossEdge(above)) => {
                        paragraphs[above].below = Some(Neighbour::ParagraphAcrossEdge(index));
                    }
                    Some(Neighbour::RowEnd) | None => {}
                }
                paragraphs.push(BodyParagraph {
                    above,
                    ..BodyParagraph::default()
                });
                if is_empty {
                    if let Some(last) = stories.last_mut() {
                        *last = Some(Neighbour::Paragraph(index));
                    }
                } else {
                    open_paragraphs.push(index);
                }
            }
            b"pPr" if !is_empty && !open_paragraphs.is_empty() => {
                in_paragraph_properties = true;
            }
            b"pStyle" if in_paragraph_properties => {
                if let Some(&index) = open_paragraphs.last() {
                    paragraphs[index].style_id = attribute_value(&reader, &element, b"val");
                }
            }
            b"contextualSpacing" if in_paragraph_properties => {
                if let Some(&index) = open_paragraphs.last() {
                    paragraphs[index].contextual_spacing = Some(on_off_value(&reader, &element));
                }
            }
            _ => {}
        }
    }

    paragraphs
}

/// What the flag does to one paragraph.
#[derive(Debug, Default, PartialEq, Eq)]
struct ParagraphContextualRule {
    drops_before: bool,
    drops_after: bool,
    /// The paragraph above in the same cell or story, when it dropped its
    /// `w:after` toward this one.
    after_dropped_above: Option<usize>,
}

fn resolve_rules(
    paragraphs: Vec<BodyParagraph>,
    sheet: &ParagraphFlagStyles,
) -> Vec<ScannedParagraph<ParagraphContextualRule>> {
    let style_ids: Vec<Option<&str>> = paragraphs
        .iter()
        .map(|paragraph| sheet.effective_style_id(paragraph.style_id.as_deref()))
        .collect();
    let flags: Vec<bool> = paragraphs
        .iter()
        .map(|paragraph| sheet.resolve(paragraph.style_id.as_deref(), paragraph.contextual_spacing))
        .collect();
    let row_end_style_id: Option<&str> = sheet.effective_style_id(None);

    let has_style_of = |index: usize, neighbour: Option<Neighbour>| match neighbour {
        Some(Neighbour::Paragraph(other) | Neighbour::ParagraphAcrossEdge(other)) => {
            style_ids[other] == style_ids[index]
        }
        Some(Neighbour::RowEnd) => style_ids[index] == row_end_style_id,
        None => false,
    };

    let drops_after: Vec<bool> = paragraphs
        .iter()
        .enumerate()
        .map(|(index, paragraph)| flags[index] && has_style_of(index, paragraph.below))
        .collect();
    paragraphs
        .iter()
        .enumerate()
        .map(|(index, paragraph)| ScannedParagraph {
            style_id: paragraph.style_id.clone(),
            value: ParagraphContextualRule {
                drops_before: flags[index] && has_style_of(index, paragraph.above),
                drops_after: drops_after[index],
                // `drops_after[above]` already means the paragraph above
                // shares this one's style, because this is what it meets.
                after_dropped_above: match paragraph.above {
                    Some(Neighbour::Paragraph(above)) if drops_after[above] => Some(above),
                    _ => None,
                },
            },
        })
        .collect()
}

/// `w:contextualSpacing` for every paragraph of `document.xml`, consumed once
/// per converted `w:p` like the other paragraph cursors.
///
/// TODO(header/footer paragraphs): top-level story paragraphs bypass this
/// cursor, so their flagged paragraphs still keep every gap. Tables use the
/// story's independent conversion context and consume their cursor entries.
pub(in super::super) struct ContextualSpacingContext {
    rules: ParagraphCursor<ParagraphContextualRule>,
    /// Each dropped `w:after` as it stood before the drop, for the offset it
    /// still applies to the `w:before` below it.
    dropped_space_after: RefCell<HashMap<usize, f64>>,
    /// Whether the gaps of neighbours add up, so that a `w:before` does not
    /// overlap the dropped `w:after` above it.
    gaps_add_up: bool,
}

impl ContextualSpacingContext {
    pub(in super::super) fn from_xml(document_xml: Option<&str>, styles_xml: Option<&str>) -> Self {
        let rules = match document_xml {
            Some(document_xml) => {
                let paragraphs = scan_paragraphs(document_xml);
                // A header or footer has no body, so its context need not read the styles.
                let sheet = styles_xml
                    .filter(|_| !paragraphs.is_empty())
                    .map(|xml| ParagraphFlagStyles::scan(xml, b"contextualSpacing"))
                    .unwrap_or_default();
                resolve_rules(paragraphs, &sheet)
            }
            None => Vec::new(),
        };
        Self {
            rules: ParagraphCursor::new("w:contextualSpacing", rules),
            dropped_space_after: RefCell::new(HashMap::new()),
            gaps_add_up: false,
        }
    }

    pub(in super::super) fn with_gaps_that_add_up(mut self, gaps_add_up: bool) -> Self {
        self.gaps_add_up = gaps_add_up;
        self
    }

    /// The next paragraph's share of the context. Must be called exactly once
    /// per converted `w:p`, with that paragraph's `w:pStyle`.
    pub(in super::super) fn next_paragraph(
        &self,
        style_id: Option<&str>,
    ) -> ParagraphContextualSpacing<'_> {
        ParagraphContextualSpacing {
            context: self,
            index: self.rules.next(style_id).map(|(index, _)| index),
        }
    }
}

/// One converted paragraph's handle on [`ContextualSpacingContext`].
#[derive(Clone, Copy)]
pub(in super::super) struct ParagraphContextualSpacing<'a> {
    context: &'a ContextualSpacingContext,
    index: Option<usize>,
}

impl ParagraphContextualSpacing<'_> {
    /// Drop the resolved gaps the flag suppresses, and offset a surviving
    /// `w:before` by the dropped `w:after` above it.
    pub(in super::super) fn apply(
        self,
        space_before: &mut Option<f64>,
        space_after: &mut Option<f64>,
    ) {
        let Some(index) = self.index else {
            return;
        };
        let rule: &ParagraphContextualRule = self.context.rules.get(index);
        if rule.drops_after
            && let Some(after) = space_after.replace(0.0)
        {
            self.context
                .dropped_space_after
                .borrow_mut()
                .insert(index, after);
        }
        if rule.drops_before {
            if space_before.is_some() {
                *space_before = Some(0.0);
            }
        } else if !self.context.gaps_add_up
            && let Some(above) = rule.after_dropped_above
            && let Some(before) = *space_before
            && let Some(dropped) = self
                .context
                .dropped_space_after
                .borrow()
                .get(&above)
                .copied()
        {
            *space_before = Some((before - dropped).max(0.0));
        }
    }
}

#[cfg(test)]
#[path = "docx_context_contextual_spacing_tests.rs"]
mod tests;
