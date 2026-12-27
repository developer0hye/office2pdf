//! Lists in the text boxes and table cells of a slide.
//!
//! PowerPoint has no lists, only paragraphs that start with a marker. Each has the line box
//! of its own text and its own indent and alignment, and between two of them stands the
//! `a:spcAft` of the upper one plus the `a:spcBef` of the lower one, whatever their levels.
//! Measured in PowerPoint for Mac 16.118 (issues #928, #934 and #2984).

use std::borrow::Cow;
use std::collections::BTreeMap;

use super::super::text::paragraph_font_size_pt;
use super::*;

/// The number of the last item on each level of a list.
#[derive(Default)]
struct LevelNumbers(BTreeMap<u32, u32>);

impl LevelNumbers {
    /// The number of the next item on `level`. A level goes on below deeper items and starts
    /// again below a shallower one.
    fn next(&mut self, level: u32, start_at: Option<u32>) -> u32 {
        self.0.retain(|used_level, _| *used_level <= level);
        let number: u32 = start_at
            .or_else(|| self.0.get(&level).map(|number| number.saturating_add(1)))
            .unwrap_or(1);
        self.0.insert(level, number);
        number
    }
}

/// Write a list. Without a `baseline_mode`, as in a table cell, its lines stay where the
/// layout puts them.
pub(in crate::render::typst_gen) fn generate_slide_list(
    out: &mut String,
    list: &List,
    available_width_pt: Option<f64>,
    baseline_mode: Option<PowerPointBaselineMode>,
) {
    let paragraphs: Vec<&Paragraph> = list.items.iter().flat_map(|item| &item.content).collect();
    let (Some(first), Some(last)) = (paragraphs.first(), paragraphs.last()) else {
        return;
    };
    // Typst's own block spacing would come in where a gap is not stated.
    let _ = writeln!(
        out,
        "#block(above: {}pt, below: {}pt)[#context {{ set par(spacing: 0pt); [",
        format_f64(first.style.space_before.unwrap_or(0.0)),
        format_f64(last.style.space_after.unwrap_or(0.0)),
    );
    let mut numbers = LevelNumbers::default();
    let mut above: Option<&Paragraph> = None;
    for item in &list.items {
        let level_style: EffectiveListStyle<'_> = list_style_for_level(list, item.level);
        for (index, paragraph) in item.content.iter().enumerate() {
            if let Some(above) = above {
                write_gap_between(out, above, paragraph);
            }
            let is_blank: bool = is_pptx_blank_list_item(paragraph);
            let marker: String = if index > 0 || is_blank {
                String::new()
            } else {
                let number: u32 = match level_style.kind {
                    ListKind::Ordered => numbers.next(item.level, item.start_at),
                    ListKind::Unordered => 0,
                };
                fixed_text_list_marker(level_style.kind, &level_style, number, &paragraph.runs)
            };
            let baseline_snap: Option<PowerPointBaselineSnap> = baseline_mode
                .filter(|_| !is_blank)
                .and_then(|mode| mode.for_paragraph(&paragraph.runs, &paragraph.style));
            if let Some(snap) = baseline_snap {
                snap.write_open(out);
            }
            write_fixed_text_list_item(
                out,
                paragraph,
                &level_style,
                &marker,
                fixed_text_list_alignment(&paragraph.style),
                available_width_pt,
                line_settings(paragraph).as_deref(),
            );
            if baseline_snap.is_some() {
                out.push(']');
            }
            out.push('\n');
            above = Some(paragraph);
        }
    }
    out.push_str("] }\n]\n");
}

/// The line box of an item and the settings of its paragraph. `None` where the metrics of
/// its face are unknown.
fn line_settings(paragraph: &Paragraph) -> Option<String> {
    let mut settings: String = powerpoint_line_height_settings(&paragraph.runs, &paragraph.style)?;
    if matches!(paragraph.style.alignment, Some(Alignment::Justify)) {
        write_justification_settings(&mut settings, &paragraph.runs, true);
        write_slide_line_break_settings(&mut settings, &paragraph.style);
    }
    write_text_direction_setting(&mut settings, &paragraph.style);
    Some(settings)
}

fn write_gap_between(out: &mut String, above: &Paragraph, below: &Paragraph) {
    // A line without PowerPoint's box is only as high as its letters.
    if powerpoint_line_height_settings(&above.runs, &above.style).is_none() {
        let _ = writeln!(
            out,
            "#v({}pt)",
            format_f64(fixed_text_list_leading_pt(
                &above.style,
                paragraph_font_size_pt(&above.runs),
            )),
        );
    }
    let gap_pt: f64 =
        above.style.space_after.unwrap_or(0.0) + below.style.space_before.unwrap_or(0.0);
    if gap_pt > 0.0 {
        let _ = writeln!(out, "#v({}pt)", format_f64(gap_pt));
    }
}

/// The blocks of a slide's text box with the whole gap between two paragraphs above the
/// lower one. Of a gap below one block and a gap above the next Typst keeps the larger;
/// PowerPoint adds them.
pub(in crate::render::typst_gen) fn with_added_paragraph_gaps(
    blocks: &[Block],
) -> Cow<'_, [Block]> {
    let mut added: Cow<'_, [Block]> = Cow::Borrowed(blocks);
    for index in 1..blocks.len() {
        let after_pt: f64 = last_paragraph(&blocks[index - 1])
            .and_then(|paragraph| paragraph.style.space_after)
            .unwrap_or(0.0);
        let before_pt: f64 = first_paragraph(&blocks[index])
            .and_then(|paragraph| paragraph.style.space_before)
            .unwrap_or(0.0);
        if after_pt > 0.0
            && before_pt > 0.0
            && let Some(paragraph) = first_paragraph_mut(&mut added.to_mut()[index])
        {
            paragraph.style.space_before = Some(after_pt + before_pt);
        }
    }
    added
}

fn first_paragraph(block: &Block) -> Option<&Paragraph> {
    match block {
        Block::Paragraph(paragraph) => Some(paragraph),
        Block::List(list) => list.items.first()?.content.first(),
        _ => None,
    }
}

fn first_paragraph_mut(block: &mut Block) -> Option<&mut Paragraph> {
    match block {
        Block::Paragraph(paragraph) => Some(paragraph),
        Block::List(list) => list.items.first_mut()?.content.first_mut(),
        _ => None,
    }
}

fn last_paragraph(block: &Block) -> Option<&Paragraph> {
    match block {
        Block::Paragraph(paragraph) => Some(paragraph),
        Block::List(list) => list.items.last()?.content.last(),
        _ => None,
    }
}
