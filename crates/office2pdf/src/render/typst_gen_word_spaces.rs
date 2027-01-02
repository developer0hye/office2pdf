//! Word leaves trailing spaces out of wrapping and alignment (#2447, #2953).
//! Determine which spaces end a line before splitting the run list at tabs.

use std::borrow::Cow;

use super::GenCtx;
use crate::ir::{HFInline, Run, WordTrailingSpaces};

impl GenCtx {
    pub(super) fn line_runs<'a>(&self, runs: &'a [Run]) -> Cow<'a, [Run]> {
        for_layout(
            runs,
            self.word_trailing_spaces,
            |run| Some(run),
            |run| Some(run),
        )
    }

    pub(super) fn story_line<'a>(&self, elements: &'a [HFInline]) -> Cow<'a, [HFInline]> {
        for_layout(
            elements,
            self.word_trailing_spaces,
            |element| match element {
                HFInline::Run(run) => Some(run),
                _ => None,
            },
            |element| match element {
                HFInline::Run(run) => Some(run),
                _ => None,
            },
        )
    }
}

/// A run can end in spaces that belong between two words. Defer changing
/// their width until a break or the paragraph mark confirms they end the
/// line. Keep the source runs intact for fields, headings and other uses.
fn for_layout<T: Clone>(
    items: &[T],
    options: Option<WordTrailingSpaces>,
    read: fn(&T) -> Option<&Run>,
    write: fn(&mut T) -> Option<&mut Run>,
) -> Cow<'_, [T]> {
    let Some(options) = options.filter(|options| !options.wrap) else {
        return Cow::Borrowed(items);
    };
    let mut result = Cow::Borrowed(items);
    let mut occupied = false;
    let mut pending = None;
    let finish = |result: &mut Cow<'_, [T]>, start: Option<usize>, end: usize| {
        if let Some(start) = start {
            for run in result.to_mut()[start..end].iter_mut().filter_map(write) {
                run.text.truncate(run.text.trim_end_matches(' ').len());
            }
        }
    };

    for (index, item) in items.iter().enumerate() {
        let Some(run) = read(item).filter(|run| run.inline_box.is_none() && run.footnote.is_none())
        else {
            pending = None;
            occupied = true;
            continue;
        };
        let keep = options.underline && run.style.underline == Some(true);
        let text = &run.text;
        let last = if let Some((first, rest)) = text.split_once('\n') {
            if first.is_empty() || (!keep && first.trim_end_matches(' ').is_empty()) {
                finish(&mut result, pending, index);
            }
            if !keep && text.contains(" \n") {
                let output = write(&mut result.to_mut()[index]).expect("a text run");
                output.text = before_breaks(text, occupied);
            }
            pending = None;
            occupied = false;
            rest.rsplit_once('\n').map_or(rest, |(_, last)| last)
        } else {
            text.as_str()
        };
        if !last.is_empty() && (keep || !last.trim_end_matches(' ').is_empty()) {
            pending = None;
            occupied = true;
        }
        // A line of spaces alone still takes the height of its mark (#2955).
        if occupied && !keep && last.ends_with(' ') {
            pending.get_or_insert(index);
        }
    }
    finish(&mut result, pending, items.len());
    result
}

/// A `w:br` may share a run with both the preceding and following text.
fn before_breaks(mut text: &str, mut occupied: bool) -> String {
    let mut result = String::with_capacity(text.len());
    while let Some((line, rest)) = text.split_once('\n') {
        let trimmed = line.trim_end_matches(' ');
        result.push_str(if occupied || !trimmed.is_empty() {
            trimmed
        } else {
            line
        });
        result.push('\n');
        occupied = false;
        text = rest;
    }
    result.push_str(text);
    result
}
