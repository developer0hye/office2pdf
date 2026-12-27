//! Keep spaces out of the height of a line, as Word does.
//!
//! Measured in Word 16.118.1 for Mac (issue #2955). Spaces, tabs and ideographic spaces make
//! no line higher that holds anything else, whatever their size and face and whether or not
//! they are raised. A line of nothing but spaces is as high as the break or the paragraph mark
//! that ends it; spaces that a wide picture leaves alone on a line are as high as their font
//! (see `hold_picture_lines`). A no-break space counts like a letter.

use crate::ir::{InlineTextBox, LineBox, Run, TextStyle};

/// Take the room of their own from the spaces of `runs`, where they would change the height
/// of a line. `mark_style` is the style of the paragraph mark.
pub(super) fn leave_spaces_out_of_line_heights(
    runs: &mut Vec<Run>,
    mark_style: impl FnOnce() -> TextStyle,
) {
    if !runs.iter().any(is_blank) {
        return;
    }
    let mut start: usize = 0;
    while let Some(len) = runs[start..].iter().position(ends_a_line) {
        let end: usize = start + len;
        let break_style: TextStyle = runs[end].style.clone();
        let mark: Option<Run> = leave_spaces_out_of_line(&mut runs[start..=end], || break_style);
        start = end + 1;
        if let Some(mark) = mark {
            runs.insert(end, mark);
            start += 1;
        }
    }
    let mark: Option<Run> = leave_spaces_out_of_line(&mut runs[start..], mark_style);
    runs.extend(mark);
}

/// Whether `run` holds a break, after which the next run starts a line.
fn ends_a_line(run: &Run) -> bool {
    run.text.contains('\n')
}

/// The same for the runs of one `line`, up to its break. Where they are nothing but spaces
/// in another face than `end_style`, that of the break or of the paragraph mark, the run that
/// holds the line as high as that one.
fn leave_spaces_out_of_line(
    line: &mut [Run],
    end_style: impl FnOnce() -> TextStyle,
) -> Option<Run> {
    let is_open = |run: &Run| !ends_a_line(run) || run.text.starts_with('\n');
    if line.iter().any(Run::counts_in_line_height) {
        leave_spaces_out_beside_words(line);
        return None;
    }
    if !line.iter().any(is_blank) || !line.iter().all(|run| is_blank(run) || is_open(run)) {
        return None;
    }
    let end_style: TextStyle = end_style();
    let mut spaces = line.iter().filter(|run| is_blank(run));
    if spaces.all(|run| has_same_face(&run.style, &end_style)) {
        return None;
    }
    line.iter_mut()
        .filter(|run| is_blank(run))
        .for_each(take_room);
    Some(Run {
        text: String::new(),
        style: end_style,
        href: None,
        footnote: None,
        inline_box: Some(Box::new(InlineTextBox::paragraph_mark())),
    })
}

/// The same for the spaces beside words. One beside a word of its own face has no room to
/// lose, unless the word is raised or lowered and leaves its own.
fn leave_spaces_out_beside_words(line: &mut [Run]) {
    let mut word: Option<usize> = line.iter().position(Run::counts_in_line_height);
    for place in 0..line.len() {
        if line[place].counts_in_line_height() {
            word = Some(place);
        } else if let Some(word) = word
            && is_blank(&line[place])
            && !(line[word].inline_box.is_none()
                && line[word]
                    .style
                    .raise_pt
                    .is_none_or(|raise_pt| raise_pt == 0.0)
                && has_same_face(&line[place].style, &line[word].style))
        {
            take_room(&mut line[place]);
        }
    }
}

/// Whether `run` holds spaces only. Tabs are left out: they have no height of their own.
fn is_blank(run: &Run) -> bool {
    !run.text.is_empty() && !run.counts_in_line_height() && !run.text.contains(['\n', '\t'])
}

fn has_same_face(one: &TextStyle, other: &TextStyle) -> bool {
    one.font_family == other.font_family
        && one.east_asian_font_family == other.east_asian_font_family
        && one.font_size == other.font_size
}

fn take_room(run: &mut Run) {
    run.style.line_box = Some(LineBox {
        ascent_em: 0.0,
        descent_em: 0.0,
    });
}
