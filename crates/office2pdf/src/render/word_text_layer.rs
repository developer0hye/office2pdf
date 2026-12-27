//! Give the text of the finished pages the characters that Word writes.
//!
//! Some characters serve the layout only and leave the text here, after which it
//! can be searched and copied like that of a PDF from Word:
//!
//! - Word draws a hyphen at which no line ends as the ordinary hyphen of the
//!   font. U+2011 cannot stand for it: Arial, Aptos and most other fonts have no
//!   glyph for it, so Typst would draw one of another font. The DOCX parser
//!   writes [`NO_BREAK_HYPHEN`] instead, whose word joiner keeps the line
//!   together (issue #2431).
//! - A [`HYPHEN_GUARD`] keeps Typst from repeating the hyphen before it at the start of
//!   the next line (issue #2409).
//! - A line may end after every hyphen in Word, and none after a slash or another mark
//!   inside a word. A [`ZERO_WIDTH_SPACE`] or a word joiner behind the character
//!   tells Typst so (issues #2421, #3041 and #2297).
//! - A soft hyphen shows only where a line ends at it. Word writes a hyphen there
//!   and nothing for the others.
//! - A glyph of a symbol font has a private character, and PDF/A-2a, 3a and 4
//!   allow none. Word writes the number of the glyph (issue #2947).
//!
//! The bookmarks of the PDF take their text from the headings, not from the pages.

use typst::foundations::Content;
use typst::introspection::Tag;
use typst::layout::{Frame, FrameItem, Point};
use typst::model::HeadingElem;
use typst::text::{Glyph, TextElem, TextItem};
use typst_layout::Page;

use crate::symbol_fonts::{is_symbol_character, is_symbol_font, number_character};

/// Draws nothing and has no width, but no line ends at either side of it.
pub(crate) const WORD_JOINER: char = '\u{2060}';

/// A hyphen of the font at which no line ends.
pub(crate) const NO_BREAK_HYPHEN: &str = "-\u{2060}";

/// A character after a hyphen that hides it from Typst: a variation selector, which
/// draws nothing, has no width and belongs to the character before it.
pub(crate) const HYPHEN_GUARD: char = '\u{FE00}';

/// Draws nothing and has no width, and a line may end at it.
pub(crate) const ZERO_WIDTH_SPACE: char = '\u{200B}';

/// A place in a word at which a line may end, with a hyphen.
pub(crate) const SOFT_HYPHEN: &str = "\u{AD}";

/// The hyphens after which Word may end a line. It draws both with the same glyph.
pub(crate) fn is_hyphen(character: char) -> bool {
    matches!(character, '-' | '\u{2010}')
}

/// Whether `mark` serves the layout alone where it follows `character`.
fn is_layout_mark(mark: char, character: char) -> bool {
    match mark {
        ZERO_WIDTH_SPACE => is_hyphen(character),
        // `typst_gen_word_line_ends` writes it after these.
        WORD_JOINER => is_hyphen(character) || "/?!…}|:;,.)]%‰°\\$€£+±−№".contains(character),
        // The third w of an address, see `typst_gen_word_line_ends`.
        HYPHEN_GUARD => is_hyphen(character) || character == 'w',
        _ => false,
    }
}

pub(super) fn write_text_as_word_does(pages: &mut [Page]) {
    for page in pages {
        rewrite_frame(&mut page.frame);
    }
}

fn rewrite_frame(frame: &mut Frame) {
    if !holds_layout_characters(frame) {
        return;
    }
    let mut items: Vec<(Point, FrameItem)> = frame.items().cloned().collect();
    for (_, item) in &mut items {
        match item {
            FrameItem::Group(group) => rewrite_frame(&mut group.frame),
            FrameItem::Text(text) => rewrite_item(text),
            FrameItem::Tag(Tag::Start(element, _)) => rewrite_heading(element),
            _ => {}
        }
    }
    frame.clear();
    frame.push_multiple(items);
}

fn holds_layout_characters(frame: &Frame) -> bool {
    frame.items().any(|(_, item)| match item {
        FrameItem::Group(group) => holds_layout_characters(&group.frame),
        FrameItem::Text(text) => has_layout_characters(&text.text, is_of_symbol_font(text)),
        FrameItem::Tag(Tag::Start(element, _)) => element
            .to_packed::<HeadingElem>()
            .is_some_and(|heading| has_layout_characters(&heading.body.plain_text(), false)),
        _ => false,
    })
}

fn rewrite_heading(element: &mut Content) {
    let Some(heading) = element.to_packed_mut::<HeadingElem>() else {
        return;
    };
    let text = heading.body.plain_text();
    if has_layout_characters(&text, false) {
        let (written, _) = text_of_word(&text, false, |_| false);
        heading.body = TextElem::packed(written);
    }
}

fn is_of_symbol_font(text: &TextItem) -> bool {
    is_symbol_font(&text.font.info().family)
}

fn has_layout_characters(text: &str, is_symbol_font: bool) -> bool {
    text.contains([WORD_JOINER, HYPHEN_GUARD, ZERO_WIDTH_SPACE])
        || text.contains(SOFT_HYPHEN)
        || (is_symbol_font && text.contains(is_symbol_character))
}

fn rewrite_item(text: &mut TextItem) {
    let is_symbol_font: bool = is_of_symbol_font(text);
    if !has_layout_characters(&text.text, is_symbol_font) {
        return;
    }
    // Typst draws a soft hyphen at the end of a line with this glyph. A letter can
    // stand for the soft hyphen before it, too.
    let hyphen: Option<u16> = text.font.ttf().glyph_index('-').map(|glyph| glyph.0);
    let shows = |start: usize| -> bool {
        text.glyphs
            .iter()
            .any(|glyph| glyph.range().start == start && Some(glyph.id) == hyphen)
    };
    let (written, starts) = text_of_word(&text.text, is_symbol_font, shows);
    let moved = |position: u16| -> u16 {
        starts[starts.partition_point(|&(start, _)| start < usize::from(position))].1 as u16
    };
    let mut glyphs: Vec<Glyph> = Vec::with_capacity(text.glyphs.len());
    for mut glyph in std::mem::take(&mut text.glyphs) {
        glyph.range = moved(glyph.range.start)..moved(glyph.range.end);
        if !glyph.range.is_empty() {
            glyphs.push(glyph);
        } else if let Some(hyphen) = glyphs.last_mut() {
            hyphen.x_advance += glyph.x_advance;
        }
    }
    text.glyphs = glyphs;
    text.text = written.into();
}

/// `text` as Word writes it, and where each character of `text`, and its end,
/// starts in both. `shows` tells whether the soft hyphen at a place is drawn.
fn text_of_word(
    text: &str,
    is_symbol_font: bool,
    shows: impl Fn(usize) -> bool,
) -> (String, Vec<(usize, usize)>) {
    let mut written = String::with_capacity(text.len());
    let mut starts: Vec<(usize, usize)> = Vec::with_capacity(text.len() + 1);
    let mut previous: Option<char> = None;
    for (start, character) in text.char_indices() {
        starts.push((start, written.len()));
        if is_symbol_font && is_symbol_character(character) {
            written.push(number_character(character));
        } else if text[start..].starts_with(SOFT_HYPHEN) {
            if shows(start) {
                written.push('-');
            }
        } else if !previous.is_some_and(|previous| is_layout_mark(character, previous)) {
            written.push(character);
        } else {
            // More than one mark can stand behind a character.
            continue;
        }
        previous = Some(character);
    }
    starts.push((text.len(), written.len()));
    (written, starts)
}

#[cfg(all(test, not(target_arch = "wasm32")))]
#[path = "word_text_layer_tests.rs"]
mod tests;
