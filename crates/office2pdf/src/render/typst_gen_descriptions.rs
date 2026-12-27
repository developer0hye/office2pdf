//! What a tagged PDF says about its pictures, drawings and equations (issue #3017).
//!
//! A reader of a tagged PDF hears the description that the author gave a drawing. PDF/UA
//! and the accessible PDF/A levels do not allow a picture or an equation without one, so
//! there a picture that has none gets a neutral text and is reported to the caller.
//!
//! Typst asks for a description of `image` and `math.equation` only. Lines and shapes are
//! artifacts to it, which a reader passes over, and so is all that stands in the header,
//! the footer or the background of a page; it does not repeat on every page what is there.
//!
//! The markup of an output without tags stays as it was.

use std::hash::{DefaultHasher, Hash, Hasher};

use super::*;
use crate::ir::DrawingDescription;

/// The function that describes a drawing made of several parts.
const DESCRIBED_FUNCTION: &str = "described";
/// What stands for a picture that has neither a description nor a name.
const PICTURE_PLACEHOLDER: &str = "Picture";
/// What stands for an equation without text, such as an empty fraction.
const EQUATION_PLACEHOLDER: &str = "Equation";
const SPARKLINE_DESCRIPTION: &str = "Sparkline";

/// A picture without a description, for which a neutral text was written.
#[derive(Debug, Clone, PartialEq, Eq)]
pub(crate) struct UndescribedPicture {
    /// Its name in the document.
    pub(crate) name: Option<String>,
    /// The pages or sheets that show it, as `page 2`. Empty in a text document, whose
    /// pages are not known before it is laid out.
    pub(crate) places: Vec<String>,
    /// Tells a picture on many pages, such as a logo of a slide master, from another
    /// picture of the same name.
    identity: u64,
}

/// What the generator knows about the descriptions of the output it writes.
#[derive(Default)]
pub(super) struct Descriptions {
    is_tagged: bool,
    is_required: bool,
    /// The markup being written is an artifact or a part of a described drawing, in which
    /// nothing has a description of its own.
    is_covered: bool,
    /// The page or sheet being written.
    place: Option<String>,
    undescribed_pictures: Vec<UndescribedPicture>,
    calls_described: bool,
}

impl Descriptions {
    pub(super) fn new(options: &ConvertOptions) -> Self {
        Self {
            is_tagged: options.writes_tags(),
            is_required: options.requires_descriptions(),
            ..Self::default()
        }
    }

    pub(super) fn set_place(&mut self, place: Option<String>) {
        self.place = place;
    }

    pub(super) fn into_undescribed_pictures(self) -> Vec<UndescribedPicture> {
        self.undescribed_pictures
    }

    fn are_written(&self) -> bool {
        self.is_tagged && !self.is_covered
    }

    /// The text for a picture, or `None` where it needs none.
    fn of_picture(&mut self, image: &ImageData) -> Option<String> {
        let description: &DrawingDescription = &image.description;
        if !self.are_written() {
            return None;
        }
        if let Some(text) = given(&description.alt_text) {
            return Some(text.to_string());
        }
        if !self.is_required {
            return None;
        }
        let name: Option<&str> = given(&description.name);
        let mut hasher = DefaultHasher::new();
        image.data.hash(&mut hasher);
        let identity: u64 = hasher.finish();
        let index: usize = self
            .undescribed_pictures
            .iter()
            .position(|known| known.identity == identity && known.name.as_deref() == name)
            .unwrap_or_else(|| {
                self.undescribed_pictures.push(UndescribedPicture {
                    name: name.map(str::to_string),
                    places: Vec::new(),
                    identity,
                });
                self.undescribed_pictures.len() - 1
            });
        let places: &mut Vec<String> = &mut self.undescribed_pictures[index].places;
        if let Some(place) = &self.place
            && !places.contains(place)
        {
            places.push(place.clone());
        }
        Some(name.unwrap_or(PICTURE_PLACEHOLDER).to_string())
    }
}

/// A text that says something. Typst counts an empty one as missing.
fn given(text: &Option<String>) -> Option<&str> {
    text.as_deref()
        .map(str::trim)
        .filter(|text| !text.is_empty())
}

/// `text` as a Typst string.
///
/// The characters outside ASCII are written by number: the generator searches its markup
/// for right-to-left letters to decide how the page is set, and a description is not on
/// the page.
fn string_literal(text: &str) -> String {
    let mut literal = String::with_capacity(text.len() + 2);
    literal.push('"');
    for character in text.chars() {
        match character {
            '"' | '\\' => {
                literal.push('\\');
                literal.push(character);
            }
            ' '..='~' => literal.push(character),
            _ => {
                let _ = write!(literal, "\\u{{{:x}}}", u32::from(character));
            }
        }
    }
    literal.push('"');
    literal
}

/// Write the function that gives a drawing of several parts one description. A figure
/// does, without the layout that Typst gives one.
pub(super) fn write_described_function(out: &mut String, ctx: &GenCtx) {
    if ctx.descriptions.calls_described {
        let _ = writeln!(
            out,
            "#let {DESCRIBED_FUNCTION}(alt, body) = context {{\n  \
             let alignment = align.alignment\n  \
             let breakable = block.breakable\n  \
             show figure: it => it.body\n  \
             figure(alt: alt, {{ set align(alignment); set block(breakable: breakable); body }})\n}}"
        );
    }
}

/// Write the asset `path` of `image` at the size the image states.
pub(super) fn write_image(out: &mut String, image: &ImageData, path: &str, ctx: &mut GenCtx) {
    let is_artifact: bool = image.description.is_decorative && ctx.descriptions.are_written();
    out.push_str(if is_artifact {
        "#pdf.artifact(image("
    } else {
        "#image("
    });
    let _ = write!(out, "\"{path}\"");
    if let Some(width) = image.width {
        let _ = write!(out, ", width: {}pt", format_f64(width));
    }
    if let Some(height) = image.height {
        let _ = write!(out, ", height: {}pt", format_f64(height));
    }
    // Typst keeps the aspect ratio of the asset by default. The frame of a picture can
    // have another one, after a group was stretched for example, and the picture fills it.
    if image.width.is_some() && image.height.is_some() {
        out.push_str(", fit: \"stretch\"");
    }
    if is_artifact {
        out.push(')');
    } else if let Some(text) = ctx.descriptions.of_picture(image) {
        let _ = write!(out, ", alt: {}", string_literal(&text));
    }
    out.push(')');
}

/// The argument that describes a sparkline, which has no place for a description in the
/// workbook. Its values stand in the cells it is drawn from.
pub(super) fn sparkline_argument(ctx: &GenCtx) -> String {
    if ctx.descriptions.is_required && !ctx.descriptions.is_covered {
        format!(", alt: {}", string_literal(SPARKLINE_DESCRIPTION))
    } else {
        String::new()
    }
}

/// `markup`, an equation between dollar signs, with its text as the description.
pub(super) fn described_equation(markup: String, equation: &MathEquation, ctx: &GenCtx) -> String {
    if !ctx.descriptions.are_written() {
        return markup;
    }
    let text: &str = match equation.text.trim() {
        "" => EQUATION_PLACEHOLDER,
        text => text,
    };
    // As an argument of `math.equation`, the description would need the equation as a
    // value, which has another layout in a line than the equation between dollar signs.
    format!(
        "[#set math.equation(alt: {});{markup}]",
        string_literal(text)
    )
}

/// Write a drawing that is made of several parts, such as a chart, with its description.
/// Without one the text in the drawing is read as it is.
pub(super) fn write_described<R>(
    out: &mut String,
    description: &DrawingDescription,
    ctx: &mut GenCtx,
    write_drawing: impl FnOnce(&mut String, &mut GenCtx) -> R,
) -> R {
    if !ctx.descriptions.are_written() {
        return write_drawing(out, ctx);
    }
    if description.is_decorative {
        out.push_str("#pdf.artifact[");
    } else if let Some(text) = given(&description.alt_text) {
        let _ = write!(out, "#{DESCRIBED_FUNCTION}({})[", string_literal(text));
        ctx.descriptions.calls_described = true;
    } else {
        return write_drawing(out, ctx);
    }
    let result: R = write_covered(out, ctx, write_drawing);
    out.push(']');
    result
}

/// Write markup in which nothing gets a description of its own: a part of a page that is an
/// artifact, such as the header, or a drawing that is described as a whole.
pub(super) fn write_covered<R>(
    out: &mut String,
    ctx: &mut GenCtx,
    write_markup: impl FnOnce(&mut String, &mut GenCtx) -> R,
) -> R {
    let enclosing: bool = std::mem::replace(&mut ctx.descriptions.is_covered, true);
    let result: R = write_markup(out, ctx);
    ctx.descriptions.is_covered = enclosing;
    result
}
