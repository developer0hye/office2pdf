//! The size and place of the superscripts and subscripts of Word.
//!
//! Word draws them with the regular glyphs of the run's font, made smaller, and never
//! with the superior figures that a font such as Calibri or Aptos has of its own
//! (issue #2398). The size and the distance from the baseline are those that the
//! `OS/2` table of the face states, as long as the script does not make its line
//! higher (issue #2141). Everything is in whole half points.
//!
//! Measured with Word 16.118 for Mac in 172 faces at 9, 11, 12, 24 and 36pt: every size
//! is exact, and all but 5 of the 1,720 distances are at most half a point off. The same
//! holds for the 310 scripts compared in PDFs that Word for Windows made of 33 public
//! documents.

use super::*;
use crate::render::pdf::FaceScriptMetrics;

/// What Word takes for a face whose `OS/2` table has no usable values.
const UNSTATED_SCRIPT_SIZE_EM: f64 = 0.6;
const UNSTATED_SUPERSCRIPT_RISE_EM: f64 = 0.4;
const UNSTATED_SUBSCRIPT_DROP_EM: f64 = 0.2;

/// The limits of the values that Word uses. A superscript also has to rise by a quarter
/// of the font size.
///
/// The size of 0.204em and the rise of 0.859em that some faces state are not used, those
/// of 0.4em and 0.5em are. The limits lie somewhere between.
const SMALLEST_STATED_SIZE_EM: f64 = 0.25;
const LARGEST_STATED_RISE_EM: f64 = 0.75;

/// A superscript or subscript, in em of its run.
#[derive(Debug, Clone, Copy, PartialEq)]
pub(super) struct ScriptPlace {
    pub(super) size_em: f64,
    /// The height above the baseline, below zero for a subscript.
    pub(super) rise_em: f64,
}

impl ScriptPlace {
    /// `face` is `None` where the face is not known. `is_east_asian` says whether Word
    /// gives the line the height of an East Asian face.
    fn of(
        align: VerticalTextAlign,
        size_pt: f64,
        face: Option<&FaceScriptMetrics>,
        is_east_asian: bool,
    ) -> Self {
        // Word rounds a half up, and no value here is below zero.
        let size: f64 = size_pt * 2.0;
        let stated = face.filter(|face| {
            let (script_size, rise) = face.superscript;
            script_size >= SMALLEST_STATED_SIZE_EM
                && rise <= LARGEST_STATED_RISE_EM
                && (rise * size).round() >= (size / 4.0).floor()
        });
        let (script_size, distance) = match (align, stated) {
            (VerticalTextAlign::Superscript, Some(face)) => face.superscript,
            (VerticalTextAlign::Subscript, Some(face)) => face.subscript,
            (VerticalTextAlign::Superscript, None) => {
                (UNSTATED_SCRIPT_SIZE_EM, UNSTATED_SUPERSCRIPT_RISE_EM)
            }
            (VerticalTextAlign::Subscript, None) => {
                (UNSTATED_SCRIPT_SIZE_EM, UNSTATED_SUBSCRIPT_DROP_EM)
            }
        };
        let script: f64 = (script_size * size).round().max(1.0);
        // The script stays inside the line of the full-size text.
        let room: f64 = face.map_or(f64::INFINITY, |face| {
            let excess: f64 = if is_east_asian {
                EAST_ASIAN_ASCENT_EXCESS * (face.ascender + face.descender)
            } else {
                0.0
            };
            match align {
                VerticalTextAlign::Superscript => {
                    // An East Asian line has no line gap.
                    let gap: f64 = if is_east_asian { 0.0 } else { face.line_gap };
                    (face.ascender + gap + excess) * size - face.ascender * script
                }
                VerticalTextAlign::Subscript => (face.descender + excess) * (size - script),
            }
        });
        let distance: f64 = (distance * size).min(room).round().max(0.0);
        Self {
            size_em: script / size,
            rise_em: match align {
                VerticalTextAlign::Superscript => distance / size,
                VerticalTextAlign::Subscript => -distance / size,
            },
        }
    }
}

/// The script of a run, with what its decorations need.
#[derive(Debug, Clone, Copy)]
pub(super) struct RunScript {
    align: VerticalTextAlign,
    size_pt: f64,
    place: ScriptPlace,
    face: Option<FaceScriptMetrics>,
}

impl RunScript {
    /// `None` for a run that stands on the line.
    pub(super) fn of(run: &Run) -> Option<Self> {
        let align: VerticalTextAlign = run.style.vertical_align?;
        let size_pt: f64 = run_size_pt(run);
        let face: Option<FaceScriptMetrics> = run_face_metrics(run);
        let is_east_asian: bool = line_takes_east_asian_metrics(std::slice::from_ref(run));
        Some(Self {
            align,
            size_pt,
            place: ScriptPlace::of(align, size_pt, face.as_ref(), is_east_asian),
            face,
        })
    }

    /// The start of the element that sets the script. Typst's own `typographic` way
    /// would take the superior figures of the font.
    pub(super) fn opening(&self) -> String {
        format!(
            "#{}(typographic: false, baseline: {}em, size: {}em)[",
            match self.align {
                VerticalTextAlign::Superscript => "super",
                VerticalTextAlign::Subscript => "sub",
            },
            format_f64(-self.place.rise_em),
            format_f64(self.place.size_em)
        )
    }

    /// The size in which the script is drawn.
    pub(super) fn size_pt(&self) -> f64 {
        self.size_pt * self.place.size_em
    }

    /// As [`Self::opening`], for letters of another size at the same height. The text goes
    /// into an element of its own, for its letter spacing.
    pub(super) fn opening_for_size(&self, size_pt: f64, letter_spacing: Option<f64>) -> String {
        let script = Self {
            place: ScriptPlace {
                size_em: size_pt / self.size_pt,
                ..self.place
            },
            ..*self
        };
        format!(
            "{}#text(tracking: {}pt)[",
            script.opening(),
            format_f64(letter_spacing.unwrap_or(0.0) / script.place.size_em)
        )
    }

    /// `style` for the text inside the element. Typst makes the letter spacing smaller
    /// together with the glyphs, and Word does not.
    pub(super) fn inner_style(&self, style: &TextStyle) -> TextStyle {
        TextStyle {
            letter_spacing: style
                .letter_spacing
                .map(|spacing_pt| spacing_pt / self.place.size_em),
            ..style.clone()
        }
    }

    /// The edges of a highlight as high as that of the text on the line, whose edges are
    /// `line_edges_em` or those of Typst. A script moves its highlight.
    pub(super) fn highlight_edges_pt(
        &self,
        line_edges_em: Option<(f64, f64)>,
    ) -> Option<(f64, f64)> {
        let (top_em, bottom_em) = line_edges_em.or(self.face.map(|face| face.highlight))?;
        Some((
            (top_em - self.place.rise_em) * self.size_pt,
            (bottom_em + self.place.rise_em) * self.size_pt,
        ))
    }

    /// The depth and the thickness of the underline that the text beside a superscript
    /// has, from the baseline of the superscript.
    pub(super) fn line_underline_pt(&self) -> Option<(f64, f64)> {
        let (depth_em, thickness_em) = self.face?.underline;
        Some((
            (depth_em + self.place.rise_em) * self.size_pt,
            thickness_em * self.size_pt,
        ))
    }
}

/// The size of `run`, or the one that a run has without any.
pub(super) fn run_size_pt(run: &Run) -> f64 {
    run.style
        .font_size
        .filter(|size_pt| *size_pt > 0.0)
        .unwrap_or(crate::defaults::TYPST_DEFAULT_FONT_SIZE_PT)
}

/// The metrics of the face that draws `run`, if it is known.
pub(super) fn run_face_metrics(run: &Run) -> Option<FaceScriptMetrics> {
    let family: String = font_subst::painted_family_for_text(
        run.style
            .font_family
            .as_deref()
            .unwrap_or(crate::defaults::TYPST_DEFAULT_FONT_FAMILY),
        run.style.east_asian_font_family.as_deref(),
        &run.text,
    );
    crate::render::pdf::face_script_metrics(
        &family,
        run_font_weight(&run.style),
        run.style.italic == Some(true),
    )
}

/// The size in which the glyphs of `run` are drawn, if the run states one.
pub(crate) fn drawn_font_size_pt(run: &Run) -> Option<f64> {
    let size_pt: f64 = run.style.font_size?;
    Some(RunScript::of(run).map_or(size_pt, |script| size_pt * script.place.size_em))
}

#[cfg(test)]
#[path = "typst_gen_word_script_rule_tests.rs"]
mod rule_tests;
