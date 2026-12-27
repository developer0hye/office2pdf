//! The rule against scripts that Word 16.118 for Mac drew. The faces are given by their
//! numbers, so that no font has to be installed.

use super::*;

const fn face(
    superscript: (f64, f64),
    subscript: (f64, f64),
    line: (f64, f64, f64),
) -> FaceScriptMetrics {
    FaceScriptMetrics {
        superscript,
        subscript,
        ascender: line.0,
        line_gap: line.1,
        descender: line.2,
        highlight: (0.0, 0.0),
        underline: (0.0, 0.0),
        strikethrough: (0.0, 0.0),
    }
}

const ARIAL: FaceScriptMetrics = face((0.6499, 0.4771), (0.6499, 0.1382), (0.9053, 0.0327, 0.2119));
const TIMES_NEW_ROMAN: FaceScriptMetrics =
    face((0.6499, 0.4531), (0.6499, 0.1431), (0.8911, 0.0425, 0.2163));
const CALIBRI: FaceScriptMetrics = face((0.6499, 0.4766), (0.6499, 0.1396), (0.9521, 0.0, 0.2686));
const CAMBRIA: FaceScriptMetrics = face((0.6499, 0.2456), (0.6499, 0.0762), (0.9502, 0.0, 0.2222));
const APTOS: FaceScriptMetrics = face((0.6001, 0.3501), (0.6001, 0.0752), (0.9390, 0.0, 0.2817));
const PALATINO: FaceScriptMetrics = face((0.6006, 0.2734), (0.6006, 0.0), (1.0498, 0.0, 0.2993));
const MALGUN_GOTHIC: FaceScriptMetrics =
    face((0.6499, 0.3418), (0.6499, 0.1392), (1.0884, 0.0, 0.2417));
const MS_MINCHO: FaceScriptMetrics = face((0.5, 0.8594), (0.5, 0.3594), (0.8594, 0.0, 0.1406));
const GAUTAMI: FaceScriptMetrics =
    face((0.1001, 0.6055), (0.1001, 0.1172), (0.9238, 0.1699, 0.8125));
const ARIAL_BLACK: FaceScriptMetrics =
    face((0.6499, 0.2144), (0.6499, 0.0635), (1.1006, 0.0, 0.3096));

/// The size of the scripts of `size_pt` text, the rise of the superscript and the drop of
/// the subscript, all in points.
fn scripts_pt(
    face: Option<&FaceScriptMetrics>,
    is_east_asian: bool,
    size_pt: f64,
) -> (f64, f64, f64) {
    let place = |align| ScriptPlace::of(align, size_pt, face, is_east_asian);
    let superscript: ScriptPlace = place(VerticalTextAlign::Superscript);
    let subscript: ScriptPlace = place(VerticalTextAlign::Subscript);
    assert_eq!(superscript.size_em, subscript.size_em);
    let half_points = |em: f64| (em * size_pt * 2.0 * 1e6).round() / 2e6;
    (
        half_points(superscript.size_em),
        half_points(superscript.rise_em),
        half_points(-subscript.rise_em),
    )
}

/// A face, whether it is an East Asian one, the size of the text, and the size, rise and
/// drop of its scripts in Word.
type Case = (
    &'static str,
    &'static FaceScriptMetrics,
    bool,
    f64,
    (f64, f64, f64),
);

#[test]
fn a_script_has_the_size_and_place_that_its_face_states() {
    let cases: [Case; 12] = [
        (
            "Times New Roman",
            &TIMES_NEW_ROMAN,
            false,
            12.0,
            (8.0, 4.0, 1.0),
        ),
        (
            "Times New Roman",
            &TIMES_NEW_ROMAN,
            false,
            36.0,
            (23.5, 12.5, 2.5),
        ),
        ("Arial", &ARIAL, false, 12.0, (8.0, 4.0, 1.0)),
        ("Calibri", &CALIBRI, false, 11.0, (7.0, 4.0, 1.0)),
        ("Calibri", &CALIBRI, false, 36.0, (23.5, 12.0, 3.5)),
        ("Cambria", &CAMBRIA, false, 11.0, (7.0, 2.5, 1.0)),
        ("Aptos", &APTOS, false, 11.0, (6.5, 4.0, 1.0)),
        ("Aptos", &APTOS, false, 12.0, (7.0, 4.0, 1.0)),
        ("Aptos", &APTOS, false, 36.0, (21.5, 12.5, 2.5)),
        ("Palatino Linotype", &PALATINO, false, 12.0, (7.0, 3.5, 0.0)),
        ("Malgun Gothic", &MALGUN_GOTHIC, true, 11.0, (7.0, 4.0, 1.5)),
        (
            "Malgun Gothic",
            &MALGUN_GOTHIC,
            true,
            36.0,
            (23.5, 12.5, 5.0),
        ),
    ];
    for (name, face, is_east_asian, size_pt, word) in cases {
        assert_eq!(
            scripts_pt(Some(face), is_east_asian, size_pt),
            word,
            "{name} {size_pt}pt"
        );
    }
}

#[test]
fn a_face_without_usable_values_gets_those_of_word() {
    // The rise of MS Mincho is too large, the size of Gautami too small.
    assert_eq!(scripts_pt(Some(&MS_MINCHO), true, 12.0), (7.0, 5.0, 1.5));
    assert_eq!(scripts_pt(Some(&GAUTAMI), false, 12.0), (7.0, 5.0, 2.5));
    // The rise of Arial Black is a quarter of the size at 11pt, but not at 12pt.
    assert_eq!(scripts_pt(Some(&ARIAL_BLACK), false, 11.0), (7.0, 2.5, 0.5));
    assert_eq!(scripts_pt(Some(&ARIAL_BLACK), false, 12.0), (7.0, 5.0, 1.5));
    assert_eq!(scripts_pt(None, false, 10.0), (6.0, 4.0, 2.0));
}

#[test]
fn a_script_of_the_smallest_text_keeps_a_size() {
    assert_eq!(scripts_pt(None, false, 0.5).0, 0.5);
}
