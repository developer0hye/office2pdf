//! The room of an inline picture on its line is its extent, into which the picture is
//! scaled evenly and in which it is turned and mirrored (issues #3038, #3039). Every place
//! was read from an export of Word 16.118 for Mac.
use std::io::{Cursor, Read, Write};

use super::hidden_drawing_tests::build_package;
use super::*;
use crate::render::pdf::{PlacedImageBox, compiled_image_boxes, compiled_text_runs_with_images};

const FIXTURE: &[u8] =
    include_bytes!("../../../../tests/fixtures/docx/issue-3038-inline-pictures.docx");

const EMU_PER_PT: f64 = 12_700.0;

/// Word's export rounds a place to 0.24pt.
const TOLERANCE_PT: f64 = 0.5;

/// The left end of the text on the page.
pub(super) const LEFT_PT: f64 = 72.0;

/// How far Arial 10 reaches below its baseline.
pub(super) const TEXT_DESCENT_PT: f64 = 2.1;

type Corners = [(f64, f64); 4];

pub(super) fn emu(points: f64) -> i64 {
    (points * EMU_PER_PT).round() as i64
}

/// A picture whose `pic:spPr` holds `transform` and whose `pic:blipFill` holds `crop`.
fn picture(transform: &str, crop: &str) -> String {
    format!(
        r#"<pic:pic><pic:nvPicPr><pic:cNvPr id="1" name="Picture"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rIdImage1"/>{crop}<a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr>{transform}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic>"#
    )
}

pub(super) fn transform((width, height): (f64, f64), attributes: &str) -> String {
    format!(
        r#"<a:xfrm {attributes}><a:off x="0" y="0"/><a:ext cx="{}" cy="{}"/></a:xfrm>"#,
        emu(width),
        emu(height)
    )
}

/// `effect` holds the left, top, right and bottom of the `wp:effectExtent`.
fn inline((width, height): (f64, f64), effect: Option<[f64; 4]>, picture: &str) -> String {
    let effect: String = effect.map_or(String::new(), |[left, top, right, bottom]| {
        format!(
            r#"<wp:effectExtent l="{}" t="{}" r="{}" b="{}"/>"#,
            emu(left),
            emu(top),
            emu(right),
            emu(bottom)
        )
    });
    format!(
        r#"<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="{}" cy="{}"/>{effect}<wp:docPr id="2" name="Drawing"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">{picture}</a:graphicData></a:graphic></wp:inline></w:drawing></w:r>"#,
        emu(width),
        emu(height)
    )
}

pub(super) fn text(text: &str) -> String {
    format!("<w:r><w:t>{text}</w:t></w:r>")
}

/// A document of this body whose text is Arial 10 unless it states another font.
/// `paragraph_defaults` is the `w:pPrDefault` of its styles, if they have one, and
/// `compatibility_mode` the mode that its settings state.
fn package(body: &str, paragraph_defaults: &str, compatibility_mode: Option<u32>) -> Vec<u8> {
    const RELATIONSHIPS: &str = "word/_rels/document.xml.rels";
    let styles: String = format!(
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:eastAsia="Arial" w:cs="Arial"/><w:sz w:val="20"/></w:rPr></w:rPrDefault>{paragraph_defaults}</w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style></w:styles>"#
    );
    let settings: String = compatibility_mode.map_or(String::new(), |mode| {
        format!(
            r#"<w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="{mode}"/></w:compat>"#
        )
    });
    let settings: String = format!(
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">{settings}</w:settings>"#
    );
    let mut without_styles = zip::ZipArchive::new(Cursor::new(build_package(body, None))).unwrap();
    let mut package = zip::ZipWriter::new(Cursor::new(Vec::new()));
    let mut add = |name: &str, content: &[u8]| {
        package
            .start_file(name, zip::write::SimpleFileOptions::default())
            .unwrap();
        package.write_all(content).unwrap();
    };
    for index in 0..without_styles.len() {
        let mut part = without_styles.by_index(index).unwrap();
        let name: String = part.name().unwrap().into_owned();
        let mut content: Vec<u8> = Vec::new();
        part.read_to_end(&mut content).unwrap();
        if name == RELATIONSHIPS {
            content = String::from_utf8(content)
                .unwrap()
                .replace("</Relationships>", r#"<Relationship Id="rIdStyles" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>"#)
                .into_bytes();
        }
        add(&name, &content);
    }
    add("word/styles.xml", styles.as_bytes());
    add("word/settings.xml", settings.as_bytes());
    package.finish().unwrap().into_inner()
}

/// A paragraph with no gap above and below it unless `spacing` states one.
pub(super) fn paragraph(spacing: &str, content: &str) -> String {
    format!(r#"<w:p><w:pPr><w:spacing w:before="0" w:after="0" {spacing}/></w:pPr>{content}</w:p>"#)
}

pub(super) struct Page {
    pub(super) pictures: Vec<PlacedImageBox>,
    /// The text of each run without its spaces, its left end and its baseline.
    pub(super) texts: Vec<(String, f64, f64)>,
}

impl Page {
    pub(super) fn of(body: &str) -> Self {
        Self::in_mode(body, Some(15))
    }

    pub(super) fn in_mode(body: &str, compatibility_mode: Option<u32>) -> Self {
        Self::of_package(&package(body, "<w:pPrDefault/>", compatibility_mode))
    }

    pub(super) fn of_package(package: &[u8]) -> Self {
        let (document, _) = DocxParser
            .parse(package, &ConvertOptions::default())
            .unwrap();
        let output = crate::render::typst_gen::generate_typst(&document).unwrap();
        let texts = compiled_text_runs_with_images(&output.source, &output.images, 0)
            .unwrap()
            .into_iter()
            .map(|run| (run.text.replace(' ', ""), run.left_pt, run.baseline_pt))
            .collect();
        Self {
            pictures: compiled_image_boxes(&output.source, &output.images, 0).unwrap(),
            texts,
        }
    }

    pub(super) fn text(&self, wanted: &str) -> (f64, f64) {
        self.texts
            .iter()
            .find(|(text, _, _)| text == wanted)
            .map(|(_, left, baseline)| (*left, *baseline))
            .unwrap_or_else(|| panic!("no {wanted:?} in {:?}", self.texts))
    }
}

pub(super) fn is_near(value: f64, expected: f64) -> bool {
    (value - expected).abs() <= TOLERANCE_PT
}

struct Case {
    name: &'static str,
    extent: (f64, f64),
    effect: Option<[f64; 4]>,
    transform: String,
    crop: &'static str,
    /// The width and the height that the drawing takes on its line in Word.
    room: (f64, f64),
    /// The corners of the picture in Word from its top left clockwise, to the right of the
    /// drawing's left end and below the baseline. None where Word draws nothing.
    corners: Option<Corners>,
}

impl Case {
    fn new(
        name: &'static str,
        extent: (f64, f64),
        transform: String,
        room: (f64, f64),
        corners: Corners,
    ) -> Self {
        Self {
            name,
            extent,
            effect: None,
            transform,
            crop: "",
            room,
            corners: Some(corners),
        }
    }

    fn effect(mut self, effect: [f64; 4]) -> Self {
        self.effect = Some(effect);
        self
    }

    fn drawing(&self) -> String {
        inline(
            self.extent,
            self.effect,
            &picture(&self.transform, self.crop),
        )
    }
}

/// The corners of an upright picture from its top left and bottom right.
fn upright((left, top): (f64, f64), (right, bottom): (f64, f64)) -> Corners {
    [(left, top), (right, top), (right, bottom), (left, bottom)]
}

#[rustfmt::skip]
fn cases() -> Vec<Case> {
    let rot = |degrees: f64| format!(r#"rot="{}""#, (degrees * 60_000.0) as i64);
    let turned = |size: (f64, f64), degrees: f64| transform(size, &rot(degrees));
    let wide = (80.0, 40.0);
    let square = (60.0, 60.0);
    vec![
        Case::new("an extent of another shape", (100.0, 60.0), transform((200.0, 60.0), ""), (100.0, 60.0), upright((0.0, -59.9), (100.0, -29.9))),
        Case::new("a tall picture", square, transform((40.0, 80.0), ""), square, upright((0.0, -59.9), (30.0, 0.1))),
        Case::new("a larger extent", (90.0, 90.0), transform((60.0, 30.0), ""), (90.0, 90.0), upright((0.0, -90.0), (90.0, -45.0))),
        Case::new("a mirrored picture", square, transform(wide, r#"flipH="1""#), square, [(60.0, -59.9), (0.0, -59.9), (0.0, -29.9), (60.0, -29.9)]),
        Case::new("a picture upside down", square, transform(wide, r#"flipV="1""#), square, [(0.0, -29.8), (60.0, -29.8), (60.0, -59.8), (0.0, -59.8)]),
        Case::new("no transform in a low extent", wide, String::new(), wide, upright((0.0, -39.9), (72.0, 32.1))),
        Case::new("no transform in a large extent", (100.0, 100.0), String::new(), (100.0, 100.0), upright((0.0, -99.8), (72.0, -27.8))),
        Case { corners: None, ..Case::new("a transform without a size", (60.0, 50.0), r#"<a:xfrm><a:off x="0" y="0"/></a:xfrm>"#.to_string(), (60.0, 50.0), [(0.0, 0.0); 4]) },
        Case { corners: None, ..Case::new("a transform without a height", (60.0, 50.0), transform((60.0, 0.0), ""), (60.0, 50.0), [(0.0, 0.0); 4]) },
        Case::new("a quarter turn", wide, turned(wide, 90.0), (40.0, 80.0), [(40.0, -79.9), (40.0, 0.1), (0.0, 0.1), (0.0, -79.9)]),
        Case::new("a quarter turn with an effect extent", wide, turned(wide, 90.0), (40.0, 120.0), [(40.0, -99.9), (40.0, -19.9), (0.0, -19.9), (0.0, -99.9)]).effect([0.0, 20.0, 0.0, 20.0]),
        Case::new("a turn to the left", (40.0, 80.0), turned((40.0, 80.0), -90.0), (120.0, 40.0), [(20.0, 0.0), (20.0, -40.0), (100.0, -40.0), (100.0, 0.0)]).effect([20.0, 0.0, 20.0, 0.0]),
        Case::new("a turn by 30 degrees", wide, turned(wide, 30.0), wide, [(15.3, -57.1), (84.6, -17.1), (64.6, 17.6), (-4.7, -22.4)]),
        Case::new("a turn by 30 degrees with an effect extent", wide, turned(wide, 30.0), (90.0, 76.0), [(20.3, -75.1), (89.6, -35.1), (69.6, -0.5), (0.3, -40.5)]).effect([5.0, 18.0, 5.0, 18.0]),
        Case::new("a turn by 30 degrees with an uneven effect extent", wide, turned(wide, 30.0), (120.0, 65.0), [(25.3, -62.3), (94.6, -22.3), (74.6, 12.3), (5.3, -27.7)]).effect([10.0, 20.0, 30.0, 5.0]),
        Case::new("a turn by 44 degrees", wide, turned(wide, 44.0), wide, [(25.1, -62.1), (82.6, -6.5), (54.9, 22.3), (-2.7, -33.3)]),
        Case::new("a turn by 45 degrees", wide, turned(wide, 45.0), (40.0, 80.0), [(5.8, -82.3), (62.4, -25.8), (34.1, 2.5), (-22.5, -54.0)]),
        Case::new("a turn by 134 degrees", wide, turned(wide, 134.0), (40.0, 80.0), [(62.1, -54.8), (6.6, 2.8), (-22.2, -25.0), (33.4, -82.6)]),
        Case::new("a turn by 135 degrees", wide, turned(wide, 135.0), wide, [(82.4, -34.0), (25.8, 22.5), (-2.5, -5.7), (54.1, -62.3)]),
        Case::new("a half turn", wide, turned(wide, 180.0), wide, [(80.0, 0.2), (0.0, 0.2), (0.0, -39.8), (80.0, -39.8)]),
        Case::new("a turn by 225 degrees", wide, turned(wide, 225.0), (40.0, 80.0), [(34.1, 2.6), (-22.5, -54.0), (5.8, -82.3), (62.4, -25.7)]),
        Case::new("a turn by 315 degrees", wide, turned(wide, 315.0), wide, [(-2.5, -5.8), (54.1, -62.4), (82.4, -34.1), (25.8, 22.5)]),
        Case::new("a mirrored picture turned by 30 degrees", wide, transform(wide, &format!(r#"{} flipH="1""#, rot(30.0))), (90.0, 76.0), [(89.6, -35.1), (20.3, -75.1), (0.3, -40.5), (69.6, -0.5)]).effect([5.0, 18.0, 5.0, 18.0]),
        Case::new("a turn by 30 degrees of a scaled picture", square, turned(wide, 30.0), square, [(11.5, -72.9), (63.5, -42.9), (48.5, -16.9), (-3.5, -46.9)]),
        Case::new("a quarter turn of a scaled picture", (60.0, 40.0), turned(wide, 90.0), (40.0, 60.0), [(35.0, -64.9), (35.0, -4.9), (5.0, -4.9), (5.0, -64.9)]),
        Case::new("a quarter turn of a scaled picture with an effect extent", square, turned(wide, 90.0), (72.0, 78.0), [(48.0, -86.9), (48.0, -26.9), (18.0, -26.9), (18.0, -86.9)]).effect([3.0, 6.0, 9.0, 12.0]),
    ]
}

/// What differs from Word for a drawing whose left end is at `left` and whose line has its
/// baseline at `baseline`.
fn difference(
    case: &Case,
    pictures: &[PlacedImageBox],
    (left, baseline): (f64, f64),
) -> Option<String> {
    let Some(corners) = &case.corners else {
        return (!pictures.is_empty()).then(|| format!("{}: a picture is drawn", case.name));
    };
    let [picture] = pictures else {
        return Some(format!("{}: {} pictures", case.name, pictures.len()));
    };
    let found: Corners = picture.corners.map(|(x, y)| (x - left, y - baseline));
    let fits: bool = found
        .iter()
        .zip(corners)
        .all(|(found, word)| is_near(found.0, word.0) && is_near(found.1, word.1));
    if !fits {
        return Some(format!(
            "{}: corners {found:.1?}, in Word {corners:?}",
            case.name
        ));
    }
    // Word cuts a picture at the top and the bottom of its line and not at its sides.
    let lowest: f64 = corners
        .iter()
        .map(|corner| corner.1)
        .fold(f64::MIN, f64::max);
    let highest: f64 = corners
        .iter()
        .map(|corner| corner.1)
        .fold(f64::MAX, f64::min);
    let leftmost: f64 = corners
        .iter()
        .map(|corner| corner.0)
        .fold(f64::MAX, f64::min);
    let rightmost: f64 = corners
        .iter()
        .map(|corner| corner.0)
        .fold(f64::MIN, f64::max);
    let (clip_left, clip_top, clip_right, clip_bottom) =
        picture
            .clip
            .map_or((f64::MIN, f64::MIN, f64::MAX, f64::MAX), |clip| {
                (
                    clip.0 - left,
                    clip.1 - baseline,
                    clip.2 - left,
                    clip.3 - baseline,
                )
            });
    let is_cut_at_the_top: bool = highest < -case.room.1 - 1.0;
    let is_cut_at_the_bottom: bool = lowest > 1.0;
    let cut_fits: bool = clip_left <= leftmost + TOLERANCE_PT
        && clip_right >= rightmost - TOLERANCE_PT
        && if is_cut_at_the_top {
            is_near(clip_top, -case.room.1)
        } else {
            clip_top <= highest + TOLERANCE_PT
        }
        && if is_cut_at_the_bottom {
            (-TOLERANCE_PT..=TEXT_DESCENT_PT + TOLERANCE_PT).contains(&clip_bottom)
        } else {
            clip_bottom >= lowest - TOLERANCE_PT
        };
    (!cut_fits).then(|| format!("{}: cut at {:?}", case.name, picture.clip))
}

#[test]
fn a_picture_on_a_line_of_text_takes_the_room_and_the_place_that_word_gives_it() {
    let mut differences: Vec<String> = Vec::new();
    for case in cases() {
        let page = Page::of(&format!(
            "{}{}",
            paragraph("", &text("Above")),
            paragraph("", &format!("{}{}", case.drawing(), text("Beside"))),
        ));
        let (_, above) = page.text("Above");
        let (left, baseline) = page.text("Beside");
        let room: (f64, f64) = (left - LEFT_PT, baseline - above - TEXT_DESCENT_PT);
        if !is_near(room.0, case.room.0) || !is_near(room.1, case.room.1) {
            differences.push(format!(
                "{}: room {room:.1?}, in Word {:?}",
                case.name, case.room
            ));
        }
        differences.extend(difference(&case, &page.pictures, (LEFT_PT, baseline)));
    }
    assert!(differences.is_empty(), "{differences:#?}");
}

#[test]
fn a_picture_alone_in_its_paragraph_takes_the_same_room() {
    /// From the line above to the baseline of the text below, less the picture's height.
    const TEXT_LINE_PT: f64 = TEXT_DESCENT_PT + 9.3;
    let mut differences: Vec<String> = Vec::new();
    for case in cases() {
        let page = Page::of(&format!(
            "{}{}{}",
            paragraph("", &text("Above")),
            paragraph("", &case.drawing()),
            paragraph("", &text("Below")),
        ));
        let (_, above) = page.text("Above");
        let (_, below) = page.text("Below");
        let height: f64 = below - above - TEXT_LINE_PT;
        if !is_near(height, case.room.1) {
            differences.push(format!(
                "{}: height {height:.1}, in Word {:?}",
                case.name, case.room
            ));
        }
        let bottom: f64 = above + TEXT_DESCENT_PT + case.room.1;
        differences.extend(difference(&case, &page.pictures, (LEFT_PT, bottom)));
    }
    assert!(differences.is_empty(), "{differences:#?}");
}

/// Two pictures alone on a line stand on its baseline, each in its own room.
///
/// TODO(pictures alone on a line): Word sets them without a gap and aligns them as the
/// paragraph states; here a space is between them, and they start at the left.
#[test]
fn pictures_alone_on_a_line_stand_side_by_side_in_their_rooms() {
    let all: Vec<Case> = cases();
    let case = |name: &str| all.iter().find(|case| case.name == name).unwrap();
    let turned: &Case = case("a quarter turn");
    let scaled: &Case = case("an extent of another shape");
    let page = Page::of(&format!(
        "{}{}{}",
        paragraph("", &text("Above")),
        paragraph("", &format!("{}{}", turned.drawing(), scaled.drawing())),
        paragraph("", &text("Below")),
    ));
    let baseline: f64 = page.text("Above").1 + TEXT_DESCENT_PT + 80.0;
    let below: f64 = page.text("Below").1;
    assert!(is_near(below, baseline + 9.3), "{below}");
    let [first, second] = page.pictures.as_slice() else {
        panic!("{} pictures", page.pictures.len());
    };
    assert_eq!(difference(turned, &[*first], (LEFT_PT, baseline)), None);
    let gap: f64 = second.corners[0].0 - LEFT_PT - turned.room.0;
    assert!((0.0..3.0).contains(&gap), "{gap}");
    let left: f64 = LEFT_PT + turned.room.0 + gap;
    assert_eq!(difference(scaled, &[*second], (left, baseline)), None);
}

/// Word 2007 gave a turned picture the extent of the upright one, and Word does so still for
/// a document of that mode and for one that states none.
#[test]
fn a_document_of_word_2007_keeps_the_extent_of_a_turned_picture() {
    let wide = (80.0, 40.0);
    let turned = |effect: Option<[f64; 4]>| -> String {
        inline(
            wide,
            effect,
            &picture(&transform(wide, r#"rot="5400000""#), ""),
        )
    };
    let upright_room = ((80.0, 40.0), (60.0, -60.0));
    let turned_room = ((40.0, 80.0), (40.0, -80.0));
    for (mode, (plain, top_left)) in [
        (None, upright_room),
        (Some(12), upright_room),
        (Some(11), turned_room),
        (Some(14), turned_room),
        (Some(15), turned_room),
    ] {
        for effect_pt in [0.0, 20.0] {
            let effect = (effect_pt > 0.0).then_some([0.0, effect_pt, 0.0, effect_pt]);
            let page = Page::in_mode(
                &format!(
                    "{}{}",
                    paragraph("", &text("Above")),
                    paragraph("", &format!("{}{}", turned(effect), text("Beside"))),
                ),
                mode,
            );
            let (left, baseline) = page.text("Beside");
            let height: f64 = baseline - page.text("Above").1 - TEXT_DESCENT_PT;
            assert!(is_near(left - LEFT_PT, plain.0), "{mode:?}: {left}");
            assert!(
                is_near(height, plain.1 + 2.0 * effect_pt),
                "{mode:?}: {height}"
            );
            let corner: (f64, f64) = page.pictures[0].corners[0];
            assert!(
                is_near(corner.0 - LEFT_PT, top_left.0)
                    && is_near(corner.1 - baseline, top_left.1 - effect_pt),
                "{mode:?}: {corner:?}"
            );
        }
    }
}

/// The cut-off part of a cropped picture is not drawn, and what is left of it fills the
/// scaled frame.
#[test]
fn a_crop_applies_inside_the_scaled_picture() {
    let page = Page::of(&paragraph(
        "",
        &format!(
            "{}{}",
            inline(
                (60.0, 60.0),
                None,
                &picture(&transform((80.0, 40.0), ""), r#"<a:srcRect l="50000"/>"#)
            ),
            text("Beside")
        ),
    ));
    let (left, baseline) = page.text("Beside");
    assert!(is_near(left, LEFT_PT + 60.0), "{left}");
    let [(x0, y0), _, (x1, y1), _] = page.pictures[0].corners;
    assert!(
        is_near(x0, LEFT_PT) && is_near(x1, LEFT_PT + 60.0),
        "{x0} {x1}"
    );
    assert!(
        is_near(y0, baseline - 60.0) && is_near(y1, baseline - 30.0),
        "{y0} {y1}"
    );
}

/// An exact line keeps its height and cuts off the picture that is taller. A multiple
/// counts for the text of the line and not for the picture. (Word: the baseline of the next
/// line is 13.2 and 23.1pt below.)
#[test]
fn a_line_with_a_stated_height_holds_a_turned_picture_as_an_upright_one() {
    let turned: String = inline(
        (80.0, 40.0),
        None,
        &picture(&transform((80.0, 40.0), r#"rot="5400000""#), ""),
    );
    for (spacing, line_above, next_line) in [
        (r#"w:line="400" w:lineRule="exact""#, 16.0, 13.2),
        (r#"w:line="480" w:lineRule="auto""#, 80.0, 23.1),
    ] {
        let page = Page::of(&format!(
            "{}{}{}",
            paragraph("", &text("Above")),
            paragraph(spacing, &format!("{turned}{}", text("Beside"))),
            paragraph("", &text("Below")),
        ));
        let (_, above) = page.text("Above");
        let (left, baseline) = page.text("Beside");
        let (_, below) = page.text("Below");
        assert!(is_near(left, LEFT_PT + 40.0), "{spacing}: {left}");
        let above_baseline: f64 = baseline - above - TEXT_DESCENT_PT;
        assert!(
            is_near(above_baseline, line_above),
            "{spacing}: {above_baseline}"
        );
        assert!(
            is_near(below - baseline, next_line),
            "{spacing}: {}",
            below - baseline
        );
        let [_, (_, bottom), _, (_, top)] = page.pictures[0].corners;
        assert!(
            is_near(top, baseline - 80.0) && is_near(bottom, baseline),
            "{spacing}"
        );
        let cut: f64 = page.pictures[0].clip.map_or(top, |clip| clip.1.max(top));
        assert!(
            is_near(cut, baseline - line_above),
            "{spacing}: cut at {cut}"
        );
    }
}

/// A line with only a picture is at least as high as the line of a font: since Word 2013
/// that of the picture's run, before that of the paragraph mark (issue #3032).
#[test]
fn the_font_of_a_picture_alone_depends_on_the_compatibility_mode() {
    const LARGE: &str = r#"<w:rPr><w:sz w:val="60"/></w:rPr>"#;
    // A line of 30pt Arial is that much higher than the picture.
    const LARGE_LINE_PT: f64 = 34.5 - 24.0;
    let height_pt = |run: &str, mark: &str, mode: Option<u32>| {
        let picture: String = inline(
            (60.0, 24.0),
            None,
            &picture(&transform((60.0, 24.0), ""), ""),
        )
        .replacen("<w:r>", &format!("<w:r>{run}"), 1);
        let body: String = format!(
            "{}<w:p><w:pPr>{mark}</w:pPr>{picture}</w:p>{}",
            paragraph("", &text("Above")),
            paragraph("", &text("Below"))
        );
        let page = Page::in_mode(&body, mode);
        page.text("Below").1 - page.text("Above").1
    };
    for (mode, counts_run, counts_mark) in [
        (Some(15), true, false),
        (Some(14), false, true),
        (None, false, true),
    ] {
        let plain_pt: f64 = height_pt("", "", mode);
        for (run, mark, counts) in [(LARGE, "", counts_run), ("", LARGE, counts_mark)] {
            let expected_pt: f64 = if counts { LARGE_LINE_PT } else { 0.0 };
            let actual_pt: f64 = height_pt(run, mark, mode) - plain_pt;
            assert!(
                (actual_pt - expected_pt).abs() < 0.3,
                "{mode:?} run {run} mark {mark}: {actual_pt}pt more, in Word {expected_pt}pt"
            );
        }
    }
}

/// Spaces and breaks of 28pt beside pictures, whose line has the 10pt mark of its paragraph
/// (Word 16.118.1 for Mac, issue #3032).
#[test]
fn spaces_and_breaks_beside_pictures_count_as_in_word() {
    const LARGE: &str = r#"<w:rPr><w:sz w:val="56"/></w:rPr>"#;
    let large = |content: &str| format!("<w:r>{LARGE}{content}</w:r>");
    let space: String = large(r#"<w:t xml:space="preserve"> </w:t>"#);
    let large_break: String = large("<w:br/>");
    let plain_break: &str = "<w:r><w:br/></w:r>";
    let of_height = |height_pt: f64| {
        let size: (f64, f64) = (60.0, height_pt);
        inline(size, None, &picture(&transform(size, ""), ""))
    };
    let (high, low) = (of_height(24.0), of_height(4.0));
    for (content, since_2013_pt, before_pt) in [
        (format!("{high}{space}{high}"), 24.0, 32.2),
        (format!("{high}{space}"), 24.0, 24.0),
        (format!("{space}{high}"), 24.0, 32.2),
        (format!("{low}{space}"), 11.5, 11.5),
        (format!("{high}{large_break}{high}"), 48.0, 56.2),
        (format!("{low}{large_break}{low}"), 23.0, 43.7),
        (format!("{large_break}{high}"), 56.2, 56.2),
        (
            format!("{high}{plain_break}{space}{plain_break}{high}"),
            59.5,
            59.5,
        ),
    ] {
        for (mode, expected_pt) in [(15, since_2013_pt), (14, before_pt)] {
            let body: String = format!(
                "{}{}{}",
                paragraph("", &text("Above")),
                paragraph("", &content),
                paragraph("", &text("Below"))
            );
            let page = Page::in_mode(&body, Some(mode));
            let actual_pt: f64 = page.text("Below").1 - page.text("Above").1 - 11.5;
            assert!(
                (actual_pt - expected_pt).abs() < 0.3,
                "mode {mode}, {expected_pt}pt in Word, {actual_pt}pt: {content}"
            );
        }
    }
}

/// Spaces that push a picture to the next line fill a line of their own, which has the
/// height of their font (Word 16.118.1 for Mac, in documents before and since Word 2013).
#[test]
fn spaces_that_push_a_picture_to_the_next_line_keep_their_height() {
    let spaces = |count: usize, size: u32| {
        format!(
            r#"<w:r><w:rPr><w:sz w:val="{size}"/></w:rPr><w:t xml:space="preserve">{}</w:t></w:r>"#,
            " ".repeat(count)
        )
    };
    let wide = |height_pt: f64| {
        let size: (f64, f64) = (400.0, height_pt);
        inline(size, None, &picture(&transform(size, ""), ""))
    };
    let one_and_a_half: &str = r#"w:line="360" w:lineRule="auto""#;
    for (spacing, content, word_pt) in [
        ("", spaces(50, 20) + &wide(24.0), 35.5),
        ("", spaces(20, 56) + &wide(60.0), 92.2),
        ("", spaces(50, 8) + &spaces(50, 20) + &wide(24.0), 35.5),
        (one_and_a_half, spaces(50, 20) + &wide(24.0), 47.0),
        // These stand on the line of the picture.
        ("", spaces(5, 20) + &wide(24.0), 24.0),
        ("", spaces(5, 56) + &wide(60.0), 60.0),
    ] {
        for mode in [14, 15] {
            let body: String = format!(
                "{}{}{}",
                paragraph("", &text("Above")),
                paragraph(spacing, &content),
                paragraph("", &text("Below"))
            );
            let page = Page::in_mode(&body, Some(mode));
            let actual_pt: f64 = page.text("Below").1 - page.text("Above").1 - 11.5;
            assert!(
                is_near(actual_pt, word_pt),
                "mode {mode}, {word_pt}pt in Word, {actual_pt}pt: {spacing} {content}"
            );
        }
    }
}

/// Word gives a picture's paragraph the space after of a paragraph of text: 8pt where the
/// styles have no `w:pPrDefault` and nothing states another (issue #2109).
#[test]
fn a_paragraph_with_only_pictures_has_the_space_after_of_a_text_paragraph() {
    let upright: String = inline(
        (60.0, 40.0),
        None,
        &picture(&transform((60.0, 40.0), ""), ""),
    );
    let two: String = format!("{upright}{upright}");
    for (content, properties, paragraph_defaults, space_after) in [
        (&upright, "", "", 8.0),
        (&two, "", "", 8.0),
        (
            &upright,
            r#"<w:pPr><w:spacing w:after="0"/></w:pPr>"#,
            "",
            0.0,
        ),
        (
            &upright,
            r#"<w:pPr><w:spacing w:after="400"/></w:pPr>"#,
            "",
            20.0,
        ),
        (&upright, "", "<w:pPrDefault/>", 0.0),
    ] {
        let page = Page::of_package(&package(
            &format!(
                "{}<w:p>{properties}{content}</w:p>{}",
                paragraph("", &text("Above")),
                paragraph("", &text("Below")),
            ),
            paragraph_defaults,
            Some(15),
        ));
        let distance: f64 = page.text("Below").1 - page.text("Above").1;
        let expected: f64 = TEXT_DESCENT_PT + 40.0 + space_after + 9.3;
        assert!(
            is_near(distance, expected),
            "{properties} {paragraph_defaults}: {distance}, in Word {expected}"
        );
    }
}

/// Pictures in the body, a list item, a table, a text box, groups, the header and the footer.
/// The second to last paragraph states no space, and the styles have no `w:pPrDefault`.
#[test]
#[rustfmt::skip]
fn the_fixture_has_its_pictures_and_its_lines_where_word_has_them() {
    /// The top left and the bottom right corner of each picture before it is turned and
    /// mirrored, from the top left of the page. Of the cropped picture it is the part drawn.
    const PICTURES: [((f64, f64), (f64, f64)); 29] = [
        ((127.6, 36.0), (107.6, 76.0)),
        ((149.8, 46.0), (179.8, 61.0)),
        ((170.4, 115.0), (220.4, 140.0)),
        ((250.4, 125.0), (290.4, 165.0)),
        ((354.9, 85.0), (426.9, 157.0)),
        ((139.2, 170.1), (109.2, 230.1)),
        ((174.2, 173.1), (211.2, 229.1)),
        ((306.2, 230.1), (246.2, 200.1)),
        ((391.2, 200.1), (331.2, 230.1)),
        ((436.7, 230.1), (496.7, 200.1)),
        ((148.8, 211.2), (124.8, 251.2)),
        ((109.2, 258.2), (149.2, 278.2)),
        ((191.5, 268.2), (171.5, 298.2)),
        ((199.7, 314.9), (174.7, 364.9)),
        ((221.9, 324.9), (261.9, 344.9)),
        ((115.3, 375.0), (155.3, 395.0)),
        ((175.3, 385.0), (215.3, 405.0)),
        ((120.3, 398.0), (140.3, 418.0)),
        ((311.7, 377.0), (291.7, 417.0)),
        ((72.8, 425.6), (122.8, 450.6)),
        ((222.8, 425.6), (192.8, 485.6)),
        ((353.3, 430.6), (383.3, 445.6)),
        ((102.2, 506.4), (72.2, 566.4)),
        ((92.3, 566.4), (132.3, 586.4)),
        ((282.0, 516.1), (342.0, 546.1)),
        ((355.7, 521.4), (380.3, 558.8)),
        ((72.0, 640.6), (132.0, 670.6)),
        ((114.4, 766.2), (139.0, 803.5)),
        ((171.9, 773.9), (201.9, 788.9)),
    ];
    const BASELINES: [(&str, f64); 12] = [
        ("Header", 75.8),
        ("Extentandtransform:", 164.9),
        ("Turned:", 230.2),
        ("Exact20pt:", 251.3),
        ("Double:", 298.3),
        ("Alistitemwith", 364.8),
        ("Groups:", 420.0),
        ("Group", 455.5),
        ("Box", 606.5),
        ("Nospaceisstatedbetweenthepictureandthisparagraph.", 687.8),
        ("Theend.", 707.5),
        ("Footer", 803.8),
    ];
    let is_close = |value: f64, expected: f64| (value - expected).abs() <= 0.8;
    let page = Page::of_package(FIXTURE);
    assert_eq!(page.pictures.len(), PICTURES.len());
    for (first, opposite) in PICTURES {
        assert!(
            page.pictures.iter().any(|picture| {
                [(picture.corners[0], first), (picture.corners[2], opposite)]
                    .iter()
                    .all(|(corner, word)| is_close(corner.0, word.0) && is_close(corner.1, word.1))
            }),
            "no picture from {first:?} to {opposite:?}: {:.1?}",
            page.pictures.iter().map(|picture| (picture.corners[0], picture.corners[2])).collect::<Vec<_>>()
        );
    }
    for (text, word) in BASELINES {
        let (_, baseline) = page.text(text);
        assert!(is_close(baseline, word), "{text}: {baseline:.1}, in Word {word}");
    }
}
