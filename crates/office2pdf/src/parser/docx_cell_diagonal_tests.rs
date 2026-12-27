//! The diagonal rules of table cells (issue #2167), as measured in Word 16.118 for Mac.

use super::*;

const W: &str = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const RED: &str = r#"w:val="single" w:sz="8" w:color="FF0000""#;
const BLUE: &str = r#"w:val="single" w:sz="8" w:color="0000FF""#;
const RULE: &str = r#"w:val="single" w:sz="4" w:color="808080""#;

fn borders(sides: &[(&str, &str)]) -> String {
    let sides: String = sides
        .iter()
        .map(|(name, attributes)| format!("<w:{name} {attributes}/>"))
        .collect();
    format!("<w:tcBorders>{sides}</w:tcBorders>")
}

/// A cell of 100pt for each column that it spans.
fn cell(span: u32, properties: &str, content: &str) -> String {
    format!(
        r#"<w:tc><w:tcPr><w:tcW w:w="{}" w:type="dxa"/><w:gridSpan w:val="{span}"/>{properties}</w:tcPr>{content}</w:tc>"#,
        2000 * span
    )
}

fn row(properties: &str, cells: &[String]) -> String {
    format!(
        "<w:tr><w:trPr>{properties}</w:trPr>{}</w:tr>",
        cells.concat()
    )
}

/// A table of the style `T` with two columns, rules of half a point and no cell margins.
fn table(rows: &[String]) -> String {
    let rules: String = ["top", "left", "bottom", "right", "insideH", "insideV"]
        .map(|name| format!("<w:{name} {RULE}/>"))
        .concat();
    format!(
        r#"<w:tbl><w:tblPr><w:tblStyle w:val="T"/><w:tblW w:w="4000" w:type="dxa"/><w:tblBorders>{rules}</w:tblBorders><w:tblLayout w:type="fixed"/><w:tblCellMar><w:left w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tblCellMar><w:tblLook w:val="01E0"/></w:tblPr><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>{}</w:tbl>"#,
        rows.concat()
    )
}

fn document(body: &str, styles: &str) -> Document {
    let document = format!(
        r#"<w:document xmlns:w="{W}"><w:body>{body}<w:p/><w:sectPr><w:pgSz w:w="6000" w:h="6000"/><w:pgMar w:top="1000" w:right="1000" w:bottom="1000" w:left="1000" w:header="0" w:footer="0" w:gutter="0"/></w:sectPr></w:body></w:document>"#
    );
    let styles = format!(
        r#"<w:styles xmlns:w="{W}"><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="20"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults>{styles}</w:styles>"#
    );
    let data = build_docx_with_styles_xml(&document, &styles);
    DocxParser
        .parse(&data, &ConvertOptions::default())
        .unwrap()
        .0
}

fn table_style(id: &str, properties: &str) -> String {
    format!(
        r#"<w:style w:type="table" w:styleId="{id}"><w:name w:val="{id}"/>{properties}</w:style>"#
    )
}

fn whole_table(sides: &[(&str, &str)]) -> String {
    format!("<w:tcPr>{}</w:tcPr>", borders(sides))
}

fn region(kind: &str, sides: &[(&str, &str)]) -> String {
    format!(
        r#"<w:tblStylePr w:type="{kind}">{}</w:tblStylePr>"#,
        whole_table(sides)
    )
}

/// The falling and the rising diagonal of the first cell.
fn diagonals_of_first_cell(
    direct: &[(&str, &str)],
    styles: &str,
) -> [Option<crate::ir::BorderSide>; 2] {
    let rows = [row(
        "",
        &[cell(1, &borders(direct), "<w:p/>"), cell(1, "", "<w:p/>")],
    )];
    let document = document(&table(&rows), styles);
    first_table(&document).rows[0].cells[0]
        .diagonals
        .as_deref()
        .map_or([None, None], |diagonals| {
            [diagonals.falling.clone(), diagonals.rising.clone()]
        })
}

fn colors_of_first_cell(direct: &[(&str, &str)], styles: &str) -> [Option<Color>; 2] {
    diagonals_of_first_cell(direct, styles).map(|side| side.map(|side| side.color))
}

#[test]
fn a_diagonal_has_the_width_the_style_and_the_color_of_word() {
    use BorderLineStyle::{DashDot, DashDotDot, Dashed, Dotted, Solid};
    let red = Color::new(255, 0, 0);
    let black = Color::black();
    for (attributes, expected) in [
        (RED, Some((0.96, Solid, red))),
        (
            r#"w:val="single" w:sz="8" w:color="auto""#,
            Some((0.96, Solid, black)),
        ),
        // No size is too small to be seen.
        (
            r#"w:val="single" w:sz="0" w:color="auto""#,
            Some((0.24, Solid, black)),
        ),
        (
            r#"w:val="single" w:sz="1" w:color="auto""#,
            Some((0.24, Solid, black)),
        ),
        (
            r#"w:val="single" w:sz="200" w:color="auto""#,
            Some((24.96, Solid, black)),
        ),
        (
            r#"w:val="thick" w:sz="8" w:color="FF0000""#,
            Some((1.92, Solid, red)),
        ),
        (
            r#"w:val="double" w:sz="8" w:color="FF0000""#,
            Some((2.88, Solid, red)),
        ),
        // Broken lines are thin at any size.
        (
            r#"w:val="dotted" w:sz="24" w:color="FF0000""#,
            Some((0.24, Dotted, red)),
        ),
        (
            r#"w:val="dashed" w:sz="24" w:color="FF0000""#,
            Some((0.24, Dashed, red)),
        ),
        (
            r#"w:val="dashSmallGap" w:sz="24" w:color="FF0000""#,
            Some((0.24, Dashed, red)),
        ),
        (
            r#"w:val="dotDash" w:sz="24" w:color="FF0000""#,
            Some((0.24, DashDot, red)),
        ),
        (
            r#"w:val="dotDotDash" w:sz="24" w:color="FF0000""#,
            Some((0.24, DashDotDot, red)),
        ),
        // The other styles are solid.
        (
            r#"w:val="triple" w:sz="8" w:color="FF0000""#,
            Some((0.96, Solid, red)),
        ),
        (
            r#"w:val="wave" w:sz="8" w:color="FF0000""#,
            Some((0.96, Solid, red)),
        ),
        (
            r#"w:val="thinThickSmallGap" w:sz="24" w:color="FF0000""#,
            Some((2.88, Solid, red)),
        ),
        (r#"w:val="nil""#, None),
        (r#"w:val="nil" w:sz="8" w:color="FF0000""#, None),
        (r#"w:val="none" w:sz="0" w:color="auto""#, None),
        (r#"w:val="none""#, None),
        (
            r#"w:val="none" w:sz="8" w:color="auto""#,
            Some((0.96, Solid, black)),
        ),
        (
            r#"w:val="none" w:sz="0" w:color="FF0000""#,
            Some((0.24, Solid, red)),
        ),
    ] {
        let sides = [("tl2br", attributes), ("tr2bl", attributes)];
        let style = table_style("T", &whole_table(&sides));
        for (origin, diagonals) in [
            ("cell", diagonals_of_first_cell(&sides, "")),
            ("style", diagonals_of_first_cell(&[], &style)),
        ] {
            for side in diagonals {
                let hundredths = |width: f64| (width * 100.0).round() / 100.0;
                assert_eq!(
                    side.map(|side| (hundredths(side.width), side.style, side.color)),
                    expected,
                    "{attributes} of the {origin}"
                );
            }
        }
    }
}

#[test]
fn a_cell_states_each_diagonal_over_its_style() {
    let red = Some(Color::new(255, 0, 0));
    let blue = Some(Color::new(0, 0, 255));
    let nil = r#"w:val="nil""#;
    let empty = r#"w:val="none" w:sz="0" w:space="0" w:color="auto""#;
    let style = table_style("T", &whole_table(&[("tl2br", RED), ("tr2bl", RED)]));
    for (direct, expected) in [
        (vec![], [red, red]),
        (vec![("tl2br", BLUE)], [blue, red]),
        (vec![("tr2bl", BLUE)], [red, blue]),
        (vec![("tl2br", nil)], [None, red]),
        (vec![("tl2br", nil), ("tr2bl", empty)], [None, None]),
    ] {
        assert_eq!(
            colors_of_first_cell(&direct, &style),
            expected,
            "{direct:?}"
        );
    }
}

#[test]
fn a_diagonal_of_the_whole_table_outranks_the_regions_of_its_style() {
    let red = Some(Color::new(255, 0, 0));
    let blue = Some(Color::new(0, 0, 255));
    let nil = r#"w:val="nil""#;
    for (properties, expected) in [
        (region("firstRow", &[("tl2br", BLUE)]), blue),
        (
            whole_table(&[("tl2br", RED)]) + &region("firstRow", &[("tl2br", BLUE)]),
            red,
        ),
        (
            whole_table(&[("tl2br", RED)]) + &region("firstRow", &[("tl2br", nil)]),
            red,
        ),
        (
            whole_table(&[("tl2br", nil)]) + &region("firstRow", &[("tl2br", BLUE)]),
            blue,
        ),
        // Between regions the stronger one decides, also with a `nil`.
        (
            region("firstRow", &[("tl2br", BLUE)]) + &region("nwCell", &[("tl2br", RED)]),
            red,
        ),
        (
            region("firstRow", &[("tl2br", BLUE)]) + &region("nwCell", &[("tl2br", nil)]),
            None,
        ),
        (region("lastRow", &[("tr2bl", BLUE)]), None),
    ] {
        let style = table_style("T", &properties);
        assert_eq!(
            colors_of_first_cell(&[], &style)[0],
            expected,
            "{properties}"
        );
    }
}

#[cfg(not(target_arch = "wasm32"))]
mod paint {
    use super::*;
    use crate::render::pdf::{PaintedKind, PaintedPrimitive, compiled_page_paint_sequences};

    /// The place of the table in the page.
    const X: f64 = 50.0;
    const Y: f64 = 50.0;
    /// Half a point in the grid of Word, as the rules at the left of a cell are drawn.
    const RULE_PT: f64 = 0.48;
    /// The room of a rule of half a point above a row.
    const ROOM_PT: f64 = 0.5;

    fn pages_of(document: &Document) -> Vec<Vec<PaintedPrimitive>> {
        let output = crate::render::typst_gen::generate_typst(document).unwrap();
        compiled_page_paint_sequences(&output.source, &output.images).unwrap()
    }

    fn pages(body: &str) -> Vec<Vec<PaintedPrimitive>> {
        pages_of(&document(body, ""))
    }

    /// An oblique line: its ends, the upper one first, and its colour.
    #[derive(Debug, Clone)]
    struct Oblique {
        from: (f64, f64),
        to: (f64, f64),
        width: f64,
        dash: Option<Vec<f64>>,
        color: Color,
    }

    fn obliques(page: &[PaintedPrimitive]) -> Vec<Oblique> {
        page.iter().filter_map(oblique).collect()
    }

    fn oblique(paint: &PaintedPrimitive) -> Option<Oblique> {
        let Some(typst::visualize::Geometry::Line(along)) = &paint.geometry else {
            return None;
        };
        let (along_x, along_y) = (along.x.to_pt(), along.y.to_pt());
        if along_x.abs() < 0.01 || along_y.abs() < 0.01 {
            return None;
        }
        let from = (paint.transform.tx.to_pt(), paint.transform.ty.to_pt());
        let stroke = paint.stroke.clone().unwrap();
        let [r, g, b, _] = stroke.color.unwrap().to_vec4_u8();
        Some(Oblique {
            from,
            to: (from.0 + along_x, from.1 + along_y),
            width: stroke.thickness_pt,
            dash: stroke.dash_pattern_pt,
            color: Color::new(r, g, b),
        })
    }

    #[track_caller]
    fn assert_near(actual: (f64, f64), expected: (f64, f64)) {
        assert!(
            (actual.0 - expected.0).abs() < 0.01 && (actual.1 - expected.1).abs() < 0.01,
            "{actual:?} instead of {expected:?}"
        );
    }

    #[track_caller]
    fn assert_runs(line: &Oblique, from: (f64, f64), to: (f64, f64)) {
        assert_near(line.from, from);
        assert_near(line.to, to);
    }

    fn both() -> String {
        borders(&[("tl2br", RED), ("tr2bl", BLUE)])
    }

    fn text(text: &str) -> String {
        format!("<w:p><w:r><w:t>{text}</w:t></w:r></w:p>")
    }

    fn exact(height_twips: u32) -> String {
        format!(r#"<w:trHeight w:val="{height_twips}" w:hRule="exact"/>"#)
    }

    /// The rectangles that fill a part of a cell, without the rules.
    fn fills(page: &[PaintedPrimitive]) -> Vec<(f64, f64, f64, f64)> {
        page.iter()
            .filter(|paint| paint.rectangle_fill.is_some())
            .map(|paint| paint.bounds)
            .filter(|bounds| bounds.2 - bounds.0 > 2.0 && bounds.3 - bounds.1 > 2.0)
            .collect()
    }

    #[test]
    fn diagonals_run_between_the_rules_around_a_cell() {
        let pages = pages(&table(&[row(
            &exact(800),
            &[cell(1, &both(), &text("a")), cell(1, &both(), &text("b"))],
        )]));
        let lines = obliques(&pages[0]);
        assert_eq!(lines.len(), 4, "{lines:?}");
        for (column, lines) in lines.chunks(2).enumerate() {
            let left = X + 100.0 * column as f64;
            let (left, right) = (left + RULE_PT, left + 100.0);
            let (top, bottom) = (Y + ROOM_PT, Y + 40.0);
            assert_runs(&lines[0], (left, top), (right, bottom));
            assert_runs(&lines[1], (right, top), (left, bottom));
            assert_eq!(lines[0].color, Color::new(255, 0, 0));
            assert_eq!(lines[1].color, Color::new(0, 0, 255));
        }
        // There is no private fill left.
        assert!(fills(&pages[0]).is_empty());
    }

    #[test]
    fn diagonals_follow_the_height_that_the_text_gives_the_row() {
        let tall = ["one", "two", "three", "four"].map(text).concat();
        let plain = |properties: &str| {
            pages(&table(&[
                row("", &[cell(1, properties, &text("a")), cell(1, "", &tall)]),
                row(
                    "",
                    &[cell(1, "", &text("under")), cell(1, "", &text("under"))],
                ),
            ]))
        };
        let shading = r#"<w:shd w:val="clear" w:color="auto" w:fill="FFFF00"/>"#;
        let shaded = plain(shading);
        let filled = fills(&shaded[0])[0];
        assert!(filled.3 - filled.1 > 40.0, "{filled:?}");
        let ruled = plain(&(both() + shading));
        assert_eq!(fills(&ruled[0]), [filled]);
        let lines = obliques(&ruled[0]);
        assert_eq!(lines.len(), 2);
        let (left, top) = (filled.0 + RULE_PT, filled.1 + ROOM_PT);
        assert_runs(&lines[0], (left, top), (filled.2, filled.3));
        assert_runs(&lines[1], (filled.2, top), (left, filled.3));

        // The diagonals move no text and lie over it.
        let words = |page: &[PaintedPrimitive]| -> Vec<_> {
            page.iter()
                .filter(|paint| paint.kind == PaintedKind::Text)
                .map(|paint| paint.bounds)
                .collect()
        };
        assert_eq!(words(&ruled[0]), words(&shaded[0]));
        let first_line = ruled[0].iter().position(|paint| oblique(paint).is_some());
        let last_word = ruled[0]
            .iter()
            .rposition(|paint| paint.kind == PaintedKind::Text && paint.bounds.1 < filled.3);
        assert!(first_line > last_word, "{first_line:?} {last_word:?}");
    }

    #[test]
    fn diagonals_cross_the_whole_of_a_merged_cell() {
        let restart = r#"<w:vMerge w:val="restart"/>"#;
        let covered = cell(1, &(r#"<w:vMerge/>"#.to_string() + &both()), "<w:p/>");
        let pages = pages(&table(&[
            row(&exact(600), &[cell(2, &both(), &text("wide"))]),
            row(
                &exact(600),
                &[
                    cell(1, &(restart.to_string() + &both()), "<w:p/>"),
                    cell(1, "", "<w:p/>"),
                ],
            ),
            row(&exact(600), &[covered, cell(1, "", "<w:p/>")]),
        ]));
        let lines = obliques(&pages[0]);
        assert_eq!(lines.len(), 4, "{lines:?}");
        let left = X + RULE_PT;
        assert_runs(&lines[0], (left, Y + ROOM_PT), (X + 200.0, Y + 30.0));
        assert_runs(&lines[1], (X + 200.0, Y + ROOM_PT), (left, Y + 30.0));
        assert_runs(&lines[2], (left, Y + 30.0 + ROOM_PT), (X + 100.0, Y + 90.0));
        assert_runs(&lines[3], (X + 100.0, Y + 30.0 + ROOM_PT), (left, Y + 90.0));
    }

    #[test]
    fn upper_corners_lie_below_the_margins_of_the_row() {
        let margins = |top: u32, bottom: u32| {
            format!(
                r#"{}<w:tcMar><w:top w:w="{top}" w:type="dxa"/><w:bottom w:w="{bottom}" w:type="dxa"/></w:tcMar>"#,
                both()
            )
        };
        for (first, second, expected) in [
            ((0, 0), (0, 0), [0.0, 0.0]),
            ((200, 0), (0, 0), [10.0, 10.0]),
            // With a lower margin in the row each cell takes its own upper one back.
            ((200, 200), (200, 0), [0.0, 0.0]),
            ((200, 0), (100, 200), [0.0, 5.0]),
        ] {
            let pages = pages(&table(&[row(
                &exact(1200),
                &[
                    cell(1, &margins(first.0, first.1), "<w:p/>"),
                    cell(1, &margins(second.0, second.1), "<w:p/>"),
                ],
            )]));
            let lines = obliques(&pages[0]);
            assert_eq!(lines.len(), 4);
            for (column, inset) in expected.into_iter().enumerate() {
                let falling = &lines[2 * column];
                let left = X + 100.0 * column as f64;
                // The lower margin of the row adds to its exact height.
                let below = f64::from(first.1.max(second.1)) / 20.0;
                assert_runs(
                    falling,
                    (left + RULE_PT, Y + ROOM_PT + inset),
                    (left + 100.0, Y + 60.0 + below),
                );
            }
        }
    }

    /// The corners follow the rule where it is painted, as in Word.
    // TODO(place of rules that a cell states): Word centres a vertical one of 12pt on the
    // boundary, where ours starts, so its corners lie 6pt further left.
    #[test]
    fn a_wide_rule_beside_a_cell_moves_the_corners() {
        let wide = r#"w:val="single" w:sz="48" w:color="808080""#;
        let both = [("tl2br", RED), ("tr2bl", BLUE)];
        for sides in [
            // The rule at the boundary belongs to either of the two cells.
            (vec![], vec![("left", wide)]),
            (vec![("right", wide)], vec![]),
            (
                vec![("right", wide)],
                ["top", "left", "bottom", "right"]
                    .map(|name| (name, r#"w:val="nil""#))
                    .to_vec(),
            ),
        ] {
            let second = [sides.1, both.to_vec()].concat();
            let pages = pages(&table(&[row(
                &exact(800),
                &[
                    cell(1, &borders(&sides.0), "<w:p/>"),
                    cell(1, &borders(&second), "<w:p/>"),
                ],
            )]));
            let lines = obliques(&pages[0]);
            assert_runs(
                &lines[0],
                (X + 100.0 + 6.0, Y + ROOM_PT),
                (X + 200.0, Y + 40.0),
            );
        }
    }

    #[test]
    fn widths_and_dashes_have_whole_steps_of_the_grid() {
        for (attributes, width, dash) in [
            (r#"w:val="single" w:sz="1""#, 0.24, None),
            (r#"w:val="single" w:sz="5""#, 0.48, None),
            (r#"w:val="single" w:sz="6""#, 0.72, None),
            (r#"w:val="single" w:sz="8""#, 0.96, None),
            (r#"w:val="single" w:sz="18""#, 2.16, None),
            (r#"w:val="single" w:sz="24""#, 2.88, None),
            (r#"w:val="single" w:sz="96""#, 12.0, None),
            (r#"w:val="thick" w:sz="8""#, 1.92, None),
            (r#"w:val="thick" w:sz="24""#, 5.76, None),
            (r#"w:val="double" w:sz="8""#, 2.88, None),
            (r#"w:val="dotted" w:sz="8""#, 0.24, Some(vec![0.72, 0.72])),
            (r#"w:val="dashed" w:sz="8""#, 0.24, Some(vec![4.32, 1.44])),
            (
                r#"w:val="dotDash" w:sz="8""#,
                0.24,
                Some(vec![2.16, 1.44, 0.72, 1.44]),
            ),
            (
                r#"w:val="dotDotDash" w:sz="8""#,
                0.24,
                Some(vec![2.16, 0.72, 0.72, 0.72, 0.72, 0.72]),
            ),
        ] {
            let sides = borders(&[("tl2br", &format!(r#"{attributes} w:color="FF0000""#))]);
            let pages = pages(&table(&[row(
                &exact(800),
                &[cell(1, &sides, "<w:p/>"), cell(1, "", "<w:p/>")],
            )]));
            let lines = obliques(&pages[0]);
            assert_eq!(lines.len(), 1, "{attributes}");
            assert!(
                (lines[0].width - width).abs() < 0.001,
                "{attributes}: {lines:?}"
            );
            assert_eq!(lines[0].dash.is_some(), dash.is_some(), "{attributes}");
            for (actual, expected) in lines[0].dash.iter().flatten().zip(dash.iter().flatten()) {
                assert!((actual - expected).abs() < 0.001, "{attributes}: {lines:?}");
            }
            assert_eq!(
                lines[0].dash.as_ref().map(Vec::len),
                dash.as_ref().map(Vec::len)
            );
        }
    }

    fn lines_of_text(count: usize) -> String {
        (1..=count)
            .map(|line| text(&format!("line {line}")))
            .collect()
    }

    #[test]
    fn a_row_over_two_pages_has_diagonals_in_each_part() {
        let pages = pages(&table(&[row(
            "",
            &[
                cell(1, &both(), &lines_of_text(25)),
                cell(1, &both(), &text("short")),
            ],
        )]));
        assert_eq!(pages.len(), 2);
        for page in &pages {
            let lines = obliques(page);
            assert_eq!(lines.len(), 4, "{lines:?}");
            // Both cells reach from the top to the bottom of the part of the row.
            assert_eq!(lines[0].from.1, lines[2].from.1);
            assert_eq!(lines[0].to.1, lines[2].to.1);
            assert!((lines[0].from.1 - Y).abs() < 1.0, "{lines:?}");
        }
        let last = pages[1]
            .iter()
            .filter(|paint| paint.kind == PaintedKind::Text)
            .map(|paint| paint.transform.ty.to_pt())
            .fold(0.0, f64::max);
        let bottom = obliques(&pages[1])[0].to.1;
        assert!((last..last + 5.0).contains(&bottom), "{last} {bottom}");
    }

    #[test]
    fn a_merged_cell_over_two_pages_has_diagonals_in_its_first_part() {
        let merged = |properties: &str| cell(1, &(properties.to_string() + &both()), "<w:p/>");
        let beside = cell(1, "", &lines_of_text(5));
        let mut rows = vec![row(
            "",
            &[merged(r#"<w:vMerge w:val="restart"/>"#), beside.clone()],
        )];
        rows.extend((0..5).map(|_| row("", &[merged("<w:vMerge/>"), beside.clone()])));
        let pages = pages(&table(&rows));
        assert_eq!(pages.len(), 2);
        let lines = obliques(&pages[0]);
        assert_eq!(lines.len(), 2, "{lines:?}");
        assert!(lines[0].to.1 > 230.0, "{lines:?}");
        assert!(obliques(&pages[1]).is_empty());
        for page in &pages {
            assert!(fills(page).is_empty());
        }
    }

    #[test]
    fn repeated_heading_rows_have_diagonals_on_each_page() {
        let heading = "<w:tblHeader/>";
        let merged = |properties: &str| cell(1, &(properties.to_string() + &both()), "<w:p/>");
        let mut rows = vec![
            row(
                heading,
                &[
                    merged(r#"<w:vMerge w:val="restart"/>"#),
                    cell(1, &both(), "<w:p/>"),
                ],
            ),
            row(heading, &[merged("<w:vMerge/>"), cell(1, "", "<w:p/>")]),
        ];
        rows.extend((0..20).map(|_| row("", &[cell(1, "", &text("body")), cell(1, "", "<w:p/>")])));
        let pages = pages(&table(&rows));
        assert_eq!(pages.len(), 2);
        for page in &pages {
            assert_eq!(obliques(page).len(), 4);
        }
    }

    #[test]
    fn nested_tables_lie_below_the_diagonals_of_the_outer_cell() {
        let green = r#"w:val="single" w:sz="8" w:color="00FF00""#;
        let inner = format!(
            r#"<w:tbl><w:tblPr><w:tblW w:w="1000" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid><w:gridCol w:w="1000"/></w:tblGrid><w:tr><w:trPr>{}</w:trPr><w:tc><w:tcPr><w:tcW w:w="1000" w:type="dxa"/>{}</w:tcPr><w:p/></w:tc></w:tr></w:tbl><w:p/>"#,
            exact(400),
            borders(&[("tl2br", green)])
        );
        let pages = pages(&table(&[row(
            "",
            &[cell(1, &both(), &inner), cell(1, "", "<w:p/>")],
        )]));
        let lines = obliques(&pages[0]);
        let colors: Vec<Color> = lines.iter().map(|line| line.color).collect();
        assert_eq!(
            colors,
            [
                Color::new(0, 255, 0),
                Color::new(255, 0, 0),
                Color::new(0, 0, 255)
            ]
        );
        assert!(
            (lines[0].to.1 - lines[0].from.1 - 20.0).abs() < 0.01,
            "{lines:?}"
        );
        assert!(
            (lines[0].to.0 - lines[0].from.0 - 50.0).abs() < 0.01,
            "{lines:?}"
        );
    }

    #[test]
    fn a_table_in_a_page_header_has_diagonals_on_each_page() {
        let merged = |properties: &str| cell(1, &(properties.to_string() + &both()), "<w:p/>");
        let header = table(&[
            row(
                &exact(400),
                &[
                    merged(r#"<w:vMerge w:val="restart"/>"#),
                    cell(1, "", "<w:p/>"),
                ],
            ),
            row(&exact(400), &[merged("<w:vMerge/>"), cell(1, "", "<w:p/>")]),
        ]) + "<w:p/>";
        let body = r#"<w:p><w:r><w:t>one</w:t><w:br w:type="page"/><w:t>two</w:t></w:r></w:p>"#;
        let data = edge_space_tests::docx_with_styles(body, &header, "");
        let (document, _) = DocxParser.parse(&data, &ConvertOptions::default()).unwrap();
        let pages = pages_of(&document);
        assert_eq!(pages.len(), 2);
        for page in &pages {
            let lines = obliques(page);
            assert_eq!(lines.len(), 2, "{lines:?}");
            assert_runs(
                &lines[0],
                (72.0 + RULE_PT, 36.0 + ROOM_PT),
                (172.0, 36.0 + 40.0),
            );
        }
    }
}
