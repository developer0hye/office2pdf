//! What each test expects was read from the bitmaps in exports of Excel for
//! Mac 16.118.

use super::*;

const SERIES: Color = Color {
    r: 0x37,
    g: 0x60,
    b: 0x92,
};
const MARK: Color = Color { r: 255, g: 0, b: 0 };
const BLACK: Color = Color { r: 0, g: 0, b: 0 };
const MIXED: [f64; 8] = [3.0, -2.0, 5.0, 0.0, -4.0, 7.0, 1.0, 4.0];
const RISING: [f64; 8] = [1.0, 2.0, 3.0, 4.0, 5.0, 6.0, 7.0, 8.0];

fn sparkline(kind: SparklineKind, values: &[f64]) -> SparklineInfo {
    SparklineInfo {
        kind,
        ..SparklineInfo::line(values.iter().copied().map(Some).collect(), SERIES)
    }
}

fn bitmap(sparkline: &SparklineInfo, width: f64, height: f64) -> image::RgbaImage {
    let canvas = Canvas::of(sparkline, width, height).expect("a sparkline that shows");
    canvas.image
}

/// The runs of like pixel columns: the first one, the one behind the last,
/// and the rows between which they are inked.
type Runs = Vec<(u32, u32, u32, u32)>;

fn runs(image: &image::RgbaImage) -> Runs {
    let mut runs: Runs = Vec::new();
    for x in 0..image.width() {
        let mut inked = (0..image.height()).filter(|y| image.get_pixel(x, *y).0[3] > 0);
        let Some(top) = inked.next() else { continue };
        let bottom: u32 = inked.next_back().unwrap_or(top) + 1;
        match runs.last_mut() {
            Some(run) if (run.1, run.2, run.3) == (x, top, bottom) => run.1 = x + 1,
            _ => runs.push((x, x + 1, top, bottom)),
        }
    }
    runs
}

fn runs_of(sparkline: &SparklineInfo, width: f64, height: f64) -> Runs {
    runs(&bitmap(sparkline, width, height))
}

#[test]
fn columns_run_up_and_down_from_zero() {
    let expected = [
        (2, 7, 12, 18),
        (7, 13, 18, 22),
        (13, 18, 8, 18),
        (24, 29, 18, 26),
        (29, 34, 4, 18),
        (34, 40, 16, 18),
        (40, 45, 10, 18),
    ];
    let columns = sparkline(SparklineKind::Column, &MIXED);
    assert_eq!(runs_of(&columns, 48.0, 30.0), expected);
}

#[test]
fn columns_of_one_sign_leave_the_smallest_a_line() {
    let columns = sparkline(SparklineKind::Column, &RISING);
    let expected = [
        (2, 7, 25, 26),
        (7, 13, 23, 26),
        (13, 18, 20, 26),
        (18, 24, 16, 26),
        (24, 29, 13, 26),
        (29, 34, 10, 26),
        (34, 40, 7, 26),
        (40, 45, 4, 26),
    ];
    assert_eq!(runs_of(&columns, 48.0, 30.0), expected);
    // Equal values fill the height.
    let equal = sparkline(SparklineKind::Column, &[5.0; 8]);
    assert_eq!(runs_of(&equal, 48.0, 30.0), [(2, 45, 4, 26)]);
    let negative = sparkline(SparklineKind::Column, &[-1.0, -2.0, -8.0]);
    let from_above: Vec<u32> = runs_of(&negative, 48.0, 30.0)
        .iter()
        .map(|run| run.2)
        .collect();
    assert_eq!(from_above, [4, 4, 4]);
}

#[test]
fn wide_slots_leave_a_gap_and_odd_cells_lose_a_pixel() {
    let edges = |values: &[f64], width: f64| -> Vec<(u32, u32)> {
        runs_of(&sparkline(SparklineKind::Column, values), width, 24.0)
            .iter()
            .map(|run| (run.0, run.1))
            .collect()
    };
    let five = [2.0, 4.0, 3.0, 9.0, 6.0];
    assert_eq!(
        edges(&five, 33.0),
        [(2, 8), (8, 13), (13, 19), (19, 24), (24, 30)]
    );
    assert_eq!(
        edges(&five, 39.0),
        [(3, 8), (10, 15), (17, 21), (23, 28), (30, 35)]
    );
    assert_eq!(
        edges(&RISING, 59.0),
        [
            (3, 8),
            (10, 15),
            (16, 21),
            (23, 28),
            (30, 35),
            (37, 42),
            (43, 48),
            (50, 55)
        ]
    );
    let image = bitmap(&sparkline(SparklineKind::Column, &RISING), 59.0, 17.0);
    assert_eq!(image.dimensions(), (58, 16));
}

#[test]
fn stated_edges_cut_the_columns() {
    use SparklineEdge::{Group, OwnValues, Stated};
    let bounded = |values: &[f64], lower_edge: SparklineEdge, upper_edge: SparklineEdge| {
        let columns = SparklineInfo {
            lower_edge,
            upper_edge,
            ..sparkline(SparklineKind::Column, values)
        };
        Canvas::of(&columns, 72.0, 60.0).map(|canvas| runs(&canvas.image))
    };
    assert_eq!(
        bounded(&MIXED, Stated(2.0), OwnValues).unwrap(),
        [
            (3, 9, 46, 56),
            (20, 26, 25, 56),
            (45, 51, 4, 56),
            (62, 68, 35, 56)
        ]
    );
    assert_eq!(
        bounded(&MIXED, OwnValues, Stated(5.0)).unwrap(),
        [
            (3, 9, 16, 33),
            (12, 18, 33, 44),
            (20, 26, 4, 33),
            (37, 43, 33, 56),
            (45, 51, 4, 33),
            (53, 59, 27, 33),
            (62, 68, 10, 33)
        ]
    );
    // Nothing shows where the edge lies beyond all values.
    assert_eq!(bounded(&RISING, Stated(20.0), OwnValues), None);
    assert_eq!(bounded(&RISING, OwnValues, Stated(0.0)), None);
    assert_eq!(bounded(&[5.0; 8], OwnValues, Stated(5.0)), None);
    // Neither do columns on the other side of zero than the whole scale.
    assert_eq!(bounded(&[-5.0; 8], Stated(0.0), Stated(5.0)), None);
    // The lowest value of a group keeps its line, as that of one sparkline.
    let of_group = bounded(&RISING, Group(1.0), Group(10.0)).unwrap();
    assert_eq!(of_group[0].2..of_group[0].3, 55..56);
}

#[test]
fn wins_and_losses_have_one_size() {
    let blocks = sparkline(SparklineKind::WinLoss, &MIXED);
    let expected = [
        (2, 7, 4, 15),
        (7, 13, 15, 26),
        (13, 18, 4, 15),
        (24, 29, 15, 26),
        (29, 45, 4, 15),
    ];
    assert_eq!(runs_of(&blocks, 48.0, 30.0), expected);
}

#[test]
fn the_axis_shows_where_the_scale_reaches_zero() {
    use SparklineEdge::{OwnValues, Stated};
    // The ends of the axis, where no line crosses it.
    let axis_rows = |kind: SparklineKind, values: &[f64], lower_edge: SparklineEdge| -> Vec<u32> {
        let with_axis = SparklineInfo {
            axis_color: Some(BLACK),
            lower_edge,
            ..sparkline(kind, values)
        };
        let image = bitmap(&with_axis, 48.0, 30.0);
        (0..30)
            .filter(|row| {
                [2, 44]
                    .iter()
                    .all(|x| image.get_pixel(*x, *row).0 == [0, 0, 0, 255])
            })
            .collect()
    };
    assert_eq!(
        axis_rows(SparklineKind::Column, &MIXED, OwnValues),
        [17, 18]
    );
    assert_eq!(axis_rows(SparklineKind::Line, &MIXED, OwnValues), [17, 18]);
    assert_eq!(
        axis_rows(SparklineKind::WinLoss, &RISING, OwnValues),
        [14, 15]
    );
    assert_eq!(
        axis_rows(SparklineKind::Column, &[5.0; 8], OwnValues),
        [25, 26]
    );
    assert_eq!(axis_rows(SparklineKind::Column, &RISING, OwnValues), [0; 0]);
    assert_eq!(
        axis_rows(SparklineKind::Column, &RISING, Stated(0.0)),
        [25, 26]
    );
}

/// The shade of each pixel in quarters, as Excel prints the line.
const THIN_LINE: [&str; 24] = [
    "..................................................",
    "..................................................",
    "..................................................",
    "..................................................",
    "................................2442..............",
    "................................2444..............",
    "...............32...............44342.............",
    "..............2443.............2421441.....132....",
    "..............44442............242.343....1442....",
    "....22.......2441442...........44..1441..2443.....",
    "....343......442.2442.........242...243.2442......",
    "....1442....244...2441........442....443442.......",
    ".....1442...442....2441......244.....24441........",
    "......2442.244......343......242......231.........",
    ".......2441442.......343.....44...................",
    "........24444.........343...242...................",
    ".........3442..........343..242...................",
    "..........23............343.44....................",
    ".........................34442....................",
    "..........................3442....................",
    "..................................................",
    "..................................................",
    "..................................................",
    "..................................................",
];
const THICK_LINE: [&str; 30] = [
    "................................................",
    "................................................",
    "................................................",
    "................................................",
    "..............................4441..............",
    ".............................14443..............",
    ".............................24444..............",
    "..............242............344442.............",
    "..............4441...........444444.............",
    ".............24443..........14443441.....242....",
    ".............444441.........24421443....3444....",
    "...242......2444443.........2442.4441.134442....",
    "...4441.....24424442........444..2443144442.....",
    "...3444.....44412444.......1444...44444441......",
    "....4443...2443..3442......2442...3444431.......",
    "....14441..3442..14441.....2442...14443.........",
    ".....3444.1444....3443.....4441....232..........",
    "......44432442....14442....444..................",
    "......14444442.....24441..2442..................",
    ".......344444.......3443..2442..................",
    "........44442.......14442.4441..................",
    "........1444.........24442444...................",
    ".........242..........2444443...................",
    ".......................344442...................",
    ".......................144441...................",
    "........................2444....................",
    "................................................",
    "................................................",
    "................................................",
    "................................................",
];

fn assert_close(sparkline: &SparklineInfo, size: (f64, f64), expected: &[&str]) {
    let image = bitmap(sparkline, size.0, size.1);
    assert_eq!(image.height() as usize, expected.len());
    let (mut ink, mut difference) = (0, 0);
    for (y, row) in expected.iter().enumerate() {
        for (x, shade) in row.chars().enumerate() {
            let shade: i32 = shade.to_digit(10).unwrap_or(0) as i32;
            let alpha = image.get_pixel(x as u32, y as u32).0[3];
            let ours: i32 = (i32::from(alpha) * 4 + 127) / 255;
            assert!((ours - shade).abs() <= 2, "{ours} for {shade} at {x}, {y}");
            ink += shade;
            difference += (ours - shade).abs();
        }
    }
    assert!(difference * 12 <= ink, "{difference} of {ink}");
}

#[test]
fn a_line_runs_between_the_middles_of_the_slots() {
    let thin = sparkline(SparklineKind::Line, &MIXED);
    assert_close(&thin, (51.0, 24.0), &THIN_LINE);
    let thick = SparklineInfo {
        line_weight_pt: 1.5,
        ..thin
    };
    assert_close(&thick, (48.0, 30.0), &THICK_LINE);
}

/// The flat line of issue #1261: the plot cuts off its upper half.
#[test]
fn a_flat_line_lies_at_the_upper_edge() {
    let image = bitmap(&sparkline(SparklineKind::Line, &[565.0; 12]), 42.0, 19.0);
    assert_eq!(image.dimensions(), (42, 18));
    let row = |y: u32| -> Vec<u8> {
        (2..5)
            .chain(36..39)
            .map(|x| image.get_pixel(x, y).0[3])
            .collect()
    };
    assert_eq!(row(4), [0, 128, 255, 255, 128, 0]);
    assert_eq!(row(3), [0; 6]);
    assert_eq!(row(5), [0; 6]);
}

#[test]
fn a_gap_parts_the_line_unless_it_is_joined() {
    let values: Vec<Option<f64>> = [Some(1.0), Some(1.0), None, Some(1.0), None, Some(1.0)].into();
    let mut line = SparklineInfo::line(values, SERIES);
    let ends = |line: &SparklineInfo| -> Vec<(u32, u32)> {
        runs_of(line, 65.0, 30.0)
            .iter()
            .map(|run| (run.0, run.1))
            .collect()
    };
    // A point between two gaps has nothing to be joined to.
    assert_eq!(ends(&line), [(6, 18)]);
    line.joins_gaps = true;
    assert_eq!(ends(&line), [(6, 58)]);
}

#[test]
fn markers_are_diamonds_over_the_line() {
    let marked = |line_weight_pt: f64| {
        let line = SparklineInfo {
            point_colors: vec![None, None, Some(MARK)],
            line_weight_pt,
            ..sparkline(SparklineKind::Line, &MIXED)
        };
        let image = bitmap(&line, 48.0, 60.0);
        let widths: Vec<usize> = (0..60)
            .map(|y| {
                (0..48)
                    .filter(|x| image.get_pixel(*x, y).0 == [255, 0, 0, 255])
                    .count()
            })
            .filter(|width| *width > 0)
            .collect();
        widths
    };
    assert_eq!(marked(0.75), [2, 4, 4, 2]);
    assert_eq!(marked(1.5), [2, 4, 6, 6, 4, 2]);
    assert_eq!(marked(2.25), [2, 4, 6, 8, 10, 10, 8, 6, 4, 2]);
}

#[test]
fn a_marked_column_takes_the_color_of_its_mark() {
    let columns = SparklineInfo {
        point_colors: vec![None, Some(MARK)],
        ..sparkline(SparklineKind::Column, &MIXED)
    };
    let image = bitmap(&columns, 48.0, 30.0);
    assert_eq!(image.get_pixel(4, 15).0, [0x37, 0x60, 0x92, 255]);
    assert_eq!(image.get_pixel(9, 20).0, [255, 0, 0, 255]);
    // The fill of the cell shows around the columns.
    assert_eq!(image.get_pixel(0, 0).0[3], 0);
}

#[test]
fn nothing_is_drawn_for_values_that_do_not_show() {
    let is_empty =
        |sparkline: &SparklineInfo, size: f64| Canvas::of(sparkline, size, size).is_none();
    assert!(is_empty(&sparkline(SparklineKind::Column, &[0.0; 3]), 30.0));
    assert!(is_empty(&sparkline(SparklineKind::Line, &[4.0]), 30.0));
    assert!(is_empty(&SparklineInfo::line(vec![None; 3], SERIES), 30.0));
    assert!(is_empty(&sparkline(SparklineKind::Column, &MIXED), 5.0));
}
