//! Each expected edge is one that an export of Excel for Mac 16.118 prints, in
//! points from the left edge of the cell.

use super::*;
use crate::ir::{Color, DataBarAxis};

const BLUE: Color = Color {
    r: 0x63,
    g: 0x8E,
    b: 0xC6,
};

fn bar(fill_pct: f64) -> DataBarInfo {
    DataBarInfo::new(BLUE, fill_pct)
}

/// A bar beside an axis; a negative length runs back from it.
fn beside_axis(position_pct: f64, fill_pct: f64) -> DataBarInfo {
    DataBarInfo {
        is_reversed: fill_pct < 0.0,
        axis: Some(DataBarAxis {
            position_pct,
            color: Some(Color::black()),
        }),
        ..bar(fill_pct.abs())
    }
}

#[test]
fn a_bar_takes_whole_points_of_the_track() {
    let edges = |fill_pct: f64, width: f64| extent(&bar(fill_pct), width).bar;
    assert_eq!(edges(100.0, 60.0), Some((2.0, 59.0)));
    assert_eq!(edges(200.0 / 7.0, 42.0), Some((2.0, 13.0)));
    assert_eq!(edges(400.0 / 7.0, 138.0), Some((2.0, 79.0)));
    assert_eq!(edges(0.0, 60.0), None);
    let from_the_far_edge = DataBarInfo {
        is_reversed: true,
        ..bar(300.0 / 7.0)
    };
    assert_eq!(extent(&from_the_far_edge, 60.0).bar, Some((35.0, 59.0)));
}

/// The values -7, -3, 1, 4 and 13 in one range.
#[test]
fn negative_bars_run_back_from_the_axis() {
    let layout = |value: f64, width: f64| extent(&beside_axis(35.0, value * 5.0), width);
    let at = |axis: f64, start: f64, end: f64| Extent {
        bar: Some((start, end)),
        axis: Some(axis),
    };
    assert_eq!(layout(-7.0, 60.0), at(21.0, 2.0, 21.0));
    assert_eq!(layout(-3.0, 60.0), at(21.0, 12.0, 21.0));
    assert_eq!(layout(1.0, 60.0), at(21.0, 22.0, 25.0));
    assert_eq!(layout(13.0, 60.0), at(21.0, 22.0, 59.0));
    assert_eq!(layout(-7.0, 138.0), at(49.0, 2.0, 49.0));
    assert_eq!(layout(4.0, 138.0), at(49.0, 50.0, 77.0));
    assert_eq!(layout(13.0, 138.0), at(49.0, 50.0, 137.0));
    assert_eq!(
        layout(0.0, 60.0),
        Extent {
            bar: None,
            axis: Some(21.0)
        }
    );
}

#[test]
fn a_bar_to_the_left_is_the_mirror_image() {
    let layout = |value: f64| {
        extent(
            &DataBarInfo {
                is_right_to_left: true,
                ..beside_axis(35.0, value * 5.0)
            },
            60.0,
        )
    };
    let at = |start: f64, end: f64| Extent {
        bar: Some((start, end)),
        axis: Some(39.0),
    };
    assert_eq!(layout(-7.0), at(40.0, 59.0));
    assert_eq!(layout(-3.0), at(40.0, 49.0));
    assert_eq!(layout(1.0), at(36.0, 39.0));
    assert_eq!(layout(13.0), at(2.0, 39.0));
}

fn markup(bar: &DataBarInfo) -> String {
    let mut out = String::new();
    write_data_bar(&mut out, bar, Insets::default(), Some(60.0), Some(15.0));
    out
}

#[test]
fn a_gradient_is_strong_where_the_bar_starts() {
    let forward: &str = "rgb(99, 142, 198), rgb(99, 142, 198).lighten(83%)";
    let backward: &str = "rgb(99, 142, 198).lighten(83%), rgb(99, 142, 198),";
    assert!(markup(&beside_axis(35.0, 20.0)).contains(forward));
    assert!(markup(&beside_axis(35.0, -20.0)).contains(backward));
    let to_the_left = |fill_pct: f64| DataBarInfo {
        is_right_to_left: true,
        ..beside_axis(35.0, fill_pct)
    };
    assert!(markup(&to_the_left(20.0)).contains(backward));
    assert!(markup(&to_the_left(-20.0)).contains(forward));
    let solid = DataBarInfo {
        is_gradient: false,
        ..bar(50.0)
    };
    assert!(markup(&solid).contains("fill: rgb(99, 142, 198)"));
    assert!(!markup(&solid).contains("gradient"));
}

#[test]
fn the_axis_runs_the_height_of_the_row_and_the_outline_stays_inside() {
    let source: String = markup(&DataBarInfo {
        border_color: Some(Color::new(1, 2, 3)),
        ..beside_axis(35.0, 20.0)
    });
    assert!(source.contains("dx: 21.5pt, line(angle: 90deg, length: 15pt"));
    assert!(source.contains("height: 11pt"));
    assert!(
        source.contains("rect(width: 100% - 1pt, height: 100% - 1pt, stroke: 1pt + rgb(1, 2, 3))")
    );
    let without_color = DataBarInfo {
        axis: Some(DataBarAxis {
            position_pct: 35.0,
            color: None,
        }),
        ..bar(20.0)
    };
    assert!(!markup(&without_color).contains("line("));
    assert!(markup(&without_color).contains("dx: 22pt"));
}
