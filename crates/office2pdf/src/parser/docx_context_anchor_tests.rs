use super::*;

#[test]
fn every_base_of_the_schema_names_a_frame() {
    use FrameAnchor::*;
    // `ST_RelFromH`, then the values only `ST_RelFromV` has.
    for (relative_from, frame) in [
        ("page", Page),
        ("margin", Margin),
        ("column", Text),
        ("character", Text),
        ("leftMargin", LeadingMargin),
        ("rightMargin", TrailingMargin),
        ("insideMargin", InsideMargin),
        ("outsideMargin", OutsideMargin),
        ("paragraph", Text),
        ("line", Text),
        ("topMargin", LeadingMargin),
        ("bottomMargin", TrailingMargin),
    ] {
        assert_eq!(frame_anchor(relative_from), frame, "{relative_from}");
    }
}

#[test]
fn every_alignment_of_the_schema_names_an_edge() {
    use FrameAlign::*;
    for (align, edge) in [
        ("left", Some(Start)),
        ("top", Some(Start)),
        ("center", Some(Center)),
        ("right", Some(End)),
        ("bottom", Some(End)),
        ("inside", Some(Inside)),
        ("outside", Some(Outside)),
        ("middle", None),
    ] {
        assert_eq!(frame_align(align), edge, "{align}");
    }
}

#[test]
fn inside_and_outside_change_sides_on_even_pages() {
    for (inside, outside, is_odd) in [
        (FrameAlign::Start, FrameAlign::End, true),
        (FrameAlign::End, FrameAlign::Start, false),
    ] {
        assert_eq!(FrameAlign::Inside.on_page(is_odd), inside);
        assert_eq!(FrameAlign::Outside.on_page(is_odd), outside);
        assert_eq!(FrameAlign::Center.on_page(is_odd), FrameAlign::Center);
    }
    for (inside, outside, is_odd) in [
        (
            FrameAnchor::LeadingMargin,
            FrameAnchor::TrailingMargin,
            true,
        ),
        (
            FrameAnchor::TrailingMargin,
            FrameAnchor::LeadingMargin,
            false,
        ),
    ] {
        assert_eq!(FrameAnchor::InsideMargin.on_page(is_odd), inside);
        assert_eq!(FrameAnchor::OutsideMargin.on_page(is_odd), outside);
        assert_eq!(FrameAnchor::Margin.on_page(is_odd), FrameAnchor::Margin);
    }
}
