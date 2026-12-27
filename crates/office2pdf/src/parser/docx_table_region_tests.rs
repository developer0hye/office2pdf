//! The conditional regions of table styles (issues #2263, #2264 and #2376), as measured in
//! Word 16.118 for Mac.

use super::*;

const W: &str = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const ALL_REGIONS: &str = r#"<w:tblLook w:val="01E0"/>"#;

/// Each fill has a name of one letter, and its colour is that letter.
fn fill(name: char) -> String {
    let byte: u32 = name.into();
    format!(r#"<w:shd w:val="clear" w:color="auto" w:fill="{byte:02X}{byte:02X}{byte:02X}"/>"#)
}

fn region(kind: &str, cell_properties: &str) -> String {
    format!(
        r#"<w:tblStylePr w:type="{kind}"><w:tblPr/><w:tcPr>{cell_properties}</w:tcPr></w:tblStylePr>"#
    )
}

fn style(id: &str, table_properties: &str, regions: &str) -> String {
    format!(
        r#"<w:style w:type="table" w:styleId="{id}"><w:name w:val="{id}"/>{table_properties}{regions}</w:style>"#
    )
}

fn bands(rows: usize, columns: usize) -> String {
    format!(
        r#"<w:tblPr><w:tblStyleRowBandSize w:val="{rows}"/><w:tblStyleColBandSize w:val="{columns}"/></w:tblPr>"#
    )
}

/// A table of the style `T`. `cell` gives the properties of the cell in a row and column.
struct Probe<'a> {
    styles: &'a str,
    look: &'a str,
    table_properties: &'a str,
    rows: usize,
    columns: usize,
    heading_rows: usize,
    cell: fn(usize, usize) -> &'static str,
}

impl Default for Probe<'_> {
    fn default() -> Self {
        Self {
            styles: "",
            look: ALL_REGIONS,
            table_properties: "",
            rows: 5,
            columns: 4,
            heading_rows: 0,
            cell: |_, _| "",
        }
    }
}

impl Probe<'_> {
    fn table(&self) -> Table {
        let rows: String = (0..self.rows)
            .map(|row| {
                let heading = if row < self.heading_rows {
                    "<w:trPr><w:tblHeader/></w:trPr>"
                } else {
                    ""
                };
                let cells: String = (0..self.columns)
                    .map(|column| {
                        let properties: &str = (self.cell)(row, column);
                        format!(
                            r#"<w:tc><w:tcPr><w:tcW w:w="1000" w:type="dxa"/>{properties}</w:tcPr><w:p/></w:tc>"#
                        )
                    })
                    .collect();
                format!("<w:tr>{heading}{cells}</w:tr>")
            })
            .collect();
        let grid: String = r#"<w:gridCol w:w="1000"/>"#.repeat(self.columns);
        let document = format!(
            r#"<w:document xmlns:w="{W}"><w:body><w:tbl><w:tblPr><w:tblStyle w:val="T"/>{}{}</w:tblPr><w:tblGrid>{grid}</w:tblGrid>{rows}</w:tbl><w:p/><w:sectPr/></w:body></w:document>"#,
            self.table_properties, self.look
        );
        let styles = format!(r#"<w:styles xmlns:w="{W}">{}</w:styles>"#, self.styles);
        let notes = format!(r#"<w:footnotes xmlns:w="{W}"/>"#);
        let data = build_docx_with_notes_xml(&document, &styles, &notes);
        let (doc, _warnings) = DocxParser.parse(&data, &ConvertOptions::default()).unwrap();
        first_table(&doc).clone()
    }

    /// The names of the fills, a word for each row.
    fn fills(&self) -> String {
        let rows: Vec<String> = self
            .table()
            .rows
            .iter()
            .map(|row| {
                row.cells
                    .iter()
                    .map(|cell| cell.background.map_or('.', |color| color.r.into()))
                    .collect()
            })
            .collect();
        rows.join(" ")
    }
}

/// The widths of the rules at the top, the bottom, the left and the right of a cell.
fn sides(table: &Table, row: usize, column: usize) -> [f64; 4] {
    let border = table.rows[row].cells[column]
        .border
        .clone()
        .unwrap_or_default();
    [border.top, border.bottom, border.left, border.right]
        .map(|side| side.map_or(0.0, |side| side.width))
}

/// Rules with a width for each side: 1pt at the top, then 2, 3, 4, 5 and 6pt.
const SIX_SIDES: &str = concat!(
    r#"<w:top w:val="single" w:sz="8" w:color="000000"/>"#,
    r#"<w:left w:val="single" w:sz="24" w:color="000000"/>"#,
    r#"<w:bottom w:val="single" w:sz="16" w:color="000000"/>"#,
    r#"<w:right w:val="single" w:sz="32" w:color="000000"/>"#,
    r#"<w:insideH w:val="single" w:sz="40" w:color="000000"/>"#,
    r#"<w:insideV w:val="single" w:sz="48" w:color="000000"/>"#,
);

fn cell_borders(sides: &str) -> String {
    format!("<w:tcBorders>{sides}</w:tcBorders>")
}

#[test]
fn stronger_regions_lie_over_weaker_ones() {
    let regions = [
        ("firstRow", 'R'),
        ("lastRow", 'r'),
        ("firstCol", 'C'),
        ("lastCol", 'c'),
        ("band1Horz", 'H'),
        ("band2Horz", 'h'),
        ("band1Vert", 'V'),
        ("band2Vert", 'v'),
        ("nwCell", 'A'),
        ("neCell", 'B'),
        ("swCell", 'D'),
        ("seCell", 'E'),
    ]
    .map(|(kind, name)| (kind, region(kind, &fill(name))));
    let of = |kinds: &[&str]| -> String {
        let regions: String = regions
            .iter()
            .filter(|(kind, _)| kinds.contains(kind))
            .map(|(_, xml)| xml.as_str())
            .collect();
        style("T", &bands(1, 1), &regions)
    };
    let sides = ["firstRow", "lastRow", "firstCol", "lastCol"];
    let fills = |kinds: &[&str], look: &str| {
        Probe {
            styles: &of(kinds),
            look,
            ..Probe::default()
        }
        .fills()
    };

    // A row lies over a column, and the vertical bands over the horizontal ones.
    assert_eq!(fills(&sides, ALL_REGIONS), "RRRR C..c C..c C..c rrrr");
    let banded = ["band1Horz", "band2Horz", "band1Vert", "band2Vert"];
    assert_eq!(
        fills(&banded, r#"<w:tblLook w:val="0000"/>"#),
        "VvVv VvVv VvVv VvVv VvVv"
    );
    // A corner needs both of its regions in the look.
    let corners = ["nwCell", "neCell", "swCell", "seCell"];
    assert_eq!(fills(&corners, ALL_REGIONS), "A..B .... .... .... D..E");
    assert_eq!(
        fills(&corners, r#"<w:tblLook w:val="0020"/>"#),
        ".... .... .... .... ...."
    );
}

#[test]
fn the_first_row_and_column_win_where_there_is_only_one() {
    let regions: String = [
        ("firstRow", 'R'),
        ("lastRow", 'r'),
        ("firstCol", 'C'),
        ("lastCol", 'c'),
    ]
    .map(|(kind, name)| region(kind, &fill(name)))
    .concat();
    let styles = style("T", "", &regions);
    let one_row = Probe {
        styles: &styles,
        rows: 1,
        ..Probe::default()
    };
    assert_eq!(one_row.fills(), "RRRR");
    let one_column = Probe {
        styles: &styles,
        columns: 1,
        ..Probe::default()
    };
    assert_eq!(one_column.fills(), "R C C C r");
}

#[test]
fn horizontal_bands_count_from_below_the_heading() {
    let band_regions = [
        region("band1Horz", &fill('H')),
        region("band2Horz", &fill('h')),
    ]
    .concat();
    let first_row = region("firstRow", &fill('R'));
    let last_row = region("lastRow", &fill('r'));
    let fills = |size: usize, more: &str, look: &str, heading_rows: usize| {
        Probe {
            styles: &style(
                "T",
                &bands(size, 0),
                &[band_regions.as_str(), more].concat(),
            ),
            look,
            rows: 6,
            columns: 1,
            heading_rows,
            ..Probe::default()
        }
        .fills()
    };
    let first = r#"<w:tblLook w:val="0420"/>"#;
    let last = r#"<w:tblLook w:val="0440"/>"#;
    let none = r#"<w:tblLook w:val="0400"/>"#;

    assert_eq!(fills(1, &first_row, first, 0), "R H h H h H");
    assert_eq!(fills(2, &first_row, first, 0), "R H H h h H");
    assert_eq!(fills(3, &first_row, first, 0), "R H H H h h");
    // The whole repeated heading is the first row.
    assert_eq!(fills(1, &first_row, first, 2), "R R H h H h");
    // The bands take the rows of a region that the style does not have.
    assert_eq!(fills(1, "", first, 2), "H h H h H h");
    let empty = r#"<w:tblStylePr w:type="firstRow"><w:tblPr/><w:tcPr/></w:tblStylePr>"#;
    assert_eq!(fills(1, empty, first, 0), "H h H h H h");
    // A region that is off: only a repeated heading keeps its rows to itself.
    assert_eq!(fills(1, &first_row, none, 0), "H h H h H h");
    assert_eq!(fills(1, &first_row, none, 2), "h h H h H h");
    // The bands end above the last row.
    assert_eq!(fills(2, &last_row, last, 0), "H H h h H r");
    // A style that states no size of its bands has none.
    assert_eq!(fills(0, &first_row, first, 0), "R . . . . .");
    let unsized_style = style("T", "", &band_regions);
    let unsized_bands = Probe {
        styles: &unsized_style,
        look: none,
        ..Probe::default()
    };
    assert_eq!(unsized_bands.fills(), ".... .... .... .... ....");
}

#[test]
fn vertical_bands_count_the_cells_of_a_row() {
    let regions = [
        region("band1Vert", &fill('V')),
        region("band2Vert", &fill('v')),
        region("firstCol", &fill('C')),
    ]
    .concat();
    let styles = style("T", &bands(0, 1), &regions);
    // The second cell of the second row covers two columns.
    let probe = |look| Probe {
        styles: &styles,
        look,
        rows: 2,
        columns: 4,
        cell: |row, column| match (row, column) {
            (1, 1) => r#"<w:gridSpan w:val="2"/>"#,
            _ => "",
        },
        ..Probe::default()
    };
    assert_eq!(probe(r#"<w:tblLook w:val="0200"/>"#).fills(), "VvVv VvVv");
    assert_eq!(probe(r#"<w:tblLook w:val="0280"/>"#).fills(), "CVvV CVvV");
}

#[test]
fn the_look_comes_from_the_attributes_then_from_the_bits() {
    let regions: String = [
        ("firstRow", 'R'),
        ("lastRow", 'r'),
        ("firstCol", 'C'),
        ("lastCol", 'c'),
        ("band1Horz", 'H'),
    ]
    .map(|(kind, name)| region(kind, &fill(name)))
    .concat();
    let styles = style("T", &bands(1, 1), &regions);
    let fills = |look: &str| {
        Probe {
            styles: &styles,
            look,
            columns: 3,
            rows: 4,
            ..Probe::default()
        }
        .fills()
    };
    // Without a look the first row, the first column and the horizontal bands are on.
    assert_eq!(fills(""), "RRR CHH C.. CHH");
    assert_eq!(fills(r#"<w:tblLook w:val="04A0"/>"#), "RRR CHH C.. CHH");
    assert_eq!(fills(r#"<w:tblLook w:val="0740"/>"#), "..c ..c ..c rrr");
    let against_the_bits = r#"<w:tblLook w:val="04A0" w:firstRow="0" w:lastRow="1" w:firstColumn="0" w:lastColumn="1" w:noHBand="1" w:noVBand="1"/>"#;
    assert_eq!(fills(against_the_bits), "..c ..c ..c rrr");
}

#[test]
fn regions_come_from_the_styles_below_too() {
    let base = style(
        "Base",
        &bands(2, 0),
        &[
            region("firstRow", &fill('R')),
            region("band1Horz", &fill('H')),
            region("band2Horz", &fill('h')),
        ]
        .concat(),
    );
    let derived = style(
        "T",
        r#"<w:basedOn w:val="Base"/>"#,
        &region("band2Horz", &fill('x')),
    );
    // A style that is based on itself in a circle ends the search.
    let circle = style("Loop", r#"<w:basedOn w:val="Loop"/>"#, "");
    let probe = Probe {
        styles: &[base, derived, circle].concat(),
        look: r#"<w:tblLook w:val="0420"/>"#,
        columns: 1,
        rows: 6,
        ..Probe::default()
    };
    assert_eq!(probe.fills(), "R H H x x H");
}

#[test]
fn a_region_draws_its_outer_sides_on_its_outline() {
    let borders = cell_borders(SIX_SIDES);
    let table = |kind: &str, look: &str| {
        Probe {
            styles: &style("T", &bands(2, 2), &region(kind, &borders)),
            look,
            ..Probe::default()
        }
        .table()
    };
    let first_row = table("firstRow", r#"<w:tblLook w:val="0620"/>"#);
    assert_eq!(sides(&first_row, 0, 0), [1.0, 2.0, 3.0, 6.0]);
    assert_eq!(sides(&first_row, 0, 1), [1.0, 2.0, 6.0, 6.0]);
    assert_eq!(sides(&first_row, 0, 3), [1.0, 2.0, 6.0, 4.0]);
    assert_eq!(sides(&first_row, 1, 0), [0.0; 4]);

    let first_column = table("firstCol", r#"<w:tblLook w:val="0680"/>"#);
    assert_eq!(sides(&first_column, 0, 0), [1.0, 5.0, 3.0, 4.0]);
    assert_eq!(sides(&first_column, 2, 0), [5.0, 5.0, 3.0, 4.0]);
    assert_eq!(sides(&first_column, 4, 0), [5.0, 2.0, 3.0, 4.0]);

    let band = table("band1Horz", r#"<w:tblLook w:val="0400"/>"#);
    assert_eq!(sides(&band, 0, 1), [1.0, 5.0, 6.0, 6.0]);
    assert_eq!(sides(&band, 1, 1), [5.0, 2.0, 6.0, 6.0]);
    assert_eq!(sides(&band, 4, 1), [1.0, 2.0, 6.0, 6.0]);

    let column_band = table("band2Vert", r#"<w:tblLook w:val="0200"/>"#);
    assert_eq!(sides(&column_band, 0, 2), [1.0, 5.0, 3.0, 6.0]);
    assert_eq!(sides(&column_band, 4, 3), [5.0, 2.0, 6.0, 4.0]);
    assert_eq!(sides(&column_band, 2, 1), [0.0; 4]);
}

#[test]
fn the_rules_of_a_region_outrank_those_of_the_table_itself() {
    let own = format!("<w:tblBorders>{SIX_SIDES}</w:tblBorders>");
    let bottom = cell_borders(r#"<w:bottom w:val="single" w:sz="64" w:color="000000"/>"#);
    let nothing = cell_borders(concat!(
        r#"<w:top w:val="nil"/><w:left w:val="nil"/>"#,
        r#"<w:bottom w:val="nil"/><w:insideV w:val="none"/>"#,
    ));
    let first_row = |borders: &str| {
        Probe {
            styles: &style("T", "", &region("firstRow", borders)),
            look: r#"<w:tblLook w:val="0620"/>"#,
            table_properties: &own,
            ..Probe::default()
        }
        .table()
    };
    let table = first_row(&bottom);
    assert_eq!(sides(&table, 0, 0), [1.0, 8.0, 3.0, 6.0]);
    assert_eq!(sides(&table, 1, 0), [5.0, 5.0, 3.0, 6.0]);
    let table = first_row(&nothing);
    assert_eq!(sides(&table, 0, 0), [0.0; 4]);
    assert_eq!(sides(&table, 0, 3), [0.0, 0.0, 0.0, 4.0]);
}

#[test]
fn a_merged_cell_ends_with_the_lower_side_of_its_last_row() {
    // The cell covers the rows 1 to 3 of the first column. Its first row states a rule that
    // Word does not draw.
    let cell = |row: usize, column: usize| match (row, column) {
        (1, 0) => concat!(
            r#"<w:vMerge w:val="restart"/><w:tcBorders>"#,
            r#"<w:bottom w:val="single" w:sz="64" w:color="000000"/></w:tcBorders>"#,
        ),
        (2, 0) => "<w:vMerge/>",
        (3, 0) => concat!(
            r#"<w:vMerge/><w:tcBorders>"#,
            r#"<w:bottom w:val="single" w:sz="72" w:color="000000"/></w:tcBorders>"#,
        ),
        _ => "",
    };
    let own = format!("<w:tblBorders>{SIX_SIDES}</w:tblBorders>");
    for styles in [style("T", "", ""), String::new()] {
        let table = Probe {
            styles: &styles,
            table_properties: &own,
            cell,
            ..Probe::default()
        }
        .table();
        assert_eq!(table.rows[1].cells[0].row_span, 3);
        assert_eq!(sides(&table, 1, 0), [5.0, 9.0, 3.0, 6.0]);
    }
}
