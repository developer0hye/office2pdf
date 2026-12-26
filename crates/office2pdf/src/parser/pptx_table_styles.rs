use super::table_lines::{
    CellLines, RegionArea, StatedLine, apply_table_lines, grid_column_count, unstyled_line,
};
use super::*;

// ── Table style data structures ─────────────────────────────────────────

/// The lines a table style region states: `left`, `right`, `top` and `bottom` are the
/// outline of all the cells it covers, `inside_h` and `inside_v` stand between them.
#[derive(Debug, Clone, Default)]
pub(super) struct RegionBorders {
    pub(super) left: StatedLine,
    pub(super) right: StatedLine,
    pub(super) top: StatedLine,
    pub(super) bottom: StatedLine,
    pub(super) inside_h: StatedLine,
    pub(super) inside_v: StatedLine,
}

/// Styling for a table cell region (e.g., firstRow, band1H, wholeTbl).
#[derive(Debug, Clone, Default)]
pub(super) struct TableCellRegionStyle {
    pub(super) fill: Option<Color>,
    pub(super) fill_alpha: Option<f64>,
    pub(super) text_font_family: Option<String>,
    pub(super) text_color: Option<Color>,
    pub(super) text_bold: Option<bool>,
    pub(super) borders: RegionBorders,
}

/// Parsed definition of a single `<a:tblStyle>` element.
#[derive(Debug, Clone, Default)]
pub(super) struct PptxTableStyleDef {
    pub(super) whole_table: Option<TableCellRegionStyle>,
    pub(super) band1_h: Option<TableCellRegionStyle>,
    pub(super) band2_h: Option<TableCellRegionStyle>,
    pub(super) band1_v: Option<TableCellRegionStyle>,
    pub(super) band2_v: Option<TableCellRegionStyle>,
    pub(super) first_row: Option<TableCellRegionStyle>,
    pub(super) last_row: Option<TableCellRegionStyle>,
    pub(super) first_col: Option<TableCellRegionStyle>,
    pub(super) last_col: Option<TableCellRegionStyle>,
}

/// Map from style ID (GUID string) to parsed table style definition.
pub(super) type TableStyleMap = HashMap<String, PptxTableStyleDef>;

/// Attributes from `<a:tblPr>` that control which style regions are active.
#[derive(Debug, Clone, Default)]
pub(super) struct PptxTableProps {
    pub(super) style_id: Option<String>,
    pub(super) first_row: bool,
    pub(super) last_row: bool,
    pub(super) first_col: bool,
    pub(super) last_col: bool,
    pub(super) band_row: bool,
    pub(super) band_col: bool,
    /// Per-cell `<a:noFill/>` declarations, indexed by row and column.
    ///
    /// A cell-level no-fill is an explicit override just like a solid fill:
    /// PowerPoint still applies the table style's text and border properties,
    /// but does not let any region paint a background (#880).
    pub(super) no_fill_cells: Vec<Vec<bool>>,
    /// The lines each cell states for its own sides, indexed by row and column.
    pub(super) cell_lines: Vec<Vec<CellLines>>,
}

// ── Parsing ─────────────────────────────────────────────────────────────

/// Parse `ppt/tableStyles.xml` into a map of table style definitions.
pub(super) fn parse_table_styles_xml(
    xml: &str,
    theme: &ThemeData,
    color_map: &ColorMapData,
) -> TableStyleMap {
    let mut styles: TableStyleMap = HashMap::new();
    let mut reader = Reader::from_str(xml);

    let mut current_style_id: Option<String> = None;
    let mut current_def = PptxTableStyleDef::default();

    loop {
        match reader.read_event() {
            Ok(Event::Start(ref e)) => match e.local_name().as_ref() {
                b"tblStyle" => {
                    current_style_id = get_attr_str(e, b"styleId");
                    current_def = PptxTableStyleDef::default();
                }
                region if current_style_id.is_some() => {
                    let slot: &mut Option<TableCellRegionStyle> = match region {
                        b"wholeTbl" => &mut current_def.whole_table,
                        b"band1H" => &mut current_def.band1_h,
                        b"band2H" => &mut current_def.band2_h,
                        b"band1V" => &mut current_def.band1_v,
                        b"band2V" => &mut current_def.band2_v,
                        b"firstRow" => &mut current_def.first_row,
                        b"lastRow" => &mut current_def.last_row,
                        b"firstCol" => &mut current_def.first_col,
                        b"lastCol" => &mut current_def.last_col,
                        // TODO(corner cells `nwCell`, `neCell`, `swCell`, `seCell`):
                        // three of 458 presentations checked put a table in a style
                        // that declares them.
                        _ => continue,
                    };
                    *slot = Some(parse_region_style(&mut reader, region, theme, color_map));
                }
                _ => {}
            },
            Ok(Event::End(ref e)) if e.local_name().as_ref() == b"tblStyle" => {
                if let Some(id) = current_style_id.take() {
                    styles.insert(id, std::mem::take(&mut current_def));
                }
            }
            Ok(Event::Eof) => break,
            Err(_) => break,
            _ => {}
        }
    }

    styles
}

/// Parse a region element (e.g., `<a:firstRow>`) and extract fill, text color, and bold.
fn parse_region_style(
    reader: &mut Reader<&[u8]>,
    end_tag: &[u8],
    theme: &ThemeData,
    color_map: &ColorMapData,
) -> TableCellRegionStyle {
    let mut style = TableCellRegionStyle::default();
    let mut in_tc_style = false;
    let mut in_tc_tx_style = false;
    let mut in_fill = false;
    let mut in_solid_fill = false;
    let mut in_font_ref = false;
    let mut in_tc_bdr = false;
    let mut in_fill_ref = false;
    // `a:tcTxStyle` may carry both a `a:fontRef` (which has a color of its own)
    // and a direct color child. The direct child is the text color; the
    // fontRef's is only the color that travels with the font reference, so it
    // serves as a fallback. Kept apart rather than assigned in document order
    // because the schema does not pin which arrives first.
    let mut direct_text_color: Option<Color> = None;
    let mut font_ref_color: Option<Color> = None;
    // Which tcBdr side element we're inside, with the pending line width.
    let mut current_border_side: Option<(Vec<u8>, f64)> = None;

    loop {
        match reader.read_event() {
            Ok(Event::Start(ref e)) => match e.local_name().as_ref() {
                b"tcStyle" => in_tc_style = true,
                b"tcTxStyle" => {
                    in_tc_tx_style = true;
                    if let Some(bold) = get_attr_str(e, b"b") {
                        style.text_bold = Some(bold == "on");
                    }
                }
                b"tcBdr" if in_tc_style => in_tc_bdr = true,
                side @ (b"left" | b"right" | b"top" | b"bottom" | b"insideH" | b"insideV")
                    if in_tc_bdr =>
                {
                    current_border_side = Some((side.to_vec(), 1.0));
                }
                b"ln" if current_border_side.is_some() => {
                    if let Some((_, width)) = current_border_side.as_mut()
                        && let Some(w) = get_attr_str(e, b"w").and_then(|v| v.parse::<f64>().ok())
                    {
                        *width = w / 12700.0;
                    }
                }
                b"noFill" if current_border_side.is_some() => {
                    erase_region_border(&mut style.borders, &mut current_border_side);
                }
                // Reference 0 is DrawingML's "no line".
                b"lnRef" if get_attr_str(e, b"idx").as_deref() == Some("0") => {
                    erase_region_border(&mut style.borders, &mut current_border_side);
                }
                // Some built-in styles state the region fill as a reference into
                // the theme's `fillStyleLst`, with the child color supplying
                // the entry's `phClr`. The child color is taken as the fill
                // directly: the referenced entry is solid in the themes this
                // has been checked against, and a gradient entry could not be
                // represented anyway, since a region fill is a single `Color`.
                b"fillRef" if in_tc_style && !in_tc_bdr => in_fill_ref = true,
                // Likewise `a:lnRef` indexes the theme's `lnStyleLst` for the
                // border width. Without this the side keeps the 1.0 default —
                // twice the width in the audited fixture, whose first entry is
                // 6350 EMU (0.5pt).
                b"lnRef" => {
                    if let Some((_, width)) = current_border_side.as_mut()
                        && let Some(w) = theme_line_width_pt(e, theme)
                    {
                        *width = w;
                    }
                }
                b"fill" if in_tc_style && !in_tc_bdr => in_fill = true,
                b"solidFill" if in_fill || (in_tc_style && !in_tc_bdr) => in_solid_fill = true,
                b"fontRef" if in_tc_tx_style => {
                    in_font_ref = true;
                    style.text_font_family = table_style_font_ref(e, theme);
                }
                b"srgbClr" | b"schemeClr" | b"sysClr" if current_border_side.is_some() => {
                    let parsed: ParsedColor = parse_color_from_start(reader, e, theme, color_map);
                    if let (Some((side, width)), Some(color)) =
                        (current_border_side.as_ref(), parsed.color)
                    {
                        set_region_border(&mut style.borders, side, solid_line(*width, color));
                    }
                }
                b"srgbClr" | b"schemeClr" | b"sysClr" if in_solid_fill || in_fill_ref => {
                    let parsed: ParsedColor = parse_color_from_start(reader, e, theme, color_map);
                    style.fill = parsed.color;
                    style.fill_alpha = parsed.color.and(parsed.alpha);
                }
                b"srgbClr" | b"schemeClr" | b"sysClr" if in_font_ref => {
                    let parsed: ParsedColor = parse_color_from_start(reader, e, theme, color_map);
                    font_ref_color = parsed.color;
                }
                b"srgbClr" | b"schemeClr" | b"sysClr" if in_tc_tx_style => {
                    let parsed: ParsedColor = parse_color_from_start(reader, e, theme, color_map);
                    direct_text_color = parsed.color;
                }
                _ => {}
            },
            Ok(Event::Empty(ref e)) => match e.local_name().as_ref() {
                b"srgbClr" | b"schemeClr" | b"sysClr" if current_border_side.is_some() => {
                    let parsed: ParsedColor = parse_color_from_empty(e, theme, color_map);
                    if let (Some((side, width)), Some(color)) =
                        (current_border_side.as_ref(), parsed.color)
                    {
                        set_region_border(&mut style.borders, side, solid_line(*width, color));
                    }
                }
                b"srgbClr" | b"schemeClr" | b"sysClr" if in_solid_fill || in_fill_ref => {
                    let parsed: ParsedColor = parse_color_from_empty(e, theme, color_map);
                    style.fill = parsed.color;
                    style.fill_alpha = parsed.color.and(parsed.alpha);
                }
                b"srgbClr" | b"schemeClr" | b"sysClr" if in_font_ref => {
                    let parsed: ParsedColor = parse_color_from_empty(e, theme, color_map);
                    font_ref_color = parsed.color;
                }
                b"srgbClr" | b"schemeClr" | b"sysClr" if in_tc_tx_style => {
                    let parsed: ParsedColor = parse_color_from_empty(e, theme, color_map);
                    direct_text_color = parsed.color;
                }
                b"noFill" if current_border_side.is_some() => {
                    erase_region_border(&mut style.borders, &mut current_border_side);
                }
                // Reference 0 is DrawingML's "no line".
                b"lnRef" if get_attr_str(e, b"idx").as_deref() == Some("0") => {
                    erase_region_border(&mut style.borders, &mut current_border_side);
                }
                // A self-closing `a:lnRef` still sets the side's width.
                b"lnRef" => {
                    if let Some((_, width)) = current_border_side.as_mut()
                        && let Some(w) = theme_line_width_pt(e, theme)
                    {
                        *width = w;
                    }
                }
                b"tcTxStyle" => {
                    if let Some(bold) = get_attr_str(e, b"b") {
                        style.text_bold = Some(bold == "on");
                    }
                }
                b"fontRef" if in_tc_tx_style => {
                    style.text_font_family = table_style_font_ref(e, theme);
                }
                _ => {}
            },
            Ok(Event::End(ref e)) => {
                let local = e.local_name();
                if local.as_ref() == end_tag {
                    break;
                }
                match local.as_ref() {
                    b"tcStyle" => in_tc_style = false,
                    b"tcTxStyle" => in_tc_tx_style = false,
                    b"tcBdr" => in_tc_bdr = false,
                    b"left" | b"right" | b"top" | b"bottom" | b"insideH" | b"insideV"
                        if in_tc_bdr =>
                    {
                        current_border_side = None;
                    }
                    b"fill" => in_fill = false,
                    b"fillRef" => in_fill_ref = false,
                    b"solidFill" => in_solid_fill = false,
                    b"fontRef" => in_font_ref = false,
                    _ => {}
                }
            }
            Ok(Event::Eof) => break,
            Err(_) => break,
            _ => {}
        }
    }

    style.text_color = direct_text_color.or(font_ref_color);
    style
}

/// Resolve the theme font named by a table style's `a:fontRef`.
///
/// Table text styles use `major`/`minor` here rather than the `+mj-lt` and
/// `+mn-lt` placeholders used by run properties. Unknown values leave the
/// family unset so the table's normal minor-font fallback can decide later.
fn table_style_font_ref(element: &BytesStart<'_>, theme: &ThemeData) -> Option<String> {
    match get_attr_str(element, b"idx")?.trim() {
        "major" => theme.major_font.clone(),
        "minor" => theme.minor_font.clone(),
        _ => None,
    }
}

/// Width in points of the theme `lnStyleLst` entry an `<a:lnRef idx="N">`
/// names. `idx` is 1-based, matching how a shape outline's `lnRef` is resolved
/// in `pptx_slides.rs`. An out-of-range index gives `None` so the caller keeps
/// its default rather than inventing a width.
fn theme_line_width_pt(element: &BytesStart<'_>, theme: &ThemeData) -> Option<f64> {
    let index: usize = get_attr_str(element, b"idx")?.parse::<usize>().ok()?;
    let emu: i64 = theme.line_styles.get(index.checked_sub(1)?)?.width_emu;
    Some(emu as f64 / 12700.0)
}

fn solid_line(width: f64, color: Color) -> Option<BorderSide> {
    Some(BorderSide {
        width,
        color,
        ..unstyled_line()
    })
}

/// Record what a `tcBdr` side states; `None` is a side without a line.
fn set_region_border(borders: &mut RegionBorders, side: &[u8], line: Option<BorderSide>) {
    let stated: StatedLine = Some(line);
    match side {
        b"left" => borders.left = stated,
        b"right" => borders.right = stated,
        b"top" => borders.top = stated,
        b"bottom" => borders.bottom = stated,
        b"insideH" => borders.inside_h = stated,
        b"insideV" => borders.inside_v = stated,
        _ => {}
    }
}

/// Record that the side being read has no line; a colour that follows is not its line's.
fn erase_region_border(borders: &mut RegionBorders, side: &mut Option<(Vec<u8>, f64)>) {
    if let Some((side, _)) = side.take() {
        set_region_border(borders, &side, None);
    }
}

// ── Style application ───────────────────────────────────────────────────

/// The regions of a style that a table uses, in the order they paint: the later one wins
/// wherever two state the same property. Measured in PowerPoint for lines, fills and
/// text alike (issue #2974).
fn region_areas<'a>(
    def: &'a PptxTableStyleDef,
    props: &PptxTableProps,
    rows: usize,
    columns: usize,
) -> Vec<RegionArea<'a>> {
    let has_last_row: bool = props.last_row && rows > usize::from(props.first_row);
    let has_last_column: bool = props.last_col && columns > 0;
    // Special rows and columns are not counted in the bands.
    let band_rows = usize::from(props.first_row)..rows - usize::from(has_last_row);
    let band_columns = usize::from(props.first_col)..columns - usize::from(has_last_column);

    let mut areas: Vec<RegionArea<'a>> = Vec::new();
    let mut add = |style: &'a Option<TableCellRegionStyle>,
                   rows: std::ops::Range<usize>,
                   columns: std::ops::Range<usize>| {
        if let Some(style) = style {
            areas.push(RegionArea {
                style,
                rows,
                columns,
            });
        }
    };
    add(&def.whole_table, 0..rows, 0..columns);
    if props.band_row {
        for (offset, band) in [&def.band1_h, &def.band2_h].into_iter().enumerate() {
            for row in band_rows.clone().skip(offset).step_by(2) {
                add(band, row..row + 1, 0..columns);
            }
        }
    }
    if props.band_col {
        for (offset, band) in [&def.band1_v, &def.band2_v].into_iter().enumerate() {
            for column in band_columns.clone().skip(offset).step_by(2) {
                add(band, 0..rows, column..column + 1);
            }
        }
    }
    if has_last_column {
        add(&def.last_col, 0..rows, columns - 1..columns);
    }
    if props.first_col && columns > 0 {
        add(&def.first_col, 0..rows, 0..1);
    }
    if has_last_row {
        add(&def.last_row, rows - 1..rows, 0..columns);
    }
    if props.first_row && rows > 0 {
        add(&def.first_row, 0..1, 0..columns);
    }
    areas
}

/// Give the cells of `table` what its style states and they do not state themselves, and
/// the lines on their sides.
pub(super) fn apply_table_style(table: &mut Table, props: &PptxTableProps, styles: &TableStyleMap) {
    let style: Option<&PptxTableStyleDef> =
        styles.get(props.style_id.as_deref().unwrap_or(UNSTYLED_TABLE_STYLE_ID));
    // Its text colour is that of every table whose style states none.
    let unstyled: Option<&TableCellRegionStyle> = styles
        .get(UNSTYLED_TABLE_STYLE_ID)
        .and_then(|style| style.whole_table.as_ref());
    let areas: Vec<RegionArea<'_>> = style.map_or_else(Vec::new, |style| {
        region_areas(style, props, table.rows.len(), grid_column_count(table))
    });

    for (row_idx, row) in table.rows.iter_mut().enumerate() {
        for (col_idx, cell) in row.cells.iter_mut().enumerate() {
            let suppress_fill = props
                .no_fill_cells
                .get(row_idx)
                .and_then(|row| row.get(col_idx))
                .copied()
                .unwrap_or(false);
            // The regions compose property by property: only what is still unset is
            // filled, so the last region to paint goes first (issue #941).
            for area in areas.iter().rev() {
                if area.rows.contains(&row_idx) && area.columns.contains(&col_idx) {
                    apply_region_to_cell(cell, area.style, suppress_fill);
                }
            }
            if let Some(unstyled) = unstyled {
                apply_region_to_cell(cell, unstyled, suppress_fill);
            }
        }
    }

    // TODO(built-in styles that the file does not define): PowerPoint knows many more
    // than `add_builtin_table_styles`. A black grid would be wrong for them, and nothing
    // tells them apart from an ID that PowerPoint does not know either, which gets one.
    let base: Option<BorderSide> = style.is_some().then(unstyled_line);
    apply_table_lines(table, &areas, &props.cell_lines, base);
}

/// Apply a region style to a cell, respecting explicit cell-level overrides.
///
/// Every property is written only where the cell still has none, which carries
/// two precedences at once: the cell's own formatting beats the style, and
/// whichever region is applied *first* beats the ones applied after it, so the
/// call order of its caller is load-bearing (issue #941).
fn apply_region_to_cell(cell: &mut TableCell, region: &TableCellRegionStyle, suppress_fill: bool) {
    if !suppress_fill && cell.background.is_none() {
        cell.background = region.fill;
        cell.background_alpha = region.fill_alpha;
    }

    // Apply text properties to all runs that don't have explicit overrides.
    if region.text_font_family.is_some()
        || region.text_color.is_some()
        || region.text_bold.is_some()
    {
        for block in &mut cell.content {
            if let Block::Paragraph(paragraph) = block {
                for run in &mut paragraph.runs {
                    if region.text_font_family.is_some() && run.style.font_family.is_none() {
                        run.style.font_family = region.text_font_family.clone();
                    }
                    if region.text_color.is_some() && run.style.color.is_none() {
                        run.style.color = region.text_color;
                    }
                    if let Some(bold) = region.text_bold
                        && run.style.bold.is_none()
                    {
                        run.style.bold = Some(bold);
                    }
                }
            }
        }
    }
}

// ── Built-in table styles ───────────────────────────────────────────────

/// The style of a table that names none. No `styleId` is empty.
const UNSTYLED_TABLE_STYLE_ID: &str = "";

/// PowerPoint's built-in table styles are referenced by GUID and need no definition in
/// `ppt/tableStyles.xml`. Add those we know, unless the file defines them.
pub(super) fn add_builtin_table_styles(
    styles: &mut TableStyleMap,
    theme: &ThemeData,
    color_map: &ColorMapData,
) {
    // "Medium Style 2" and its accents.
    const MEDIUM_STYLE_2: [(&str, &str); 7] = [
        ("{073A0DAA-6AF3-43AB-8588-CEC1D06C72B9}", "dk1"),
        ("{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}", "accent1"),
        ("{21E4AEA4-8DFA-4A89-87EB-49C32662AFE0}", "accent2"),
        ("{F5AB1C69-6EDB-4FF4-983F-18BD219EF322}", "accent3"),
        ("{00A15C55-8517-42AA-B614-E9B94910E393}", "accent4"),
        ("{7DF18680-E054-41AD-8BC1-D1AEF772440D}", "accent5"),
        ("{93296810-A885-4BE3-A3E7-6D5BEEA58F35}", "accent6"),
    ];
    let mut definitions: Vec<(&str, String)> = MEDIUM_STYLE_2
        .into_iter()
        .map(|(id, accent)| (id, medium_style_2_xml(accent)))
        .collect();
    // "No Style, Table Grid" draws in the text colour, a table without a style in black.
    definitions.push((
        "{5940675A-B579-460E-94D1-54222C63F5DA}",
        region_xml(
            "wholeTbl",
            "tx1",
            "",
            &grid_xml(&line_xml("tx1", 12_700)),
            "",
        ),
    ));
    definitions.push((
        "{2D5ABB26-0587-4C30-8999-92F81FD0307C}",
        region_xml(
            "wholeTbl",
            "tx1",
            "",
            &grid_xml("<a:ln><a:noFill/></a:ln>"),
            "",
        ),
    ));
    definitions.push((
        UNSTYLED_TABLE_STYLE_ID,
        region_xml("wholeTbl", "tx1", "", "", ""),
    ));

    let missing: String = definitions
        .iter()
        .filter(|(id, _)| !styles.contains_key(*id))
        .map(|(id, regions)| format!(r#"<a:tblStyle styleId="{id}">{regions}</a:tblStyle>"#))
        .collect();
    styles.extend(parse_table_styles_xml(
        &format!("<a:tblStyleLst>{missing}</a:tblStyleLst>"),
        theme,
        color_map,
    ));
}

/// The family as PowerPoint writes it into `ppt/tableStyles.xml`, without the font
/// references and the empty `band2H` and `band2V`.
fn medium_style_2_xml(accent: &str) -> String {
    let line = |side: &str, width: u32| format!("<a:{side}>{}</a:{side}>", line_xml("lt1", width));
    let fill = |color: &str| format!("<a:fill><a:solidFill>{color}</a:solidFill></a:fill>");
    let accent_fill: String = fill(&format!(r#"<a:schemeClr val="{accent}"/>"#));
    let tint = |value: u32| {
        fill(&format!(
            r#"<a:schemeClr val="{accent}"><a:tint val="{value}"/></a:schemeClr>"#
        ))
    };
    let special =
        |name: &str, borders: &str| region_xml(name, "lt1", r#" b="on""#, borders, &accent_fill);
    [
        region_xml(
            "wholeTbl",
            "dk1",
            "",
            &grid_xml(&line_xml("lt1", 12_700)),
            &tint(20_000),
        ),
        format!(
            "<a:band1H><a:tcStyle>{}</a:tcStyle></a:band1H>",
            tint(40_000)
        ),
        format!(
            "<a:band1V><a:tcStyle>{}</a:tcStyle></a:band1V>",
            tint(40_000)
        ),
        special("lastCol", ""),
        special("firstCol", ""),
        special("lastRow", &line("top", 38_100)),
        special("firstRow", &line("bottom", 38_100)),
    ]
    .concat()
}

fn region_xml(name: &str, text_color: &str, bold: &str, borders: &str, fill: &str) -> String {
    format!(
        r#"<a:{name}><a:tcTxStyle{bold}><a:schemeClr val="{text_color}"/></a:tcTxStyle><a:tcStyle><a:tcBdr>{borders}</a:tcBdr>{fill}</a:tcStyle></a:{name}>"#
    )
}

fn line_xml(color: &str, width_emu: u32) -> String {
    format!(
        r#"<a:ln w="{width_emu}"><a:solidFill><a:schemeClr val="{color}"/></a:solidFill></a:ln>"#
    )
}

/// The same line on all sides of a table and between its cells.
fn grid_xml(line: &str) -> String {
    ["left", "right", "top", "bottom", "insideH", "insideV"]
        .map(|side| format!("<a:{side}>{line}</a:{side}>"))
        .concat()
}
