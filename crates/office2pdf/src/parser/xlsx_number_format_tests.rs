//! Cells through the parser: the text, ink, and layout their number format
//! gives them. The formatter itself is held to Excel's own output in
//! `number_format_tests.rs`.

use super::*;

const RED: Color = Color { r: 255, g: 0, b: 0 };

/// One row for each `(format code, cell content)`, in a wide column. The
/// content is what stands in `<c>` behind its attributes: `><v>5</v>` for a
/// number, ` t="b"><v>1</v>` for a boolean.
struct Rows<'a> {
    cells: &'a [(&'a str, &'a str)],
    column_width: f64,
    workbook_properties: &'a str,
    /// The attribute that says whether the entries apply their number format.
    applies: &'a str,
}

impl<'a> Rows<'a> {
    fn new(cells: &'a [(&'a str, &'a str)]) -> Self {
        Self {
            cells,
            column_width: 60.0,
            workbook_properties: "",
            applies: r#"applyNumberFormat="1""#,
        }
    }

    fn package(&self) -> Vec<u8> {
        let escape = |text: &str| {
            text.replace('&', "&amp;")
                .replace('<', "&lt;")
                .replace('>', "&gt;")
                .replace('"', "&quot;")
        };
        let mut formats = String::new();
        let mut xfs = String::new();
        let mut rows = String::new();
        for (index, (code, content)) in self.cells.iter().enumerate() {
            let id: usize = 164 + index;
            formats += &format!(r#"<numFmt numFmtId="{id}" formatCode="{}"/>"#, escape(code));
            xfs += &format!(
                r#"<xf numFmtId="{id}" fontId="0" fillId="0" borderId="0" xfId="0" {}/>"#,
                self.applies
            );
            rows += &format!(
                r#"<row r="{row}"><c r="A{row}" s="{style}"{content}</c></row>"#,
                row = index + 1,
                style = index + 1,
            );
        }
        let count: usize = self.cells.len();
        let main = r#"xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main""#;
        let styles = format!(
            r#"<styleSheet {main}><numFmts count="{count}">{formats}</numFmts><fonts count="1"><font><sz val="10"/><name val="Arial"/></font></fonts><fills count="1"><fill><patternFill patternType="none"/></fill></fills><borders count="1"><border/></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="{}"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>{xfs}</cellXfs></styleSheet>"#,
            count + 1
        );
        let sheet = format!(
            r#"<worksheet {main}><cols><col min="1" max="1" width="{}" customWidth="1"/></cols><sheetData>{rows}</sheetData></worksheet>"#,
            self.column_width
        );
        let workbook = format!(
            r#"<workbook {main} xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">{}<sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>"#,
            self.workbook_properties
        );
        let parts: [(&str, &str); 6] = [
            (
                "[Content_Types].xml",
                r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>"#,
            ),
            (
                "_rels/.rels",
                r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>"#,
            ),
            ("xl/workbook.xml", &workbook),
            (
                "xl/_rels/workbook.xml.rels",
                r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>"#,
            ),
            ("xl/styles.xml", &styles),
            ("xl/worksheets/sheet1.xml", &sheet),
        ];
        let mut zip = zip::ZipWriter::new(Cursor::new(Vec::new()));
        for (name, body) in parts {
            zip.start_file(name, zip::write::SimpleFileOptions::default())
                .unwrap();
            std::io::Write::write_all(&mut zip, body.as_bytes()).unwrap();
        }
        zip.finish().unwrap().into_inner()
    }

    /// The paragraph of each row, after both ways through the parser gave the
    /// same one. An empty cell gives `None`.
    fn paragraphs(&self) -> Vec<Option<Paragraph>> {
        let data: Vec<u8> = self.package();
        let options = ConvertOptions::default();
        let (whole, _) = XlsxParser.parse(&data, &options).unwrap();
        let (chunks, _) = XlsxParser.parse_streaming(&data, &options, 1000).unwrap();
        let read = |documents: &[Document]| -> Vec<Option<Paragraph>> {
            documents
                .iter()
                .flat_map(|document| &document.pages)
                .flat_map(|page| match page {
                    Page::Sheet(sheet) => &sheet.table.rows,
                    _ => unreachable!("a workbook prints sheets"),
                })
                .map(|row| match row.cells[0].content.first() {
                    Some(Block::Paragraph(paragraph)) => Some(paragraph.clone()),
                    _ => None,
                })
                .collect()
        };
        let whole: Vec<Option<Paragraph>> = read(&[whole]);
        let streamed: Vec<Option<Paragraph>> = read(&chunks);
        assert_eq!(format!("{whole:?}"), format!("{streamed:?}"));
        whole
    }

    fn texts(&self) -> Vec<String> {
        self.paragraphs()
            .iter()
            .map(|paragraph| {
                paragraph.as_ref().map_or_else(String::new, |paragraph| {
                    paragraph.runs.iter().map(|run| run.text.as_str()).collect()
                })
            })
            .collect()
    }
}

/// Assert the text that each `(format code, value)` prints.
fn assert_texts(rows: &[(&str, f64, &str)]) {
    let contents: Vec<String> = rows
        .iter()
        .map(|(_, value, _)| format!("><v>{value:?}</v>"))
        .collect();
    let cells: Vec<(&str, &str)> = rows
        .iter()
        .zip(&contents)
        .map(|((code, ..), content)| (*code, content.as_str()))
        .collect();
    let printed: Vec<String> = Rows::new(&cells).texts();
    let wrong: Vec<String> = rows
        .iter()
        .zip(printed)
        .filter(|((.., wanted), printed)| wanted != printed)
        .map(|((code, value, wanted), printed)| {
            format!("{code} of {value}: {printed:?}, Excel prints {wanted:?}")
        })
        .collect();
    assert!(wrong.is_empty(), "{}", wrong.join("\n"));
}

/// Issue #2542.
#[test]
fn scientific_formats_keep_their_exponent() {
    assert_texts(&[
        ("0.00E+00", 123456.789, "1.23E+05"),
        ("0.00E+00", 0.000123, "1.23E-04"),
        ("##0.0E+0", 123456.789, "123.5E+3"),
        ("0.000E+00", 0.000123456, "1.235E-04"),
        ("0.0E-0", 1234567.0, "1.2E6"),
    ]);
}

/// Issues #2545 and #2768.
#[test]
fn literals_between_the_digits_and_zero_padding_print() {
    assert_texts(&[
        ("000-00-0000", 123456789.0, "123-45-6789"),
        ("00000", 1234.0, "01234"),
        (r"00\ 00\ 00\ 00\ 00", 612345678.0, "06 12 34 56 78"),
        (
            "[<=9999999]###-####;(###) ###-####",
            5551234567.0,
            "(555) 123-4567",
        ),
        (r"#,##0.00\ [$USD]", 1234.5, "1,234.50 USD"),
        (
            "#,##0.000\" \"###\" \"###",
            1234567.891234,
            "1,234,567.891 234 ",
        ),
        (r"0.0%;\(0.0%\)", -0.5, "(50.0%)"),
        ("0", -0.4, "0"),
        ("##", 0.0, ""),
        ("0,00%", 12.3456, "1,235%"),
        ("#.##0", 1234.5, "1234.50"),
    ]);
}

/// Issue #2546.
#[test]
#[allow(clippy::approx_constant)] // one of the values that Excel printed
fn fractions_keep_to_the_places_of_their_denominator() {
    assert_texts(&[
        ("# ?/?", 3.3333333, "3 1/3"),
        // 14/99 is nearer, but Excel stops at the last step of the continued
        // fraction that has two places.
        ("# ??/??", 3.14159, "3  1/7"),
        ("# ??/??", 123.456, "123 26/57"),
        (r"#\ ?/?;[Red]\-#\ #/#####", -1.25, "-1 1/4"),
        // The space before it is a width beside the text.
        ("# ?/8", 0.5, "4/8"),
        ("# ? / ?", 3.75, "3 3 / 4"),
    ]);
}

/// Issue #2536: a million times the last day used to stop the conversion.
#[test]
fn a_date_outside_of_the_calendar_fills_its_cell() {
    let cells = [
        ("m/d/yy;@", "><v>1000000000</v>"),
        ("m/d/yy;@", "><v>2958466</v>"),
        ("yyyy", "><v>-5</v>"),
    ];
    let mut rows = Rows::new(&cells);
    rows.column_width = 10.0;
    for text in rows.texts() {
        assert!(
            text.len() > 5 && text.bytes().all(|byte| byte == b'#'),
            "{text:?}"
        );
    }
}

/// Issues #2551, #2552, #2554, #2555, and #2615.
#[test]
fn dates_and_times_follow_the_codes_of_excel() {
    assert_texts(&[
        ("m/d/yyyy", 0.0, "1/0/1900"),
        ("m/d/yyyy h:mm", 0.5, "1/0/1900 12:00"),
        ("h:mm AM/PM", 0.75, "6:00 PM"),
        ("h:mm A/P", 0.75, "6:00 P"),
        ("[h]:mm:ss", 1.51, "36:14:24"),
        ("[mm]:ss", 0.0625, "90:00"),
        ("mm:ss.0", 0.0012, "01:43.7"),
        ("hh:mm:ss.000", 0.5000123, "12:00:01.063"),
        ("h\"时\"mm\"分\"ss\"秒\"", 40258.545243, "13时05分09秒"),
        (r#"h"h"m"m""#, 40258.545243, "13h5m"),
        ("mm\"'\"ss", 40258.545243, "05'09"),
    ]);
}

/// Issues #2568, #2616, #2650, #2676, and #2697.
#[test]
fn codes_in_upper_case_of_other_languages_and_of_the_system_print() {
    assert_texts(&[
        ("GENERAL", 12.5, "12.5"),
        ("DD-MMM-YY", 45435.0, "23-May-24"),
        ("HH:MM", 0.75, "18:00"),
        ("aaaa", 45000.0, "Wednesday"),
        ("e", 45000.0, "2023"),
        ("[$-405]d mmmm yyyy", 45731.0, "15 březen 2025"),
        ("[$-405]mmm", 45731.0, "III"),
        (
            "[$-40E]yyyy. mmm d., dddd",
            45731.0,
            "2025. márc. 15., szombat",
        ),
        (r#"[$-411]ggge"年"m"月"d"日""#, 45300.0, "令和6年1月9日"),
        ("[DBNum1][$-804]General", 20304.0, "二万○三百○四"),
        ("[$-F800]yyyy", 40242.0, "Friday, March 5, 2010"),
        ("[$-F400]hh", 0.545243, "1:05:09 PM"),
    ]);
}

/// The section a condition selects names the ink as any other does.
#[test]
fn a_conditional_section_prints_in_its_colour() {
    let cells = [
        ("[>100][Red]0.00;0.00", "><v>200</v>"),
        ("[>100][Red]0.00;0.00", "><v>50</v>"),
    ];
    let inks: Vec<Option<Color>> = Rows::new(&cells)
        .paragraphs()
        .iter()
        .map(|paragraph| paragraph.as_ref().unwrap().runs[0].style.color)
        .collect();
    assert_eq!(inks[0], Some(RED));
    assert_ne!(inks[1], Some(RED));
}

/// The fourth section, or the one with `@`, formats text.
#[test]
fn text_takes_the_text_section() {
    let text = r#" t="inlineStr"><is><t>abc</t></is>"#;
    let cells = [
        (r#""x"@"#, text),
        (";;;", text),
        ("0.00", text),
        (r#"0;0;0;"y""#, text),
        (r#""x"@"#, r#" t="b"><v>1</v>"#),
    ];
    assert_eq!(Rows::new(&cells).texts(), ["xabc", "", "abc", "y", "xTRUE"]);
}

/// `*-` repeats its character over the free width of the column.
#[test]
fn a_visible_character_fills_the_column() {
    let cells = [(r#"0*-"end""#, "><v>5</v>")];
    let mut rows = Rows::new(&cells);
    rows.column_width = 12.0;
    let text: String = rows.texts().remove(0);
    let dashes: usize = text.bytes().filter(|byte| *byte == b'-').count();
    assert!(dashes > 5, "{text:?}");
    assert_eq!(text.replace('-', ""), "5end");
}

/// Text before and behind a fill stands at the two edges of the column, which
/// a line that spills over its neighbours has not.
#[test]
fn text_parted_by_a_fill_never_spills() {
    let cells = [
        (r#"0*-"end""#, "><v>5</v>"),
        (r#""a"* @"#, r#" t="inlineStr"><is><t>b</t></is>"#),
    ];
    for tenths in 100..130 {
        let mut rows = Rows::new(&cells);
        rows.column_width = f64::from(tenths) / 10.0;
        let (document, _) = XlsxParser
            .parse(&rows.package(), &ConvertOptions::default())
            .unwrap();
        let Page::Sheet(sheet) = &document.pages[0] else {
            unreachable!("a workbook prints sheets");
        };
        for row in &sheet.table.rows {
            assert_eq!(row.cells[0].spill_width, None, "{} wide", rows.column_width);
        }
    }
}

/// Issue #2558: a workbook of the first Excel for Mac counts from 1904.
#[test]
fn a_workbook_of_the_1904_system_counts_from_1904() {
    let cells = [
        ("d mmm yyyy", "><v>43538</v>"),
        ("yyyy-mm-dd", "><v>0</v>"),
        ("d mmm yyyy", "><v>-1</v>"),
        ("[h]:mm", "><v>-0.0625</v>"),
        ("#,##0", "><v>43538</v>"),
    ];
    let mut rows = Rows::new(&cells);
    rows.workbook_properties = r#"<workbookPr date1904="1"/>"#;
    assert_eq!(
        rows.texts(),
        [
            "15 Mar 2023",
            "1904-01-01",
            "-2 Jan 1904",
            "-1:30",
            "43,538"
        ]
    );
}

/// Issue #2549: a long number loses digits instead of running over the cells
/// beside it.
#[test]
fn a_general_number_stays_in_its_column() {
    let cells = [
        ("General", "><v>0.3333333333333333</v>"),
        ("General", "><v>0.30000000000000004</v>"),
        ("General", "><v>123456789012</v>"),
        ("General", "><v>1E-10</v>"),
    ];
    assert_eq!(
        Rows::new(&cells).texts(),
        ["0.333333333", "0.3", "1.23457E+11", "1E-10"]
    );
    let mut rows = Rows::new(&cells);
    rows.column_width = 6.0;
    let texts: Vec<String> = rows.texts();
    assert!(
        texts.iter().all(|text| text.len() <= 6) && texts[0].starts_with("0.3"),
        "{texts:?}"
    );
}

/// Issue #2590: a value without an alignment of its own stands where its type
/// puts it.
#[test]
fn booleans_and_errors_are_centred() {
    let cells = [
        ("General", r#" t="b"><v>1</v>"#),
        ("0.00", r#" t="b"><v>0</v>"#),
        ("General", r#" t="e"><v>#REF!</v>"#),
        ("General", r#" t="b"><f>1=1</f><v>1</v>"#),
        ("General", r#" t="e"><f>1/0</f><v>#DIV/0!</v>"#),
        ("General", r#" t="str"><f>"TRUE"</f><v>TRUE</v>"#),
        ("General", "><v>5</v>"),
        ("@", "><v>5</v>"),
    ];
    let alignments: Vec<Option<Alignment>> = Rows::new(&cells)
        .paragraphs()
        .into_iter()
        .map(|paragraph| paragraph.unwrap().style.alignment)
        .collect();
    let centre = Some(Alignment::Center);
    assert_eq!(
        alignments,
        [
            centre,
            centre,
            centre,
            centre,
            centre,
            None,
            Some(Alignment::Right),
            None
        ]
    );
}

/// They never reach into the next column either.
#[test]
fn booleans_and_errors_that_are_too_wide_turn_into_hashes() {
    let cells = [
        ("General", r#" t="b"><v>0</v>"#),
        ("General", r#" t="e"><v>#DIV/0!</v>"#),
        ("@", "><v>12345678</v>"),
    ];
    let mut rows = Rows::new(&cells);
    rows.column_width = 3.0;
    for text in rows.texts() {
        assert!(text.bytes().all(|byte| byte == b'#'), "{text:?}");
    }
}

/// Issue #2556: Excel prints a cell under its own number format whatever the
/// entry says about applying it.
#[test]
fn a_format_that_is_not_applied_prints() {
    for applies in [r#"applyNumberFormat="0""#, r#"applyNumberFormat="1""#, ""] {
        let cells = [("0", "><v>1.1</v>"), ("0.0%", "><v>0.5</v>")];
        let mut rows = Rows::new(&cells);
        rows.applies = applies;
        assert_eq!(rows.texts(), ["1", "50.0%"], "{applies:?}");
    }
}
