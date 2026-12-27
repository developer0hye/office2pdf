use std::collections::HashMap;
use std::io::Read;

use super::{whole_number, with_plain_values, with_transitional_types};
use crate::ir::{Block, CellVerticalAlign, Color, Page, Table};
use crate::parser::docx_math::tests::{package, parse};
use crate::parser::{open_zip, replace_zip_parts};

/// The namespaces and relationship types of a Transitional package, and those of a Strict one.
const STRICT_NAMES: [(&str, &str); 2] = [
    (
        "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
        "http://purl.oclc.org/ooxml/wordprocessingml/main",
    ),
    (
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
        "http://purl.oclc.org/ooxml/officeDocument/relationships",
    ),
];

/// The package `data` with the first string of each pair replaced by the second one.
fn replaced(data: &[u8], pairs: &[(&str, &str)]) -> Vec<u8> {
    let mut archive = open_zip(data).unwrap();
    let mut parts: HashMap<String, Vec<u8>> = HashMap::new();
    for index in 0..archive.len() {
        let mut entry = archive.by_index(index).unwrap();
        let name: String = entry.name().unwrap().into_owned();
        if name.ends_with(".xml") || name.ends_with(".rels") {
            let mut xml = String::new();
            entry.read_to_string(&mut xml).unwrap();
            for (from, to) in pairs {
                xml = xml.replace(from, to);
            }
            parts.insert(name, xml.into_bytes());
        }
    }
    replace_zip_parts(&mut archive, &parts).unwrap()
}

fn typst(data: &[u8]) -> String {
    crate::render::typst_gen::generate_typst(&parse(data))
        .unwrap()
        .source
}

/// A page with everything that is found through a relationship: styles, numbering, a header
/// and a footer, a picture in the body and in the header, and a link.
fn package_of_many_parts() -> Vec<u8> {
    use docx_rs::*;

    let text = |text: &str| Run::new().add_text(text);
    // A bitmap of one pixel.
    let mut bitmap: [u8; 58] = [0; 58];
    bitmap[..2].copy_from_slice(b"BM");
    for (at, value) in [
        (2, 58),
        (10, 54),
        (14, 40),
        (18, 1),
        (22, 1),
        (26, 1),
        (28, 24),
    ] {
        bitmap[at] = value;
    }
    let picture = || Run::new().add_image(Pic::new(&bitmap).size(95_250, 95_250));
    let item = |words: &str| {
        Paragraph::new()
            .add_run(text(words))
            .numbering(NumberingId::new(1), IndentLevel::new(0))
    };
    let level = Level::new(
        0,
        Start::new(3),
        NumberFormat::new("upperRoman"),
        LevelText::new("%1)"),
        LevelJc::new("left"),
    );
    let styles = Styles::new()
        .default_fonts(RunFonts::new().ascii("Georgia").hi_ansi("Georgia"))
        .default_size(26)
        .add_style(
            Style::new("Caption", StyleType::Paragraph)
                .name("Caption")
                .bold()
                .size(18),
        );
    let header = Paragraph::new().add_run(text("Report header"));
    let footer = Paragraph::new().add_run(text("Report footer"));
    // The target is what the type of a relationship can be, too.
    let link = Hyperlink::new(
        "http://purl.oclc.org/ooxml/officeDocument/relationships/styles",
        HyperlinkType::External,
    );
    let docx = Docx::new()
        .styles(styles)
        .add_abstract_numbering(AbstractNumbering::new(0).add_level(level))
        .add_numbering(Numbering::new(1, 0))
        .header(Header::new().add_paragraph(header.add_run(picture())))
        .footer(Footer::new().add_paragraph(footer))
        .add_paragraph(item("First item"))
        .add_paragraph(item("Second item"))
        .add_paragraph(
            Paragraph::new()
                .style("Caption")
                .add_run(text("Figure "))
                .add_run(picture())
                .add_hyperlink(link.add_run(text("Schema"))),
        );
    let mut cursor = std::io::Cursor::new(Vec::new());
    docx.build().pack(&mut cursor).unwrap();
    cursor.into_inner()
}

#[test]
fn a_strict_package_reads_like_its_transitional_twin() {
    let package: Vec<u8> = package_of_many_parts();
    let expected: String = typst(&package);
    for needle in [
        "Georgia",
        "start: 3",
        "Report header",
        "Report footer",
        "officeDocument/relationships/styles",
    ] {
        assert!(expected.contains(needle), "{needle} is not in {expected}");
    }
    assert_eq!(expected.matches("image(").count(), 2, "{expected}");

    assert_eq!(typst(&replaced(&package, &STRICT_NAMES)), expected);
}

#[test]
fn only_the_types_of_relationships_are_renamed() {
    const STRICT: &str = "http://purl.oclc.org/ooxml/officeDocument/relationships";
    const TRANSITIONAL: &str =
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    let part = |types: &str| {
        format!(
            "\u{FEFF}<Relationships><Relationship Id=\"a\" Type=\"{types}/styles\" Target=\"styles.xml\"/>\
             <Relationship Type = '{types}/hyperlink' Id='b' Target='{STRICT}/styles'/></Relationships>"
        )
    };
    assert_eq!(
        with_transitional_types(&part(STRICT)),
        Some(part(TRANSITIONAL))
    );
    assert_eq!(with_transitional_types(&part(TRANSITIONAL)), None);
}

/// The font and the size of the text of this package are in the theme and the styles.
#[test]
fn the_text_of_a_strict_document_has_the_font_of_its_styles() {
    let source: String = typst(include_bytes!(
        "../../../../tests/fixtures/docx/libreoffice/tdf79272_strictDxa.docx"
    ));
    assert!(source.contains("Calibri"), "{source}");
    assert!(source.contains("size: 11pt"), "{source}");
}

/// The elements with lengths in a document, and below those in its other parts: `{n}` is a
/// length of n points, `{h:n}` one that is written in half-points.
const LENGTHS: &str = r#"
<w:p><w:pPr><w:spacing w:before="{20}" w:after="{15.5}" w:line="{12.95}" w:lineRule="auto"/><w:ind w:start="{36.5}" w:end="{72}" w:firstLine="{18.75}"/></w:pPr>
<w:r><w:rPr><w:spacing w:val="{3.5}"/><w:position w:val="{h:6}"/><w:kern w:val="{h:8}"/><w:sz w:val="{h:14.5}"/><w:szCs w:val="{h:14.5}"/><w:fitText w:val="{90.5}"/></w:rPr><w:t>72pt of 50%</w:t></w:r></w:p>
<w:p><w:pPr><w:tabs><w:tab w:val="start" w:pos="{100.5}"/><w:tab w:val="end" w:leader="dot" w:pos="{360}"/></w:tabs><w:ind w:start="{54}" w:hanging="{18.75}"/></w:pPr><w:r><w:t>one</w:t></w:r><w:r><w:tab/></w:r><w:r><w:t>two</w:t></w:r></w:p>
<w:tbl><w:tblPr><w:tblW w:w="{300.5}" w:type="dxa"/><w:tblCellSpacing w:w="{1.5}" w:type="dxa"/><w:tblInd w:w="{30.5}" w:type="dxa"/><w:tblCellMar><w:top w:w="{5.25}" w:type="dxa"/><w:left w:w="{12.5}" w:type="dxa"/><w:bottom w:w="{3}" w:type="dxa"/><w:right w:w="{6}" w:type="dxa"/></w:tblCellMar></w:tblPr>
<w:tblGrid><w:gridCol w:w="{100.25}"/><w:gridCol w:w="{200.25}"/></w:tblGrid>
<w:tr><w:trPr><w:wBefore w:w="{7.5}" w:type="dxa"/><w:wAfter w:w="{8.5}" w:type="dxa"/><w:trHeight w:val="{40.5}" w:hRule="exact"/></w:trPr>
<w:tc><w:tcPr><w:tcW w:w="{100.25}" w:type="dxa"/></w:tcPr><w:p/></w:tc>
<w:tc><w:tcPr><w:tcW w:w="{200.25}" w:type="dxa"/><w:tcMar><w:left w:w="{20.5}" w:type="dxa"/></w:tcMar></w:tcPr><w:p/></w:tc></w:tr></w:tbl>
<w:p><w:pPr><w:framePr w:w="{100.5}" w:h="{50}" w:hRule="exact" w:hSpace="{9}" w:wrap="around" w:vAnchor="page" w:hAnchor="page" w:x="{400.5}" w:y="{600}"/></w:pPr><w:r><w:t>frame</w:t></w:r></w:p>
<w:tbl><w:tblPr><w:tblpPr w:leftFromText="{9}" w:rightFromText="{9}" w:topFromText="{10}" w:bottomFromText="{10}" w:vertAnchor="page" w:horzAnchor="page" w:tblpX="{100.5}" w:tblpY="{600}"/><w:tblW w:w="{120}" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="{120}"/></w:tblGrid><w:tr><w:tc><w:p/></w:tc></w:tr></w:tbl>
<w:p><w:pPr><w:pStyle w:val="Item"/></w:pPr><w:r><w:t>item</w:t></w:r><w:r><w:tab/></w:r><w:r><w:t>stop</w:t></w:r></w:p>
<w:sectPr><w:headerReference w:type="default" r:id="header1"/><w:pgSz w:w="{500.5}" w:h="{720}"/><w:pgMar w:top="{80.5}" w:right="{50.5}" w:bottom="{72}" w:left="{60.75}" w:header="{20.5}" w:footer="{30}" w:gutter="{0}"/><w:lnNumType w:countBy="1" w:distance="{10.5}"/><w:cols w:num="2" w:space="{20.5}" w:equalWidth="0"><w:col w:w="{150.5}" w:space="{20.5}"/><w:col w:w="{200}"/></w:cols></w:sectPr>"#;
const HEADER: &str =
    r#"<w:p><w:pPr><w:spacing w:after="{4.5}"/></w:pPr><w:r><w:t>Header</w:t></w:r></w:p>"#;
const SETTINGS: &str = r#"<w:defaultTabStop w:val="{50.5}"/>"#;
const STYLES: &str = r#"<w:docDefaults><w:rPrDefault><w:rPr><w:sz w:val="{h:10.5}"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:after="{8.5}"/></w:pPr></w:pPrDefault></w:docDefaults><w:style w:type="paragraph" w:styleId="Item"><w:name w:val="Item"/><w:pPr><w:numPr><w:numId w:val="1"/></w:numPr><w:spacing w:after="{6.5}"/></w:pPr></w:style>"#;
const NUMBERING: &str = r#"<w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/><w:pPr><w:ind w:start="{40.5}" w:hanging="{20.25}"/></w:pPr></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>"#;

/// `template` with each length as `written` gives it from its points and whether it is one in
/// half-points.
fn filled(template: &str, written: &dyn Fn(f64, bool) -> String) -> String {
    let mut pieces = template.split(['{', '}']);
    let mut filled: String = pieces.next().unwrap_or_default().to_string();
    while let (Some(length), Some(text)) = (pieces.next(), pieces.next()) {
        let half_points: Option<&str> = length.strip_prefix("h:");
        let points: f64 = half_points.unwrap_or(length).parse().unwrap();
        filled += &written(points, half_points.is_some());
        filled += text;
    }
    filled
}

/// `length` points as Transitional packages have them.
fn whole(length: f64, half_points: bool) -> String {
    format!("{}", length * if half_points { 2.0 } else { 20.0 })
}

#[test]
fn a_length_with_a_unit_is_what_it_is_in_twips_or_half_points() {
    for (unit, points) in [
        ("pt", 1.0),
        ("in", 72.0),
        ("cm", 72.0 / 2.54),
        ("mm", 72.0 / 25.4),
        ("pc", 12.0),
        ("pi", 12.0),
    ] {
        let written = |length: f64, _: bool| format!("{:.9}{unit}", length / points);
        for part in [LENGTHS, HEADER, SETTINGS, STYLES, NUMBERING] {
            assert_eq!(
                with_plain_values(&filled(part, &written)),
                Some(filled(part, &whole)),
                "{unit}"
            );
        }
    }
}

#[test]
fn every_part_can_have_lengths_with_a_unit() {
    let document = |written: &dyn Fn(f64, bool) -> String| {
        let [header, settings, styles, numbering] =
            [HEADER, SETTINGS, STYLES, NUMBERING].map(|part| filled(part, written));
        typst(&package(
            &filled(LENGTHS, written),
            &[
                ("header1", "header", "w:hdr", &header),
                ("settings", "settings", "w:settings", &settings),
                ("styles", "styles", "w:styles", &styles),
                ("numbering", "numbering", "w:numbering", &numbering),
            ],
        ))
    };
    let expected: String = document(&whole);
    assert_eq!(document(&|length, _| format!("{length}pt")), expected);
    // docx-rs refused the whole document for a page in inches.
    assert_eq!(
        document(&|length, _| format!("{:.9}in", length / 72.0)),
        expected
    );
}

/// Measured in Word 16.118 for Mac: 40 columns of 10.045pt or of 200.9 twips are as wide as
/// 40 columns of 200 twips, and text of 10.4pt is as large as text of 10pt.
#[test]
fn what_is_left_of_a_unit_is_cut_off() {
    for (value, twips) in [
        ("10.045pt", Some(200)),
        ("-10.045pt", Some(-200)),
        ("200.9", Some(200)),
        ("5.08cm", Some(2880)),
        ("50.8mm", Some(2880)),
        ("0.14in", Some(201)),
        ("12pc", Some(2880)),
        ("50%", Some(2500)),
        ("2880", None),
        ("auto", None),
        ("margin", None),
        ("12em", None),
        ("pt", None),
        ("", None),
    ] {
        assert_eq!(whole_number(value, 20.0), twips, "{value}");
    }
    assert_eq!(whole_number("10.4pt", 2.0), Some(20));
}

fn first_table(data: &[u8]) -> Table {
    let document = parse(data);
    let Page::Flow(page) = &document.pages[0] else {
        panic!("a DOCX section is a flow page");
    };
    let table = page.content.iter().find_map(|block| match block {
        Block::Table(table) => Some(table.clone()),
        _ => None,
    });
    table.expect("the document has a table")
}

/// docx-rs knows only whole numbers for the width of a cell. Any other took the shading, the
/// merge and the alignment of the cell with it.
#[test]
fn a_cell_keeps_its_properties_whatever_form_its_width_has() {
    for width in [
        r#"w:w="81.85pt" w:type="dxa""#,
        r#"w:w="1637.4" w:type="dxa""#,
        r#"w:w="50%" w:type="pct""#,
    ] {
        let cell = |merge: &str| {
            format!(
                r#"<w:tc><w:tcPr><w:tcW {width}/>{merge}<w:shd w:val="clear" w:color="auto" w:fill="5B9BD5"/><w:vAlign w:val="center"/></w:tcPr><w:p/></w:tc>"#
            )
        };
        let table: Table = first_table(&package(
            &format!(
                r#"<w:tbl><w:tblGrid><w:gridCol w:w="1637"/></w:tblGrid><w:tr>{}</w:tr><w:tr>{}</w:tr></w:tbl><w:p/>"#,
                cell(r#"<w:vMerge w:val="restart"/>"#),
                cell("<w:vMerge/>")
            ),
            &[],
        ));
        let cell = &table.rows[0].cells[0];
        assert_eq!(
            cell.background,
            Some(Color::new(0x5B, 0x9B, 0xD5)),
            "{width}"
        );
        assert_eq!(
            cell.vertical_align,
            Some(CellVerticalAlign::Center),
            "{width}"
        );
        assert_eq!(cell.row_span, 2, "{width}");
    }
}

/// What is no length of WordprocessingML stays as it is.
#[test]
fn values_that_are_no_lengths_stay() {
    let document = |spacing: &str| {
        format!(
            "\u{FEFF}<w:document><w:p><w:pPr><w:pStyle w:val=\"12pt\"/><w:spacing w:after=\"{spacing}\" w:line='240'/></w:pPr>\
             <w:r><w:rPr><w:w w:val=\"90%\"/></w:rPr><w:t w:x=\"1in\">a \"72pt\" &amp; \u{ac00}</w:t></w:r>\
             <a:tab pos=\"1in\"/><a:gridCol w=\"2cm\"/></w:p></w:document>"
        )
    };
    assert_eq!(with_plain_values(&document("8pt")), Some(document("160")));
    assert_eq!(with_plain_values(&document("160")), None);
}

/// A table with a colour and a margin for each edge, in the names `start` and `end`, and a
/// cell with its own.
fn edges(start: &str, end: &str, properties: &str) -> String {
    let edge = |name: &str, color: &str| {
        format!(r#"<w:{name} w:val="single" w:sz="8" w:space="0" w:color="{color}"></w:{name}>"#)
    };
    format!(
        concat!(
            r#"<w:tblPr>{properties}<w:tblW w:w="6000" w:type="dxa"/>"#,
            "<w:tblBorders>{red}{blue}</w:tblBorders><w:tblCellMar>",
            r#"<w:{start} w:w="600" w:type="dxa"/><w:{end} w:w="100" w:type="dxa"/>"#,
            "</w:tblCellMar></w:tblPr>",
            r#"<w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>"#,
            "<w:tr><w:tc><w:tcPr><w:tcBorders>{green}</w:tcBorders><w:tcMar>",
            r#"<w:{start} w:w="1000" w:type="dxa"/><w:{end} w:w="40" w:type="dxa"/>"#,
            "</w:tcMar></w:tcPr><w:p/></w:tc><w:tc><w:p/></w:tc></w:tr>",
        ),
        properties = properties,
        start = start,
        end = end,
        red = edge(start, "FF0000"),
        blue = edge(end, "0000FF"),
        green = edge(end, "00FF00"),
    )
}

/// Word prints `w:start` and `w:end` where it prints `w:left` and `w:right`, also in a table
/// from right to left.
#[test]
fn start_and_end_are_the_left_and_the_right_edge() {
    for properties in ["", "<w:bidiVisual/>"] {
        let document = |start: &str, end: &str| {
            let table: String = edges(start, end, properties);
            typst(&package(
                &format!(
                    r#"<w:tbl>{table}</w:tbl><w:p/><w:sectPr><w:headerReference w:type="default" r:id="header1"/></w:sectPr>"#
                ),
                &[(
                    "header1",
                    "header",
                    "w:hdr",
                    &format!("<w:tbl>{table}</w:tbl><w:p/>"),
                )],
            ))
        };
        let expected: String = document("left", "right");
        assert_eq!(expected.matches("0, 255, 0").count(), 2, "{expected}");
        assert_eq!(document("start", "end"), expected, "{properties}");
    }
}

/// The edges of a table style, which the table lays its own over.
#[test]
fn a_table_overrides_the_edges_of_its_style_by_either_name() {
    let table = |style: [&str; 2], own: [&str; 2]| {
        let edges = |[start, end]: [&str; 2], color: &str, twips: u32| {
            let [left, right] = [start, end].map(|name| {
                format!(r#"<w:{name} w:val="single" w:sz="8" w:space="0" w:color="{color}"/>"#)
            });
            let margins: String = [start, end]
                .map(|name| format!(r#"<w:{name} w:w="{twips}" w:type="dxa"/>"#))
                .concat();
            format!(
                "<w:tblBorders>{left}{right}</w:tblBorders><w:tblCellMar>{margins}</w:tblCellMar>"
            )
        };
        let styles: String = format!(
            r#"<w:style w:type="table" w:styleId="Grid"><w:name w:val="Grid"/><w:tblPr>{}</w:tblPr></w:style>"#,
            edges(style, "000000", 100)
        );
        typst(&package(
            &format!(
                r#"<w:tbl><w:tblPr><w:tblStyle w:val="Grid"/>{}</w:tblPr><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid><w:tr><w:tc><w:p/></w:tc></w:tr></w:tbl><w:p/>"#,
                edges(own, "AEAAAA", 400)
            ),
            &[("styles", "styles", "w:styles", &styles)],
        ))
    };
    let [plain, strict] = [["left", "right"], ["start", "end"]];
    let expected: String = table(plain, plain);
    assert!(expected.contains("174, 170, 170"), "{expected}");
    for (style, own) in [(plain, strict), (strict, plain), (strict, strict)] {
        assert_eq!(table(style, own), expected, "{style:?} {own:?}");
    }
}

/// Measured in Word 16.118 for Mac, in the compatibility modes 12, 14 and 15.
#[test]
fn an_edge_with_both_names_is_the_strict_one() {
    let part = |borders: &str| {
        format!(
            "<w:document><w:tblBorders>{borders}</w:tblBorders><w:left w:w=\"1\"/></w:document>"
        )
    };
    for both in [
        r#"<w:start w:sz="4"/><w:left w:sz="8"/><w:top/>"#,
        r#"<w:left w:sz="8"></w:left><w:start w:sz="4"/><w:top/>"#,
    ] {
        assert_eq!(
            with_plain_values(&part(both)),
            Some(part(r#"<w:left w:sz="4"/><w:top/>"#))
        );
    }
}

/// `w:start` is also the first number of a list, and `w:left` the edge of a paragraph.
#[test]
fn a_start_that_is_no_edge_stays() {
    let part = r#"<w:numbering><w:lvl><w:start w:val="3"/><w:pBdr><w:left w:sz="4"/></w:pBdr></w:lvl></w:numbering>"#;
    assert_eq!(with_plain_values(part), None);
}

/// Lengths, edges, shading and merged cells of the file that the issues were found with.
#[test]
fn the_tables_of_a_strict_document_read_as_stated() {
    let data: &[u8] =
        include_bytes!("../../../../tests/fixtures/docx/libreoffice/tdf79272_strictDxa.docx");
    let table: Table = first_table(data);
    let grey = Color::new(0xAE, 0xAA, 0xAA);
    let first = &table.rows[0].cells[0];
    let border = first.border.as_ref().expect("the cell has borders");
    assert_eq!(border.left.as_ref().map(|side| side.color), Some(grey));
    assert_eq!(first.background, Some(Color::new(0x5B, 0x9B, 0xD5)));
    let nested = table.rows[1].cells[1]
        .content
        .iter()
        .find_map(|block| match block {
            Block::Table(nested) => Some(nested),
            _ => None,
        });
    let nested: &Table = nested.expect("the cell holds a table");
    assert_eq!(nested.rows[0].cells[0].row_span, 3);
    assert_eq!(
        nested.rows[0].cells[0].background,
        Some(Color::new(0x9C, 0xC2, 0xE5))
    );
}
