//! Shadings of runs, their patterns, and the white text on dark ones (issues #3074, #3075 and
//! #3076). The colours are those of an export of Word 16.118 for Mac.

use super::*;
use crate::ir::{FixedElementKind, HFInline, HeaderFooter, HeaderFooterShapeContent, TextStyle};

const FIXTURE: &[u8] = include_bytes!("../../../../tests/fixtures/docx/issue-3074-shadings.docx");

const W: &str = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const DARK: &str = r#"<w:shd w:val="clear" w:color="auto" w:fill="1F4E79"/>"#;
const LIGHT: &str = r#"<w:shd w:val="clear" w:color="auto" w:fill="FFF2CC"/>"#;

/// Text with the style that it is printed in.
type Piece = (String, TextStyle);

fn collect(blocks: &[Block], pieces: &mut Vec<Piece>) {
    let mut paragraph = |paragraph: &Paragraph| {
        if let Some(label) = &paragraph.style.numbering_label_style {
            pieces.push(("(label)".to_string(), (**label).clone()));
        }
        for run in &paragraph.runs {
            pieces.push((run.text.clone(), run.style.clone()));
        }
    };
    for block in blocks {
        match block {
            Block::Paragraph(content) => paragraph(content),
            Block::List(list) => list
                .items
                .iter()
                .flat_map(|item| &item.content)
                .for_each(&mut paragraph),
            _ => {}
        }
    }
    for block in blocks {
        match block {
            Block::Table(table) => collect_table(table, pieces),
            Block::FloatingTextBox(text_box) => collect(&text_box.content, pieces),
            Block::DrawingGroup(group) => {
                for element in &group.elements {
                    if let FixedElementKind::TextBox(text_box) = &element.kind {
                        collect(&text_box.content, pieces);
                    }
                }
            }
            _ => {}
        }
    }
}

fn collect_table(table: &Table, pieces: &mut Vec<Piece>) {
    for cell in table.rows.iter().flat_map(|row| &row.cells) {
        collect(&cell.content, pieces);
    }
}

fn flow_page(document: &Document) -> &FlowPage {
    match &document.pages[0] {
        Page::Flow(page) => page,
        _ => panic!("a flow page"),
    }
}

fn header_pieces(header: &HeaderFooter) -> Vec<Piece> {
    let mut pieces: Vec<Piece> = Vec::new();
    for element in header.paragraphs.iter().flat_map(|line| &line.elements) {
        match element {
            HFInline::Run(run) => pieces.push((run.text.clone(), run.style.clone())),
            HFInline::PageNumber(style) => pieces.push(("(page)".to_string(), style.clone())),
            _ => {}
        }
    }
    for shape in &header.shapes {
        match &shape.content {
            HeaderFooterShapeContent::Table(table) => collect_table(table, &mut pieces),
            HeaderFooterShapeContent::TextBox(text_box) => collect(&text_box.content, &mut pieces),
            _ => {}
        }
    }
    pieces
}

fn parse(data: &[u8]) -> Document {
    DocxParser
        .parse(data, &ConvertOptions::default())
        .unwrap()
        .0
}

fn hex(color: Option<Color>) -> String {
    color.map_or_else(
        || "none".to_string(),
        |color| format!("{:02X}{:02X}{:02X}", color.r, color.g, color.b),
    )
}

/// The style of the first text that starts with `text`.
#[track_caller]
fn style_of<'a>(pieces: &'a [Piece], text: &str) -> &'a TextStyle {
    pieces
        .iter()
        .find(|(piece, _)| piece.trim_start().starts_with(text))
        .map(|(_, style)| style)
        .unwrap_or_else(|| panic!("{text} is in the document: {pieces:?}"))
}

fn fixture_pieces() -> Vec<Piece> {
    let document: Document = parse(FIXTURE);
    let page: &FlowPage = flow_page(&document);
    let mut pieces: Vec<Piece> = header_pieces(page.header.as_ref().unwrap());
    collect(&page.content, &mut pieces);
    pieces
}

#[test]
fn automatic_text_is_white_where_word_prints_it_white() {
    let pieces: Vec<Piece> = fixture_pieces();
    for text in [
        "dark cell",
        "stated auto",
        "dark run",
        "yellow highlight",
        "underlined",
        "struck",
        // Word prints it black: its paragraph has a light shading, which cells do not show
        // yet (#3077).
        "light on dark",
        "gray 4A",
        "green 7F",
        "nested cell",
        "after it",
        "clear paragraph",
        "dark pattern",
        "Berth",
        "(label)",
        "numbered on a dark shading",
        "white on dark",
        "pct75",
        "pct90",
        "auto solid",
        "dark box",
    ] {
        assert_eq!(hex(style_of(&pieces, text).color), "FFFFFF", "{text}");
    }
    for text in [
        "light cell",
        "black highlight",
        "light run",
        // Shadings that Word paints and office2pdf does not yet: of paragraphs in cells
        // (#3077) and in headers. White text would be lost there.
        "dark paragraph",
        "dark on light",
        "Harbor office",
        "(page)",
        "gray 4B",
        "green 80",
        "light pattern",
        "Aurora",
        "this run states the automatic color",
        "yellow over green",
        "pct5",
        "pct62",
        "auto 25",
        "light paragraph",
        "nil",
    ] {
        assert_eq!(hex(style_of(&pieces, text).color), "none", "{text}");
    }
    for text in ["stated black", "black text"] {
        assert_eq!(hex(style_of(&pieces, text).color), "000000", "{text}");
    }
    assert_eq!(hex(style_of(&pieces, "The style is red").color), "C00000");
}

#[test]
fn runs_keep_their_shading_beside_their_highlight() {
    let pieces: Vec<Piece> = fixture_pieces();
    for (text, shading, highlight) in [
        ("shaded", "C6E0B4", "none"),
        ("large", "C6E0B4", "none"),
        ("yellow over green", "C6E0B4", "FFFF00"),
        ("half red", "FF7F7F", "none"),
        ("character style", "E7E6E6", "none"),
        ("green on yellow", "C6E0B4", "none"),
        ("no fill", "none", "none"),
        ("plain", "none", "none"),
    ] {
        let style: &TextStyle = style_of(&pieces, text);
        assert_eq!(hex(style.shading), shading, "{text}");
        assert_eq!(hex(style.highlight), highlight, "{text}");
    }
}

#[test]
fn a_highlight_covers_the_shading_of_its_run() {
    let source: String = crate::render::typst_gen::generate_typst(&parse(FIXTURE))
        .unwrap()
        .source;
    let box_of = |text: &str| -> &str {
        let end: usize = source.find(text).unwrap();
        let start: usize = source[..end].rfind("#highlight(").unwrap();
        &source[start..end]
    };
    assert!(
        box_of("half red").contains("rgb(255, 127, 127)"),
        "{}",
        box_of("half red")
    );
    let covered: &str = box_of("yellow over green");
    assert!(covered.contains("rgb(255, 255, 0)"), "{covered}");
}

fn document(body: &str, styles: &str, notes: &str) -> Document {
    let document =
        format!(r#"<w:document xmlns:w="{W}"><w:body>{body}<w:sectPr/></w:body></w:document>"#);
    let styles = format!(r#"<w:styles xmlns:w="{W}">{styles}</w:styles>"#);
    let notes = format!(r#"<w:footnotes xmlns:w="{W}">{notes}</w:footnotes>"#);
    parse(&build_docx_with_notes_xml(&document, &styles, &notes))
}

fn body_pieces(document: &Document) -> Vec<Piece> {
    let mut pieces: Vec<Piece> = Vec::new();
    collect(&flow_page(document).content, &mut pieces);
    pieces
}

/// A style's `auto` takes back the colour of the style that it is based on.
#[test]
fn an_automatic_color_takes_back_an_inherited_one() {
    let style = |id: &str, base: &str, color: &str| {
        format!(
            r#"<w:style w:type="paragraph" w:styleId="{id}"><w:name w:val="{id}"/>{base}<w:rPr><w:color w:val="{color}"/></w:rPr></w:style>"#
        )
    };
    let styles: String =
        style("Red", "", "C00000") + &style("Plain", r#"<w:basedOn w:val="Red"/>"#, "auto");
    let paragraph = |style: &str, shading: &str, color: &str, text: &str| {
        format!(
            r#"<w:p><w:pPr><w:pStyle w:val="{style}"/>{shading}</w:pPr><w:r><w:rPr>{color}</w:rPr><w:t>{text}</w:t></w:r></w:p>"#
        )
    };
    let auto = r#"<w:color w:val="auto"/>"#;
    let body: String = paragraph("Red", "", "", "red")
        + &paragraph("Red", "", auto, "run")
        + &paragraph("Red", DARK, auto, "white")
        + &paragraph("Plain", "", "", "style");
    let pieces: Vec<Piece> = body_pieces(&document(&body, &styles, ""));
    for (text, color) in [
        ("red", "C00000"),
        ("run", "none"),
        ("white", "FFFFFF"),
        ("style", "none"),
    ] {
        assert_eq!(hex(style_of(&pieces, text).color), color, "{text}");
    }
}

/// The text of the note of the first paragraph.
fn note_pieces(document: &Document) -> Vec<Piece> {
    let Block::Paragraph(paragraph) = &flow_page(document).content[0] else {
        panic!("a paragraph");
    };
    paragraph
        .runs
        .iter()
        .find_map(|run| run.footnote.as_ref())
        .unwrap()
        .content
        .iter()
        .map(|run| (run.text.clone(), run.style.clone()))
        .collect()
}

/// The text of a footnote is printed below the page's text, so the shading at its mark does
/// not count for it; its own run shading does.
#[test]
fn a_footnote_takes_its_own_shading_only() {
    let body = format!(
        r#"<w:p><w:pPr>{DARK}</w:pPr><w:r><w:t>anchor</w:t></w:r><w:r><w:footnoteReference w:id="2"/></w:r></w:p>"#
    );
    let note = |shading: &str, text: &str| {
        format!(r#"<w:r><w:rPr>{shading}</w:rPr><w:t>{text}</w:t></w:r>"#)
    };
    let notes = format!(
        r#"<w:footnote w:id="2"><w:p>{}{}{}</w:p></w:footnote>"#,
        note("", "plain"),
        note(LIGHT, "light"),
        note(DARK, "dark")
    );
    let document: Document = document(&body, "", &notes);
    assert_eq!(
        hex(style_of(&body_pieces(&document), "anchor").color),
        "FFFFFF"
    );
    let pieces: Vec<Piece> = note_pieces(&document);
    for (text, shading, color) in [
        ("plain", "none", "none"),
        ("light", "FFF2CC", "none"),
        ("dark", "1F4E79", "FFFFFF"),
    ] {
        let style: &TextStyle = style_of(&pieces, text);
        assert_eq!(hex(style.shading), shading, "{text}");
        assert_eq!(hex(style.color), color, "{text}");
    }
}

#[test]
fn an_automatic_color_in_a_note_takes_back_that_of_a_style() {
    let styles = r#"<w:style w:type="character" w:styleId="Red"><w:name w:val="Red"/><w:rPr><w:color w:val="C00000"/></w:rPr></w:style>"#;
    let body =
        r#"<w:p><w:r><w:t>anchor</w:t></w:r><w:r><w:footnoteReference w:id="2"/></w:r></w:p>"#;
    let note = |properties: &str, text: &str| {
        format!(r#"<w:r><w:rPr><w:rStyle w:val="Red"/>{properties}</w:rPr><w:t>{text}</w:t></w:r>"#)
    };
    let auto = r#"<w:color w:val="auto"/>"#;
    let notes = format!(
        r#"<w:footnote w:id="2"><w:p>{}{}{}</w:p></w:footnote>"#,
        note("", "red"),
        note(auto, "plain"),
        note(&format!("{auto}{DARK}"), "white")
    );
    let pieces: Vec<Piece> = note_pieces(&document(body, styles, &notes));
    for (text, color) in [("red", "C00000"), ("plain", "none"), ("white", "FFFFFF")] {
        assert_eq!(hex(style_of(&pieces, text).color), color, "{text}");
    }
}

/// Word prints the automatic text of a box in a header or footer white on a dark fill,
/// whether the box holds a table or not.
#[test]
fn a_dark_box_of_a_header_or_footer_makes_its_automatic_text_white() {
    use super::story_text_box_table_tests::{header, line, parse, run, table, text_box};

    let filled = |fill: &str, content: &str| {
        text_box(content, "t").replace(
            r#"<a:ln w="12700">"#,
            &format!(r#"<a:solidFill><a:srgbClr val="{fill}"/></a:solidFill><a:ln w="12700">"#),
        )
    };
    let red = r#"<w:r><w:rPr><w:color w:val="C00000"/></w:rPr><w:t>red</w:t></w:r>"#;
    for (fill, expected) in [("1F4E79", "FFFFFF"), ("FFF2CC", "none")] {
        for content in [
            line(&run("inside")) + &line(red),
            line(&run("inside")) + &line(red) + &table(&[&run("cell")]) + &line(&run("below")),
        ] {
            let story: String = line(&(run("letter head") + &filled(fill, &content)));
            let document: Document = parse(&story, &story);
            let footer: &HeaderFooter = flow_page(&document).footer.as_ref().unwrap();
            for pieces in [header_pieces(header(&document)), header_pieces(footer)] {
                assert_eq!(hex(style_of(&pieces, "letter head").color), "none");
                assert_eq!(hex(style_of(&pieces, "red").color), "C00000");
                let automatic = ["inside", "cell", "below"];
                let found: Vec<&Piece> = pieces
                    .iter()
                    .filter(|(text, _)| automatic.contains(&text.as_str()))
                    .collect();
                assert!(!found.is_empty());
                for (text, style) in found {
                    assert_eq!(hex(style.color), expected, "{text} on {fill}");
                }
            }
        }
    }
}
