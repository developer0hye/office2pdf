use std::io::{Cursor, Write};

use super::*;
use crate::config::ConvertOptions;
use crate::ir::Color;
use crate::parser::Parser;
use crate::parser::docx::DocxParser;

const NAMESPACES: &str = r#"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape""#;

/// A package with the parts `(name, content type, root element, content)`
/// beside the main one, whose body is `body`.
pub(in crate::parser) fn package(body: &str, parts: &[(&str, &str, &str, &str)]) -> Vec<u8> {
    const WML: &str = "application/vnd.openxmlformats-officedocument.wordprocessingml";
    const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    let mut types = format!(
        r#"<Override PartName="/word/document.xml" ContentType="{WML}.document.main+xml"/>"#
    );
    let mut relationships = String::new();
    let mut files: Vec<(String, String)> = vec![(
        "word/document.xml".to_string(),
        format!("<w:document {NAMESPACES}><w:body>{body}</w:body></w:document>"),
    )];
    for (name, kind, root, content) in parts {
        types.push_str(&format!(
            r#"<Override PartName="/word/{name}.xml" ContentType="{WML}.{kind}+xml"/>"#
        ));
        relationships.push_str(&format!(
            r#"<Relationship Id="{name}" Type="{REL}/{kind}" Target="{name}.xml"/>"#
        ));
        files.push((
            format!("word/{name}.xml"),
            format!("<{root} {NAMESPACES}>{content}</{root}>"),
        ));
    }
    files.push((
        "[Content_Types].xml".to_string(),
        format!(
            r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>{types}</Types>"#
        ),
    ));
    files.push((
        "_rels/.rels".to_string(),
        format!(
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{REL}/officeDocument" Target="word/document.xml"/></Relationships>"#
        ),
    ));
    files.push((
        "word/_rels/document.xml.rels".to_string(),
        format!(
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">{relationships}</Relationships>"#
        ),
    ));
    let mut zip = zip::ZipWriter::new(Cursor::new(Vec::new()));
    for (name, xml) in files {
        zip.start_file(name, zip::write::SimpleFileOptions::default())
            .unwrap();
        zip.write_all(xml.as_bytes()).unwrap();
    }
    zip.finish().unwrap().into_inner()
}

pub(in crate::parser) fn parse(data: &[u8]) -> crate::ir::Document {
    DocxParser
        .parse(data, &ConvertOptions::default())
        .unwrap()
        .0
}

fn math(text: &str) -> String {
    format!("<m:oMath><m:r><m:t>{text}</m:t></m:r></m:oMath>")
}

fn math_para(equations: &str) -> String {
    format!("<m:oMathPara>{equations}</m:oMathPara>")
}

fn text(text: &str) -> String {
    format!(r#"<w:r><w:t xml:space="preserve">{text}</w:t></w:r>"#)
}

fn paragraph(properties: &str, content: &str) -> String {
    format!("<w:p><w:pPr>{properties}</w:pPr>{content}</w:p>")
}

/// What a line holds: `$x$` is an equation in the line and `$$x$$` a displayed
/// one, after the place that is stated for it.
fn describe(runs: &[Run]) -> String {
    runs.iter()
        .map(|run| match run_equation(run) {
            Some(equation) if equation.display => {
                let place: String = equation
                    .alignment
                    .map(|alignment| format!("{alignment:?}"))
                    .unwrap_or_default();
                format!("{place}$${}$$", equation.content)
            }
            Some(equation) => format!("${}$", equation.content),
            None => run.text.clone(),
        })
        .collect()
}

fn body_paragraphs(document: &crate::ir::Document) -> Vec<&Paragraph> {
    let Page::Flow(page) = &document.pages[0] else {
        panic!("a DOCX body is a flow page");
    };
    page.content
        .iter()
        .filter_map(|block| match block {
            Block::Paragraph(paragraph) => Some(paragraph),
            _ => None,
        })
        .collect()
}

const BREAK: &str = "<w:r><w:br/></w:r>";
const MATH_BREAK: &str = "<m:r><m:rPr><m:sty m:val=\"p\"/></m:rPr><w:br/></m:r>";

/// Native Word: an equation stands where the file has it. It is displayed when
/// nothing else is on its line, whether or not it is in an `m:oMathPara`.
#[test]
fn an_equation_stands_in_its_line() {
    let (x, y) = (math("x"), math("y"));
    let with_break: String = math("x").replace("</m:oMath>", &format!("{MATH_BREAK}</m:oMath>"));
    for (content, expected) in [
        (text("a ") + &x + &text(" b"), "a $x$ b"),
        (text("a ") + &math_para(&x) + &text(" b"), "a $x$ b"),
        (x.clone() + &text(" ") + &y, "$x$ $y$"),
        (x.clone(), "$$x$$"),
        (math_para(&x), "$$x$$"),
        (x.clone() + &y, "$$x y$$"),
        (math_para(&(x.clone() + &y)), "$$x y$$"),
        (
            format!("<w:r><w:tab/></w:r>{x}<w:r><w:tab/></w:r>{}", text("(1)")),
            "\t$x$\t(1)",
        ),
        (
            text("a") + BREAK + &math_para(&x) + BREAK + &text("b"),
            "a\nCenter$$x$$\nb",
        ),
        (x.clone() + BREAK + &y, "Center$$x$$\nCenter$$y$$"),
        (
            math_para(&(with_break.clone() + &y)),
            "Center$$x$$\nCenter$$y$$",
        ),
        (text("a ") + &with_break + &text("b"), "a $x$\nb"),
        (
            format!(r#"<w:ins w:id="1" w:author="a">{x}</w:ins>"#) + &text(" b"),
            "$x$ b",
        ),
        (
            format!(r#"<w:del w:id="1" w:author="a">{x}</w:del>"#) + &text(" b"),
            " b",
        ),
        (text("a") + "<m:oMath/>" + &math("") + &text("b"), "ab"),
    ] {
        let document = parse(&package(&paragraph("", &content), &[]));
        let paragraphs = body_paragraphs(&document);
        assert_eq!(paragraphs.len(), 1, "{expected}");
        assert_eq!(describe(&paragraphs[0].runs), expected);
    }
}

/// Native Word: the justification of the equation decides where it stands. The
/// paragraph's own and the indent of its first line do not count.
#[test]
fn a_displayed_equation_takes_its_own_justification() {
    let settings =
        |justification: &str| format!(r#"<m:mathPr><m:defJc m:val="{justification}"/></m:mathPr>"#);
    let justified = |justification: &str| {
        math_para(&format!(
            r#"<m:oMathParaPr><m:jc m:val="{justification}"/></m:oMathParaPr>{}"#,
            math("x")
        ))
    };
    for (content, default, expected) in [
        (math("x"), "centerGroup", Alignment::Center),
        (math("x"), "left", Alignment::Left),
        (justified("right"), "left", Alignment::Right),
        (justified("left"), "right", Alignment::Left),
        (justified("center"), "left", Alignment::Center),
        (justified("centerGroup"), "left", Alignment::Center),
    ] {
        let body = paragraph(
            r#"<w:ind w:left="720" w:firstLine="1440"/><w:jc w:val="right"/>"#,
            &content,
        );
        let settings = settings(default);
        let document = parse(&package(
            &body,
            &[("settings", "settings", "w:settings", &settings)],
        ));
        let paragraph = body_paragraphs(&document)[0];
        assert_eq!(paragraph.style.alignment, Some(expected), "{content}");
        assert_eq!(paragraph.style.indent_first_line, None);
        assert_eq!(paragraph.style.indent_left, Some(36.0));
    }
    // Beside text the paragraph keeps both.
    let body = paragraph(
        r#"<w:ind w:firstLine="1440"/><w:jc w:val="right"/>"#,
        &(text("a ") + &math("x")),
    );
    let document = parse(&package(&body, &[]));
    let paragraph = body_paragraphs(&document)[0];
    assert_eq!(paragraph.style.alignment, Some(Alignment::Right));
    assert_eq!(paragraph.style.indent_first_line, Some(72.0));
}

/// Every place for text can hold an equation, and none may show a mark.
#[test]
fn an_equation_stands_in_every_kind_of_text() {
    let line: String = text("a ") + &math("x=1") + &text(" b");
    let held: String = paragraph("", &line);
    let text_box = format!(
        r#"<w:r><w:drawing><wp:inline><wp:extent cx="1270000" cy="635000"/><wp:docPr id="1" name="Box"/><a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1270000" cy="635000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></wps:spPr><wps:txbx><w:txbxContent>{held}</w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>"#
    );
    let table = |cell: &str| {
        format!(
            r#"<w:tbl><w:tblPr><w:tblW w:w="3000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>{cell}</w:tc></w:tr></w:tbl>"#
        )
    };
    let numbered = r#"<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>"#;
    let numbering = r#"<w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>"#;
    let caption: String = r#"<w:r><w:t>Figure </w:t></w:r><w:fldSimple w:instr=" SEQ Figure "><w:r><w:t>1</w:t></w:r></w:fldSimple>"#.to_string() + &line;
    let section = |reference: &str| format!("<w:sectPr>{reference}</w:sectPr>");
    let story = |kind: &str| {
        section(&format!(
            r#"<w:{kind}Reference w:type="default" r:id="{kind}1"/>"#
        ))
    };
    let note = |kind: &str| {
        let style: String = kind.replacen(&kind[..1], &kind[..1].to_uppercase(), 1);
        format!(
            r#"<w:p><w:r><w:t>text</w:t></w:r><w:r><w:rPr><w:rStyle w:val="{style}Reference"/></w:rPr><w:{kind}Reference w:id="2"/></w:r></w:p>"#
        )
    };
    let noted = |kind: &str| format!(r#"<w:{kind} w:id="2">{held}</w:{kind}>"#);
    let (footnotes, endnotes) = (noted("footnote"), noted("endnote"));
    let in_table: String = table(&held);
    type Part<'a> = (&'a str, &'a str, &'a str, &'a str);
    let cases: Vec<(&str, String, Vec<Part>)> = vec![
        ("table", table(&held), vec![]),
        ("nested table", table(&(table(&held) + "<w:p/>")), vec![]),
        ("text box", paragraph("", &text_box), vec![]),
        ("caption", paragraph("", &caption), vec![]),
        (
            "link",
            paragraph(
                "",
                &format!(r#"<w:hyperlink w:anchor="t">{line}</w:hyperlink>"#),
            ),
            vec![],
        ),
        (
            "heading",
            paragraph(r#"<w:outlineLvl w:val="0"/>"#, &line),
            vec![],
        ),
        (
            "capitals",
            format!(
                r#"<w:p><w:r><w:rPr><w:smallCaps/></w:rPr><w:t>a</w:t></w:r>{}</w:p>"#,
                math("x=1")
            ),
            vec![],
        ),
        (
            "list",
            paragraph(numbered, &line),
            vec![("numbering", "numbering", "w:numbering", numbering)],
        ),
        (
            "header",
            held.clone() + &story("header"),
            vec![("header1", "header", "w:hdr", &held)],
        ),
        (
            "footer",
            held.clone() + &story("footer"),
            vec![("footer1", "footer", "w:ftr", &held)],
        ),
        (
            "header table",
            held.clone() + &story("header"),
            vec![("header1", "header", "w:hdr", &in_table)],
        ),
        (
            "footnote",
            note("footnote"),
            vec![("footnotes", "footnotes", "w:footnotes", &footnotes)],
        ),
        (
            "endnote",
            note("endnote"),
            vec![("endnotes", "endnotes", "w:endnotes", &endnotes)],
        ),
    ];
    for (place, body, parts) in cases {
        let ir: String = format!("{:?}", parse(&package(&body, &parts)));
        assert!(
            !ir.contains("fdd0") && !ir.contains("fdd1"),
            "{place}: {ir}"
        );
        // The main text of a document with a story holds the equation too.
        let expected: usize = if body.contains("sectPr") { 2 } else { 1 };
        assert_eq!(
            ir.matches(r#"MathEquation { content: "x=1", display: false"#)
                .count(),
            expected,
            "{place}: {ir}"
        );
    }
}

/// Native Word: the number of a list item is on the line of its equation.
#[test]
fn an_equation_after_a_list_number_is_not_displayed() {
    let numbered = r#"<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>"#;
    let numbering = r#"<w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>"#;
    let ir: String = format!(
        "{:?}",
        parse(&package(
            &paragraph(numbered, &math("x=1")),
            &[("numbering", "numbering", "w:numbering", numbering)],
        ))
    );
    assert!(ir.contains(r#"content: "x=1", display: false"#), "{ir}");
}

/// Native Word: a line of a header holds an equation as a line of the body does.
/// Beside a page number it is in the line.
#[test]
fn an_equation_alone_in_a_header_is_displayed() {
    let page = r#"<w:fldSimple w:instr=" PAGE "><w:r><w:t>1</w:t></w:r></w:fldSimple>"#;
    let left = math_para(&format!(
        r#"<m:oMathParaPr><m:jc m:val="left"/></m:oMathParaPr>{}"#,
        math("x")
    ));
    for (content, expected, alignment) in [
        (math("x"), "$$x$$", Some(Alignment::Center)),
        (left, "$$x$$", Some(Alignment::Left)),
        (text("a ") + &math("x"), "a $x$", None),
        (page.to_string() + &math("x"), "$x$", None),
    ] {
        let header: String = paragraph("", &content);
        let document = parse(&package(
            r#"<w:p/><w:sectPr><w:headerReference w:type="default" r:id="header1"/></w:sectPr>"#,
            &[("header1", "header", "w:hdr", &header)],
        ));
        let Page::Flow(page) = &document.pages[0] else {
            panic!("a DOCX body is a flow page");
        };
        let story = &page.header.as_ref().unwrap().paragraphs[0];
        let runs: Vec<Run> = story
            .elements
            .iter()
            .filter_map(|element| match element {
                HFInline::Run(run) => Some(run.clone()),
                _ => None,
            })
            .collect();
        assert_eq!(describe(&runs), expected);
        assert_eq!(story.style.alignment, alignment, "{expected}");
    }
}

/// The lines of an equation array are as large as the equation is.
#[test]
fn the_lines_of_an_array_take_the_size_of_the_equation() {
    let array = "<m:oMath><m:eqArr><m:e><m:r><m:t>x</m:t></m:r></m:e></m:eqArr></m:oMath>";
    for (content, style) in [
        (array.to_string(), "display(x)"),
        (text("a ") + array, "inline(x)"),
    ] {
        let document = parse(&package(&paragraph("", &content), &[]));
        let described: String = describe(&body_paragraphs(&document)[0].runs);
        assert!(described.contains(style), "{described}");
        assert!(!described.contains(ARRAY_LINE_STYLE), "{described}");
    }
}

/// Marking an equation changes nothing else in the part, and works with the
/// prefix the part declares.
#[test]
fn only_the_equations_of_a_part_are_marked() {
    let mark = |number: usize| format!("{MARK_OPEN}{number}{MARK_CLOSE}");
    for (xml, expected) in [
        (
            "\u{feff}<?xml version=\"1.0\"?>\n<w:body> <w:p a='1' >\u{ac00}&amp;<!-- c --><m:oMath><m:r><m:t>x&lt;5&#38;y</m:t></m:r></m:oMath><w:r/></w:p>\n</w:body>".to_string(),
            format!("\u{feff}<?xml version=\"1.0\"?>\n<w:body> <w:p a='1' >\u{ac00}&amp;<!-- c --><w:r><w:t>{}</w:t></w:r><w:r/></w:p>\n</w:body>", mark(0)),
        ),
        (
            "<body><p><oMath><r><t>x&lt;5&#38;y</t></r></oMath></p></body>".to_string(),
            format!("<body><p><r><t>{}</t></r></p></body>", mark(0)),
        ),
        // An equation may stand beside the paragraphs.
        (
            "<w:body><m:oMathPara><m:oMath><m:r><m:t>x&lt;5&#38;y</m:t></m:r></m:oMath></m:oMathPara></w:body>".to_string(),
            format!("<w:body><w:p><w:r><w:t>{}</w:t></w:r></w:p></w:body>", mark(0)),
        ),
    ] {
        let mut equations = Equations::default();
        assert_eq!(equations.mark_part(&xml).as_deref(), Some(expected.as_str()));
        assert_eq!(equations.0[0].content, r"x\<5\&y");
    }
    assert_eq!(Equations::default().mark_part("<w:p><m:oMath></w:p>"), None);
}

/// Text that looks like a mark does not take an equation that is not there.
#[test]
fn a_mark_without_an_equation_is_dropped() {
    let body = paragraph("", &(text("a\u{FDD0}7\u{FDD1}b\u{FDD0}c") + &math("x")));
    let document = parse(&package(&body, &[]));
    assert_eq!(
        describe(&body_paragraphs(&document)[0].runs),
        "ab\u{FDD0}c$x$"
    );
}

/// Text in Arial, whose line box lies inside Cambria's.
#[cfg(not(target_arch = "wasm32"))]
const STYLES: &str = r#"<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="22"/></w:rPr></w:rPrDefault></w:docDefaults>"#;

/// The baselines of the painted text, and the size it is set in.
#[cfg(not(target_arch = "wasm32"))]
fn baselines(body: &str) -> (Vec<(String, f64)>, f64) {
    let document = parse(&package(body, &[("styles", "styles", "w:styles", STYLES)]));
    let source = crate::render::typst_gen::generate_typst(&document).unwrap();
    let runs = crate::render::pdf::compiled_text_runs(&source.source, 0).unwrap();
    let size_pt: f64 = runs[0].font_size_pt;
    (
        runs.into_iter()
            .map(|run| (run.text.trim().to_string(), run.baseline_pt))
            .collect(),
        size_pt,
    )
}

/// From the line before `content` to the line after it.
#[cfg(not(target_arch = "wasm32"))]
fn advance(spacing: &str, content: &str) -> (f64, f64) {
    let body: String = [
        paragraph("", &text("before")),
        paragraph(spacing, content),
        paragraph("", &text("after")),
    ]
    .concat();
    let (runs, size_pt) = baselines(&body);
    let at = |text: &str| runs.iter().find(|run| run.0 == text).unwrap().1;
    (at("after") - at("before"), size_pt)
}

/// Native Word, for an equation of each height: an exact line keeps its height,
/// and a proportional one grows by its share of Cambria's line box.
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn line_spacing_counts_for_a_line_with_an_equation() {
    let fraction = |over: &str| {
        format!("<m:f><m:num>{over}</m:num><m:den><m:r><m:t>2</m:t></m:r></m:den></m:f>")
    };
    let tall: String = fraction(&fraction("<m:r><m:t>x</m:t></m:r>"));
    let exact = r#"<w:spacing w:line="280" w:lineRule="exact"/>"#;
    let single = r#"<w:spacing w:line="240" w:lineRule="auto"/>"#;
    let double = r#"<w:spacing w:line="480" w:lineRule="auto"/>"#;
    let (exact_pt, _) = advance(exact, &text("t"));
    for equation in ["<m:r><m:t>x</m:t></m:r>", &tall] {
        let equation: String = format!("<m:oMath>{equation}</m:oMath>");
        for content in [equation.clone(), text("t ") + &equation] {
            let (found_pt, _) = advance(exact, &content);
            assert!((found_pt - exact_pt).abs() < 0.01, "{found_pt} {exact_pt}");
        }
        let (single_pt, size_pt) = advance(single, &equation);
        let (double_pt, _) = advance(double, &equation);
        let grown_em: f64 = (double_pt - single_pt) / size_pt;
        assert!((grown_em - 1.1724).abs() < 0.02, "{grown_em}");
    }
}

/// Native Word: two lines of an equation array are as far apart as two lines of
/// Cambria, and stand around the axis of the text beside them.
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn an_equation_array_stands_around_its_line() {
    let line = |text: &str| format!("<m:e><m:r><m:t>{text}</m:t></m:r></m:e>");
    let array: String = format!(
        "<m:oMath><m:eqArr>{}{}</m:eqArr></m:oMath>",
        line("1"),
        line("2")
    );
    let (runs, size_pt) = baselines(&paragraph("", &(text("t ") + &array)));
    let at = |text: &str| runs.iter().find(|run| run.0 == text).unwrap().1;
    assert!(
        ((at("2") - at("1")) / size_pt - 1.1724).abs() < 0.02,
        "{runs:?}"
    );
    assert!(at("1") < at("t") && at("t") < at("2"), "{runs:?}");
}

/// Native Word: a displayed equation starts at the left indent, in the middle
/// or at the right edge, and an equation too long for a line goes on below.
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn a_displayed_equation_is_seated_across_the_line() {
    let place = |justification: &str, content: &str| {
        let equation: String = math_para(&format!(
            r#"<m:oMathParaPr><m:jc m:val="{justification}"/></m:oMathParaPr>{}"#,
            math("1")
        ));
        let document = parse(&package(
            &paragraph("", &(content.to_string() + &equation)),
            &[],
        ));
        let source = crate::render::typst_gen::generate_typst(&document).unwrap();
        crate::render::pdf::compiled_text_runs(&source.source, 0)
            .unwrap()
            .into_iter()
            .find(|run| run.text == "1")
            .unwrap()
            .left_pt
    };
    for before in ["".to_string(), text("a") + BREAK] {
        let [left, center, right] =
            ["left", "center", "right"].map(|justification| place(justification, &before));
        assert!(
            (center - left - (right - center)).abs() < 0.1,
            "{left} {center} {right}"
        );
        assert!(right - left > 300.0, "{left} {right}");
    }
    let long: String = paragraph("", &math(&"x+".repeat(200)));
    let (runs, _) = baselines(&long);
    let first: f64 = runs[0].1;
    assert!(runs.iter().any(|run| run.1 > first + 5.0), "{runs:?}");
}

/// Native Word: an equation does not move the lines of a header, and a header
/// of equations pushes the body down as one of text does.
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn a_line_with_an_equation_keeps_its_place_in_a_header() {
    let story_of = |header: &str| -> Vec<(String, f64)> {
        let body: String = paragraph("", &text("body"))
            + r#"<w:sectPr><w:headerReference w:type="default" r:id="header1"/><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720"/></w:sectPr>"#;
        let document = parse(&package(
            &body,
            &[
                ("styles", "styles", "w:styles", STYLES),
                ("header1", "header", "w:hdr", header),
            ],
        ));
        let source = crate::render::typst_gen::generate_typst(&document).unwrap();
        crate::render::pdf::compiled_text_runs(&source.source, 0)
            .unwrap()
            .into_iter()
            .map(|run| (run.text.trim().to_string(), run.baseline_pt))
            .collect()
    };
    let story = |lines: &[String]| -> Vec<(String, f64)> {
        let paragraphs = lines.iter().map(|line| paragraph("", line));
        story_of(&paragraphs.collect::<String>())
    };
    let at = |runs: &[(String, f64)], text: &str| runs.iter().find(|run| run.0 == text).unwrap().1;
    let plain = story(&[text("a"), text("b"), text("c")]);
    let mixed = story(&[text("a ") + &math("1"), text("b ") + &math("1"), text("c")]);
    for line in ["a", "b", "c"] {
        let moved_pt: f64 = at(&mixed, line) - at(&plain, line);
        assert!(moved_pt.abs() < 0.5, "{line}: {plain:?} {mixed:?}");
    }
    // Six lines are taller than the 36pt above the body.
    let of_text = story(&["a", "a", "a", "a", "a", "a"].map(text));
    let of_equations = story(&["1", "1", "1", "1", "1", "1"].map(math));
    let moved_pt: f64 = at(&of_equations, "body") - at(&of_text, "body");
    assert!(moved_pt.abs() < 2.0, "{of_text:?} {of_equations:?}");
    assert!(at(&of_text, "body") > at(&plain, "body") + 20.0);
    // Lines a break makes stand where those of paragraphs do.
    let without_gaps = |line: &str| paragraph(r#"<w:spacing w:before="0" w:after="0"/>"#, line);
    let places = |header: &str| -> Vec<f64> {
        let runs = story_of(header).into_iter();
        runs.filter(|run| !run.0.is_empty())
            .map(|run| run.1)
            .collect()
    };
    let equations: [String; 6] = ["1"; 6].map(math);
    let apart = places(&equations.each_ref().map(|line| without_gaps(line)).concat());
    let broken = places(&without_gaps(&equations.join("<w:r><w:br/></w:r>")));
    assert_eq!(broken.len(), 7);
    for (broken_pt, apart_pt) in broken.iter().zip(&apart) {
        assert!((broken_pt - apart_pt).abs() < 0.1, "{broken:?} {apart:?}");
    }
}

/// Native Word: the colour and the size of a run count for its letters. A bar, a
/// bracket or a root has those of its `m:ctrlPr`, and those of the paragraph
/// without one (issue #2860).
#[test]
fn an_equation_takes_the_size_and_the_colour_its_parts_agree_on() {
    const RED: &str = r#"<w:rPr><w:color w:val="FF0000"/><w:sz w:val="40"/></w:rPr>"#;
    const BLUE: &str = r#"<w:rPr><w:color w:val="0000FF"/></w:rPr>"#;
    let letter = |properties: &str, text: &str| format!("<m:r>{properties}<m:t>{text}</m:t></m:r>");
    let root = |control: &str, content: &str| {
        format!(
            r#"<m:rad><m:radPr><m:degHide m:val="1"/>{control}</m:radPr><m:deg/><m:e>{content}</m:e></m:rad>"#
        )
    };
    let red_control: String = format!("<m:ctrlPr>{RED}</m:ctrlPr>");
    let red = Some(Color::new(255, 0, 0));
    let red_x = r"text(fill: #rgb(255, 0, 0), size: #20pt, x)";
    let cases: [(String, Option<Color>, Option<f64>, String); 6] = [
        (letter("", "x"), None, None, "x".to_string()),
        (
            letter(RED, "x") + &letter(RED, "+1"),
            red,
            Some(20.0),
            "x+1".to_string(),
        ),
        (
            root(&red_control, &letter(RED, "x")),
            red,
            Some(20.0),
            "sqrt(x)".to_string(),
        ),
        (
            root("", &letter(RED, "x")),
            None,
            None,
            format!("sqrt({red_x})"),
        ),
        (
            letter(RED, "x") + &letter("", "y"),
            None,
            None,
            format!("{red_x}y"),
        ),
        (
            letter(BLUE, "x") + &letter(RED, "+"),
            None,
            None,
            "text(fill: #rgb(0, 0, 255), x)text(fill: #rgb(255, 0, 0), size: #20pt, +)".to_string(),
        ),
    ];
    for (equation, color, size_pt, content) in cases {
        let line: String = text("t ") + &format!("<m:oMath>{equation}</m:oMath>");
        let document = parse(&package(&paragraph("", &line), &[]));
        let runs = &body_paragraphs(&document)[0].runs;
        let (run, found) = runs
            .iter()
            .find_map(|run| Some((run, run_equation(run)?)))
            .unwrap();
        assert_eq!(found.content, content, "{equation}");
        assert_eq!(run.style.color, color, "{equation}");
        assert_eq!(
            run.style.font_size,
            size_pt.or(runs[0].style.font_size),
            "{equation}"
        );
    }
}

/// Word sets equations in Cambria Math, whatever the text around them is set in.
#[test]
fn equations_have_the_math_font_of_word() {
    let source_of = |content: &str| {
        let document = parse(&package(&paragraph("", content), &[]));
        crate::render::typst_gen::generate_typst(&document)
            .unwrap()
            .source
    };
    let rule = r#"#show math.equation: set text(font: ("Cambria Math", "New Computer Modern Math""#;
    let displayed: String = source_of(&math("x"));
    assert!(displayed.contains(rule), "{displayed}");
    assert!(source_of(&(text("t ") + &math("x"))).contains(rule));
    assert!(!source_of(&text("t")).contains("math.equation"));
}

/// Native Word: an equation keeps the leading of Cambria Math, 0.146em, free above
/// it. A low one has it within the line box of Cambria, which reaches 0.95em up.
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn a_tall_equation_keeps_a_leading_above_it() {
    let above = |half_points: u32| {
        let equation: String = format!(
            r#"<m:oMath><m:r><m:t>1</m:t></m:r><m:r><w:rPr><w:sz w:val="{half_points}"/></w:rPr><m:t>7</m:t></m:r></m:oMath>"#
        );
        let (runs, size_pt) = baselines(
            &(paragraph("", &text("before")) + &paragraph("", &(text("t ") + &equation))),
        );
        let at = |text: &str| runs.iter().find(|run| run.0 == text).unwrap().1;
        (at("t") - at("before"), size_pt)
    };
    let (low_pt, size_pt) = above(20);
    let (tall_pt, _) = above(60);
    let (taller_pt, _) = above(80);
    // A digit is as many times as tall as its size: what is left at no size is the leading.
    let leading_pt: f64 = tall_pt - (taller_pt - tall_pt) * 3.0;
    let below_the_line_box_em: f64 = (low_pt - leading_pt) / size_pt;
    assert!(
        (below_the_line_box_em - (0.9502 - 0.1465)).abs() < 0.01,
        "{below_the_line_box_em}"
    );
}

/// Native Word: the sign after a fraction is as far from its bar as from a letter,
/// 2/9 of the size. Typst alone would leave 0.1em more on each side.
#[cfg(not(target_arch = "wasm32"))]
#[test]
fn a_fraction_has_no_space_of_its_own() {
    let digit = |text: &str| format!("<m:r><m:t>{text}</m:t></m:r>");
    let equation: String = format!(
        "<m:oMath><m:f><m:num>{}</m:num><m:den>{}</m:den></m:f>{}</m:oMath>",
        digit("1"),
        digit("2"),
        digit("+7")
    );
    let line: String = paragraph("", &(text("t ") + &equation));
    let document = parse(&package(&line, &[("styles", "styles", "w:styles", STYLES)]));
    let source = crate::render::typst_gen::generate_typst(&document).unwrap();
    let runs = crate::render::pdf::compiled_text_runs(&source.source, 0).unwrap();
    let run = |text: &str| runs.iter().find(|run| run.text.trim() == text).unwrap();
    let gap_em: f64 = (run("+").left_pt - run("1").ink_end_pt) / run("+").font_size_pt;
    assert!((gap_em - 2.0 / 9.0).abs() < 0.01, "{gap_em}");
}
