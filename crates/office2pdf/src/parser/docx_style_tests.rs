use super::*;

/// Word sets a heading like the text around it when its style states nothing else.
#[test]
fn an_outline_level_states_no_size_and_no_weight() {
    for level in 0..6 {
        let style_id = format!("Heading{}", level + 1);
        let style = docx_rs::Style::new(&style_id, docx_rs::StyleType::Paragraph)
            .name(format!("heading {}", level + 1))
            .outline_lvl(level);
        let data = build_docx_bytes_with_styles(
            vec![
                docx_rs::Paragraph::new()
                    .add_run(docx_rs::Run::new().add_text("Heading"))
                    .style(&style_id),
            ],
            vec![style],
        );
        let (doc, _warnings) = DocxParser.parse(&data, &ConvertOptions::default()).unwrap();
        let paragraph = first_paragraph(&doc);

        assert_eq!(paragraph.style.heading_level, Some(level as u8 + 1));
        assert_eq!(paragraph.runs[0].style.font_size, Some(10.0), "{style_id}");
        assert_eq!(paragraph.runs[0].style.bold, None, "{style_id}");
    }
}

#[test]
fn test_custom_heading1_and_linked_character_typography_do_not_synthesize_bold() {
    // Reduced from `Place your event title here.docx`: the paragraph style
    // states its display size, and the linked character style states the face
    // and size. Word treats the omitted w:b as regular (issue #1457).
    let styles_xml = r#"<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
      <w:style w:type="paragraph" w:default="1" w:styleId="Normal">
        <w:name w:val="Normal"/>
      </w:style>
      <w:style w:type="paragraph" w:styleId="Heading1">
        <w:name w:val="heading 1"/>
        <w:basedOn w:val="Normal"/>
        <w:link w:val="Heading1Char"/>
        <w:pPr><w:outlineLvl w:val="0"/></w:pPr>
        <w:rPr><w:sz w:val="132"/><w:szCs w:val="132"/></w:rPr>
      </w:style>
      <w:style w:type="character" w:customStyle="1" w:styleId="Heading1Char">
        <w:name w:val="Heading 1 Char"/>
        <w:link w:val="Heading1"/>
        <w:rPr>
          <w:rFonts w:ascii="The Hand Black" w:hAnsi="The Hand Black"/>
          <w:sz w:val="132"/><w:szCs w:val="132"/>
        </w:rPr>
      </w:style>
    </w:styles>"#;
    let body_xml = r#"<w:p>
      <w:pPr><w:pStyle w:val="Heading1"/></w:pPr>
      <w:r><w:rPr><w:rStyle w:val="Heading1Char"/></w:rPr><w:t>ALL AGES WELCOME</w:t></w:r>
    </w:p>"#;

    let data = super::page_feature_tests::build_docx_with_raw_styles(styles_xml, body_xml);
    let (doc, _warnings) = DocxParser
        .parse(&data, &ConvertOptions::default())
        .expect("custom Heading1 package parses");
    let run = first_run(&doc);

    assert_eq!(run.style.font_family.as_deref(), Some("The Hand Black"));
    assert_eq!(run.style.font_size, Some(66.0));
    assert_eq!(run.style.bold, None);
}

#[test]
fn test_custom_heading2_typography_without_w_b_remains_regular() {
    // The same fixture defines Heading2's face and size directly but omits
    // w:b (issue #1457).
    let styles_xml = r#"<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
      <w:style w:type="paragraph" w:default="1" w:styleId="Normal">
        <w:name w:val="Normal"/>
      </w:style>
      <w:style w:type="paragraph" w:styleId="Heading2">
        <w:name w:val="heading 2"/>
        <w:basedOn w:val="Normal"/>
        <w:pPr><w:outlineLvl w:val="1"/></w:pPr>
        <w:rPr>
          <w:rFonts w:ascii="Avenir Next W1G Medium" w:hAnsi="Avenir Next W1G Medium"/>
          <w:sz w:val="28"/><w:szCs w:val="28"/>
        </w:rPr>
      </w:style>
    </w:styles>"#;
    let body_xml = r#"<w:p>
      <w:pPr><w:pStyle w:val="Heading2"/></w:pPr>
      <w:r><w:t>GATES OPEN AT 9AM</w:t></w:r>
    </w:p>"#;

    let data = super::page_feature_tests::build_docx_with_raw_styles(styles_xml, body_xml);
    let (doc, _warnings) = DocxParser
        .parse(&data, &ConvertOptions::default())
        .expect("custom Heading2 package parses");
    let run = first_run(&doc);

    assert_eq!(
        run.style.font_family.as_deref(),
        Some("Avenir Next W1G Medium")
    );
    assert_eq!(run.style.font_size, Some(14.0));
    assert_eq!(run.style.bold, None);
}

#[test]
fn test_derived_heading_typography_without_own_outline_level_remains_regular() {
    // A custom style may inherit Heading1's outline level while supplying its
    // own text treatment, without a w:outlineLvl or a w:b of its own
    // (issue #1457).
    let styles_xml = r#"<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
      <w:style w:type="paragraph" w:default="1" w:styleId="Normal">
        <w:name w:val="Normal"/>
      </w:style>
      <w:style w:type="paragraph" w:styleId="Heading1">
        <w:name w:val="heading 1"/>
        <w:basedOn w:val="Normal"/>
        <w:pPr><w:outlineLvl w:val="0"/></w:pPr>
      </w:style>
      <w:style w:type="paragraph" w:customStyle="1" w:styleId="EventHeading">
        <w:name w:val="Event Heading"/>
        <w:basedOn w:val="Heading1"/>
        <w:rPr>
          <w:rFonts w:ascii="Georgia" w:hAnsi="Georgia"/>
          <w:sz w:val="36"/><w:szCs w:val="36"/>
        </w:rPr>
      </w:style>
    </w:styles>"#;
    let body_xml = r#"<w:p>
      <w:pPr><w:pStyle w:val="EventHeading"/></w:pPr>
      <w:r><w:t>Derived event heading</w:t></w:r>
    </w:p>"#;

    let data = super::page_feature_tests::build_docx_with_raw_styles(styles_xml, body_xml);
    let (doc, _warnings) = DocxParser
        .parse(&data, &ConvertOptions::default())
        .expect("derived heading package parses");
    let run = first_run(&doc);

    assert_eq!(run.style.font_family.as_deref(), Some("Georgia"));
    assert_eq!(run.style.font_size, Some(18.0));
    assert_eq!(run.style.bold, None);
}

#[test]
fn test_style_with_explicit_formatting() {
    let custom = docx_rs::Style::new("CustomStyle", docx_rs::StyleType::Paragraph)
        .name("Custom Style")
        .size(36)
        .bold();

    let data = build_docx_bytes_with_styles(
        vec![
            docx_rs::Paragraph::new()
                .add_run(docx_rs::Run::new().add_text("Custom styled"))
                .style("CustomStyle"),
        ],
        vec![custom],
    );

    let parser = DocxParser;
    let (doc, _warnings) = parser.parse(&data, &ConvertOptions::default()).unwrap();
    let run = first_run(&doc);

    assert_eq!(run.style.font_size, Some(18.0));
    assert_eq!(run.style.bold, Some(true));
}

#[test]
fn test_explicit_run_formatting_overrides_style() {
    let h1_style = docx_rs::Style::new("Heading1", docx_rs::StyleType::Paragraph)
        .name("Heading 1")
        .outline_lvl(0)
        .size(48)
        .bold();

    let data = build_docx_bytes_with_styles(
        vec![
            docx_rs::Paragraph::new()
                .add_run(docx_rs::Run::new().add_text("Small heading").size(20))
                .style("Heading1"),
        ],
        vec![h1_style],
    );

    let parser = DocxParser;
    let (doc, _warnings) = parser.parse(&data, &ConvertOptions::default()).unwrap();
    let run = first_run(&doc);

    assert_eq!(run.style.font_size, Some(10.0));
    assert_eq!(run.style.bold, Some(true));
}

#[test]
fn test_style_alignment_applied_to_paragraph() {
    let centered = docx_rs::Style::new("CenteredStyle", docx_rs::StyleType::Paragraph)
        .name("Centered")
        .align(docx_rs::AlignmentType::Center);

    let data = build_docx_bytes_with_styles(
        vec![
            docx_rs::Paragraph::new()
                .add_run(docx_rs::Run::new().add_text("Centered paragraph"))
                .style("CenteredStyle"),
        ],
        vec![centered],
    );

    let parser = DocxParser;
    let (doc, _warnings) = parser.parse(&data, &ConvertOptions::default()).unwrap();
    let para = first_paragraph(&doc);

    assert_eq!(para.style.alignment, Some(Alignment::Center));
}

#[test]
fn test_based_on_chain_inherits_parent_paragraph_and_run_properties() {
    let child = docx_rs::Style::new("Child", docx_rs::StyleType::Paragraph)
        .name("Child")
        .based_on("Middle")
        .bold();
    let parent = docx_rs::Style::new("Middle", docx_rs::StyleType::Paragraph)
        .name("Middle")
        .based_on("Normal")
        .size(36);
    let normal = docx_rs::Style::new("Normal", docx_rs::StyleType::Paragraph)
        .name("Normal")
        .align(docx_rs::AlignmentType::Center)
        .fonts(docx_rs::RunFonts::new().ascii("Georgia"));
    let paragraph = docx_rs::Paragraph::new()
        .add_run(docx_rs::Run::new().add_text("Inherited"))
        .style("Child");

    // Deliberately put the child before its parents: style resolution must
    // follow IDs rather than relying on declaration order.
    let data = build_docx_bytes_with_styles(vec![paragraph], vec![child, parent, normal]);
    let (doc, _warnings) = DocxParser.parse(&data, &ConvertOptions::default()).unwrap();
    let paragraph = first_paragraph(&doc);
    let run = &paragraph.runs[0];

    assert_eq!(paragraph.style.alignment, Some(Alignment::Center));
    assert_eq!(run.style.font_family.as_deref(), Some("Georgia"));
    assert_eq!(run.style.font_size, Some(18.0));
    assert_eq!(run.style.bold, Some(true));
}

#[test]
fn test_character_style_based_on_chain_inherits_run_properties() {
    let child = docx_rs::Style::new("ChildCharacter", docx_rs::StyleType::Character)
        .name("Child character")
        .based_on("ParentCharacter")
        .bold();
    let parent = docx_rs::Style::new("ParentCharacter", docx_rs::StyleType::Character)
        .name("Parent character")
        .fonts(docx_rs::RunFonts::new().ascii("Georgia"))
        .italic();
    let paragraph = docx_rs::Paragraph::new().add_run(
        docx_rs::Run::new()
            .add_text("Inherited character style")
            .style("ChildCharacter"),
    );

    // Character styles use the same child-to-root cascade as paragraph
    // styles, while remaining independent from paragraph defaults.
    let data = build_docx_bytes_with_styles(vec![paragraph], vec![child, parent]);
    let (doc, _warnings) = DocxParser.parse(&data, &ConvertOptions::default()).unwrap();
    let run = first_run(&doc);

    assert_eq!(run.style.font_family.as_deref(), Some("Georgia"));
    assert_eq!(run.style.italic, Some(true));
    assert_eq!(run.style.bold, Some(true));
}

#[test]
fn test_child_and_direct_formatting_override_based_on_parent() {
    let parent = docx_rs::Style::new("Parent", docx_rs::StyleType::Paragraph)
        .name("Parent")
        .align(docx_rs::AlignmentType::Center)
        .fonts(docx_rs::RunFonts::new().ascii("Georgia"));
    let child = docx_rs::Style::new("Child", docx_rs::StyleType::Paragraph)
        .name("Child")
        .based_on("Parent")
        .align(docx_rs::AlignmentType::Right)
        .fonts(docx_rs::RunFonts::new().ascii("Arial"));
    let paragraph = docx_rs::Paragraph::new()
        .add_run(
            docx_rs::Run::new()
                .add_text("Overrides")
                .fonts(docx_rs::RunFonts::new().ascii("Courier New")),
        )
        .style("Child")
        .align(docx_rs::AlignmentType::Left);

    let data = build_docx_bytes_with_styles(vec![paragraph], vec![parent, child]);
    let (doc, _warnings) = DocxParser.parse(&data, &ConvertOptions::default()).unwrap();
    let paragraph = first_paragraph(&doc);

    assert_eq!(paragraph.style.alignment, Some(Alignment::Left));
    assert_eq!(
        paragraph.runs[0].style.font_family.as_deref(),
        Some("Courier New")
    );
}

#[test]
fn test_cyclic_based_on_chain_is_ignored_for_every_cycle_member() {
    let first = docx_rs::Style::new("First", docx_rs::StyleType::Paragraph)
        .name("First")
        .based_on("Second");
    let second = docx_rs::Style::new("Second", docx_rs::StyleType::Paragraph)
        .name("Second")
        .based_on("First")
        .align(docx_rs::AlignmentType::Center);
    let paragraphs = vec![
        docx_rs::Paragraph::new()
            .add_run(docx_rs::Run::new().add_text("First paragraph"))
            .style("First"),
        docx_rs::Paragraph::new()
            .add_run(docx_rs::Run::new().add_text("Second paragraph"))
            .style("Second"),
    ];

    let data = build_docx_bytes_with_styles(paragraphs, vec![first, second]);
    let (doc, _warnings) = DocxParser.parse(&data, &ConvertOptions::default()).unwrap();
    let Page::Flow(page) = &doc.pages[0] else {
        panic!("expected flow page");
    };
    let paragraphs: Vec<&Paragraph> = page
        .content
        .iter()
        .filter_map(|block| match block {
            Block::Paragraph(paragraph) => Some(paragraph),
            _ => None,
        })
        .collect();

    assert_eq!(paragraphs[0].style.alignment, None);
    assert_eq!(paragraphs[1].style.alignment, Some(Alignment::Center));
}

#[test]
fn test_missing_or_cross_type_based_on_parent_is_ignored() {
    let missing_parent = docx_rs::Style::new("MissingChild", docx_rs::StyleType::Paragraph)
        .name("Missing child")
        .based_on("DoesNotExist")
        .bold();
    let character_parent = docx_rs::Style::new("CharacterParent", docx_rs::StyleType::Character)
        .name("Character parent")
        .align(docx_rs::AlignmentType::Center);
    let cross_type_child = docx_rs::Style::new("CrossTypeChild", docx_rs::StyleType::Paragraph)
        .name("Cross-type child")
        .based_on("CharacterParent")
        .italic();
    let paragraphs = vec![
        docx_rs::Paragraph::new()
            .add_run(docx_rs::Run::new().add_text("Missing"))
            .style("MissingChild"),
        docx_rs::Paragraph::new()
            .add_run(docx_rs::Run::new().add_text("Cross type"))
            .style("CrossTypeChild"),
    ];

    let data = build_docx_bytes_with_styles(
        paragraphs,
        vec![missing_parent, character_parent, cross_type_child],
    );
    let (doc, _warnings) = DocxParser.parse(&data, &ConvertOptions::default()).unwrap();
    let Page::Flow(page) = &doc.pages[0] else {
        panic!("expected flow page");
    };
    let paragraphs: Vec<&Paragraph> = page
        .content
        .iter()
        .filter_map(|block| match block {
            Block::Paragraph(paragraph) => Some(paragraph),
            _ => None,
        })
        .collect();

    assert_eq!(paragraphs[0].style.alignment, None);
    assert_eq!(paragraphs[0].runs[0].style.bold, Some(true));
    assert_eq!(paragraphs[1].style.alignment, None);
    assert_eq!(paragraphs[1].runs[0].style.italic, Some(true));
}

#[test]
fn test_normal_style_no_heading_defaults() {
    let normal = docx_rs::Style::new("Normal", docx_rs::StyleType::Paragraph).name("Normal");

    let data = build_docx_bytes_with_styles(
        vec![
            docx_rs::Paragraph::new()
                .add_run(docx_rs::Run::new().add_text("Normal text"))
                .style("Normal"),
        ],
        vec![normal],
    );

    let parser = DocxParser;
    let (doc, _warnings) = parser.parse(&data, &ConvertOptions::default()).unwrap();
    let run = first_run(&doc);

    // Word's 10pt for a size nothing states, not a heading size (issue #2234).
    assert_eq!(run.style.font_size, Some(10.0));
    assert!(run.style.bold.is_none());
}

#[test]
fn test_heading_with_mixed_paragraphs() {
    let h1 = docx_rs::Style::new("Heading1", docx_rs::StyleType::Paragraph)
        .name("Heading 1")
        .outline_lvl(0)
        .size(48)
        .bold();
    let h2 = docx_rs::Style::new("Heading2", docx_rs::StyleType::Paragraph)
        .name("Heading 2")
        .outline_lvl(1)
        .size(40)
        .bold();

    let data = build_docx_bytes_with_styles(
        vec![
            docx_rs::Paragraph::new()
                .add_run(docx_rs::Run::new().add_text("Title"))
                .style("Heading1"),
            docx_rs::Paragraph::new().add_run(docx_rs::Run::new().add_text("Body text")),
            docx_rs::Paragraph::new()
                .add_run(docx_rs::Run::new().add_text("Subtitle"))
                .style("Heading2"),
        ],
        vec![h1, h2],
    );

    let parser = DocxParser;
    let (doc, _warnings) = parser.parse(&data, &ConvertOptions::default()).unwrap();
    let blocks = all_blocks(&doc);

    if let Block::Paragraph(p) = &blocks[0] {
        assert_eq!(p.runs[0].style.font_size, Some(24.0));
        assert_eq!(p.runs[0].style.bold, Some(true));
    } else {
        panic!("Expected Paragraph");
    }

    if let Block::Paragraph(p) = &blocks[1] {
        assert_eq!(p.runs[0].style.font_size, Some(10.0));
        assert!(p.runs[0].style.bold.is_none());
    } else {
        panic!("Expected Paragraph");
    }

    if let Block::Paragraph(p) = &blocks[2] {
        assert_eq!(p.runs[0].style.font_size, Some(20.0));
        assert_eq!(p.runs[0].style.bold, Some(true));
    } else {
        panic!("Expected Paragraph");
    }
}

#[test]
fn test_style_with_color_and_font() {
    let custom = docx_rs::Style::new("Fancy", docx_rs::StyleType::Paragraph)
        .name("Fancy Style")
        .color("FF0000")
        .fonts(docx_rs::RunFonts::new().ascii("Georgia"));

    let data = build_docx_bytes_with_styles(
        vec![
            docx_rs::Paragraph::new()
                .add_run(docx_rs::Run::new().add_text("Fancy text"))
                .style("Fancy"),
        ],
        vec![custom],
    );

    let parser = DocxParser;
    let (doc, _warnings) = parser.parse(&data, &ConvertOptions::default()).unwrap();
    let run = first_run(&doc);

    assert_eq!(run.style.color, Some(Color::new(255, 0, 0)));
    assert_eq!(run.style.font_family, Some("Georgia".to_string()));
}

#[test]
fn test_runs_inherit_document_default_font() {
    let styles = docx_rs::Styles::new()
        .default_fonts(docx_rs::RunFonts::new().ascii("Raleway"))
        .default_size(18);

    let link = docx_rs::Hyperlink::new("https://example.com", docx_rs::HyperlinkType::External)
        .add_run(
            docx_rs::Run::new()
                .color("1155cc")
                .underline("single")
                .add_text("Linked text"),
        );
    let paragraph = docx_rs::Paragraph::new()
        .add_run(docx_rs::Run::new().add_text("Plain text "))
        .add_hyperlink(link);
    let data = build_docx_bytes_with_stylesheet(vec![paragraph], styles);

    let parser = DocxParser;
    let (doc, _warnings) = parser.parse(&data, &ConvertOptions::default()).unwrap();
    let para = first_paragraph(&doc);

    assert_eq!(para.runs.len(), 2);
    assert_eq!(para.runs[0].style.font_family.as_deref(), Some("Raleway"));
    assert_eq!(para.runs[0].style.font_size, Some(9.0));
    assert_eq!(
        para.runs[1].href,
        Some(LinkTarget::Url("https://example.com".to_string()))
    );
    assert_eq!(para.runs[1].style.font_family.as_deref(), Some("Raleway"));
    assert_eq!(para.runs[1].style.font_size, Some(9.0));
    assert_eq!(para.runs[1].style.color, Some(Color::new(17, 85, 204)));
    assert_eq!(para.runs[1].style.underline, Some(true));
}

#[test]
fn test_direct_jc_center_applied_to_paragraph() {
    // Direct <w:jc w:val="center"/> in the paragraph's own pPr (no style).
    let data = build_docx_bytes_with_styles(
        vec![
            docx_rs::Paragraph::new()
                .add_run(docx_rs::Run::new().add_text("Centered directly"))
                .align(docx_rs::AlignmentType::Center),
        ],
        vec![],
    );

    let parser = DocxParser;
    let (doc, _warnings) = parser.parse(&data, &ConvertOptions::default()).unwrap();
    let para = first_paragraph(&doc);

    assert_eq!(para.style.alignment, Some(Alignment::Center));
}

#[test]
fn test_default_paragraph_style_applies_without_pstyle() {
    // w:default="1" marks the style that paragraphs without an explicit
    // pStyle inherit (issue #288): its spacing must survive the cascade.
    let mut normal = docx_rs::Style::new("Normal", docx_rs::StyleType::Paragraph)
        .name("Normal")
        .size(24)
        .line_spacing(
            docx_rs::LineSpacing::new()
                .after(160)
                .line(360)
                .line_rule(docx_rs::LineSpacingType::Auto),
        );
    normal.default = true;

    let data = build_docx_bytes_with_styles(
        vec![docx_rs::Paragraph::new().add_run(docx_rs::Run::new().add_text("본문 문단"))],
        vec![normal],
    );

    let parser = DocxParser;
    let (doc, _warnings) = parser.parse(&data, &ConvertOptions::default()).unwrap();

    let Page::Flow(flow) = &doc.pages[0] else {
        panic!("expected flow page");
    };
    let Block::Paragraph(paragraph) = flow
        .content
        .iter()
        .find(|b| matches!(b, Block::Paragraph(_)))
        .expect("paragraph")
    else {
        unreachable!()
    };
    assert_eq!(
        paragraph.style.space_after,
        Some(8.0),
        "default style spacing (160 twips = 8pt) must apply to pStyle-less paragraphs"
    );
    assert_eq!(paragraph.runs[0].style.font_size, Some(12.0));
}

#[test]
fn test_scan_default_paragraph_style_id_from_raw_styles_xml() {
    let xml = r#"<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
      <w:style w:type="character" w:default="1" w:styleId="DefaultCharacter"/>
      <w:style w:type="paragraph" w:default="1" w:styleId="BodyDefault"/>
    </w:styles>"#;

    assert_eq!(
        styles::scan_default_paragraph_style_id(xml).as_deref(),
        Some("BodyDefault")
    );
}

#[test]
fn test_scan_defines_default_paragraph_style() {
    // The two shapes real packages declare their default paragraph style in:
    // Word marks it `w:default="1"`; docx-rs-built files write a style whose
    // id is `Normal` without the flag. Either replaces Word's built-in Normal,
    // which is what reactivates the East Asian auto space (issue #732).
    let by_default_flag = r#"<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
      <w:style w:type="paragraph" w:default="1" w:styleId="Standard"/>
    </w:styles>"#;
    let by_normal_id = r#"<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
      <w:style w:type="paragraph" w:styleId="Normal"><w:name w:val="Normal"/></w:style>
    </w:styles>"#;
    // The corpus shape: named styles only, no default, no Normal. A character
    // style named Normal must not count — only a paragraph style replaces the
    // built-in paragraph default.
    let corpus_shaped = r#"<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
      <w:style w:type="character" w:default="1" w:styleId="Normal"/>
      <w:style w:type="paragraph" w:styleId="ListParagraph"><w:name w:val="List Paragraph"/></w:style>
    </w:styles>"#;

    assert!(styles::scan_defines_default_paragraph_style(
        by_default_flag
    ));
    assert!(styles::scan_defines_default_paragraph_style(by_normal_id));
    assert!(!styles::scan_defines_default_paragraph_style(corpus_shaped));
}

#[test]
fn test_doc_default_theme_font_resolves_via_theme() {
    // docDefaults referencing asciiTheme="minorHAnsi" must resolve to the
    // theme's minor latin typeface instead of falling back to the renderer
    // default (issue #287). docx-rs's builder can't author theme slots, so
    // exercise the resolver directly.
    let theme_xml = r#"<?xml version="1.0"?>
<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
  <a:themeElements><a:fontScheme name="Office">
    <a:majorFont><a:latin typeface="Calibri Light"/></a:majorFont>
    <a:minorFont><a:latin typeface="Calibri"/></a:minorFont>
  </a:fontScheme></a:themeElements>
</a:theme>"#;
    let theme = parse_theme_fonts(theme_xml, None);
    assert_eq!(theme.minor_latin.as_deref(), Some("Calibri"));
    assert_eq!(theme.major_latin.as_deref(), Some("Calibri Light"));

    let latin = |fonts: serde_json::Value| RunFontFamilies::resolve(&fonts, &theme).latin;
    assert_eq!(
        latin(serde_json::json!({ "asciiTheme": "minorHAnsi" })).as_deref(),
        Some("Calibri")
    );
    assert_eq!(
        latin(serde_json::json!({ "asciiTheme": "majorHAnsi" })).as_deref(),
        Some("Calibri Light")
    );
    assert_eq!(
        latin(serde_json::json!({ "ascii": "Arial" })).as_deref(),
        Some("Arial")
    );
}

#[test]
fn direct_run_latin_theme_font_resolves_without_using_east_asian_slot() {
    let theme_xml = r#"<?xml version="1.0"?>
<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
  <a:themeElements><a:fontScheme name="Office">
    <a:majorFont><a:latin typeface="Cambria"/></a:majorFont>
    <a:minorFont><a:latin typeface="Calibri"/></a:minorFont>
  </a:fontScheme></a:themeElements>
</a:theme>"#;
    let theme = parse_theme_fonts(theme_xml, None);

    for slot in ["asciiTheme", "hiAnsiTheme", "hAnsiTheme"] {
        let fonts = serde_json::Map::from_iter([(
            slot.to_string(),
            serde_json::Value::String("minorHAnsi".to_string()),
        )]);
        assert_eq!(
            RunFontFamilies::resolve(&fonts.into(), &theme)
                .latin
                .as_deref(),
            Some("Calibri"),
            "{slot} selects the Latin minor theme face"
        );
    }

    for (slot, value) in [("eastAsiaTheme", "minorEastAsia"), ("csTheme", "minorBidi")] {
        let fonts = serde_json::Map::from_iter([(slot.to_string(), value.into())]);
        assert_eq!(
            RunFontFamilies::resolve(&fonts.into(), &theme).latin,
            None,
            "{slot} must not replace the inherited Latin face"
        );
    }
}

#[test]
fn east_asia_theme_does_not_replace_the_inherited_latin_style_font() {
    // The PAGE field in #1984 inherits Header's Latin face from Normal even
    // though Header declares East Asian and complex-script theme slots.
    let normal_style = docx_rs::Style::new("Normal", docx_rs::StyleType::Paragraph).fonts(
        docx_rs::RunFonts::new()
            .ascii("Times New Roman")
            .hi_ansi("Times New Roman")
            .east_asia("Times New Roman"),
    );
    let header_style = docx_rs::Style::new("Header", docx_rs::StyleType::Paragraph)
        .based_on("Normal")
        .fonts(
            docx_rs::RunFonts::new()
                .east_asia_theme("minorHAnsi")
                .cs_theme("minorBidi"),
        );
    let styles: docx_rs::Styles = docx_rs::Styles::new()
        .add_style(normal_style)
        .add_style(header_style);
    let theme_fonts: ThemeFonts = ThemeFonts {
        minor_latin: Some("Calibri".to_string()),
        major_latin: Some("Cambria".to_string()),
        ..ThemeFonts::default()
    };
    let empty_context: std::collections::HashMap<String, bool> = std::collections::HashMap::new();
    let style_map: StyleMap = build_style_map(
        &styles,
        &theme_fonts,
        Some("Normal"),
        &std::collections::HashMap::new(),
        &empty_context,
        &PairKerningRules::default(),
        &LigatureRules::default(),
    );

    assert_eq!(
        style_map["Header"].text.font_family.as_deref(),
        Some("Times New Roman"),
        "Header's East Asian theme slot must not replace Normal's inherited Latin face"
    );
}

#[test]
fn latin_font_extraction_keeps_script_specific_fonts_separate() {
    let east_asian_only = serde_json::json!({
        "fonts": { "eastAsia": "Noto Sans CJK SC" }
    });
    let east_asian_style = crate::parser::docx::text::extract_run_style_from_json(
        &east_asian_only,
        &ThemeFonts::default(),
    );
    assert_eq!(east_asian_style.font_family, None);
    assert_eq!(
        east_asian_style.east_asian_font_family.as_deref(),
        Some("Noto Sans CJK SC")
    );

    let complex_script_only = serde_json::json!({
        "fonts": { "cs": "Amiri" }
    });
    let complex_script_style = crate::parser::docx::text::extract_run_style_from_json(
        &complex_script_only,
        &ThemeFonts::default(),
    );
    assert_eq!(complex_script_style.font_family, None);

    let latin_and_east_asian = serde_json::json!({
        "fonts": { "ascii": "Aptos", "eastAsia": "Noto Sans CJK JP" }
    });
    let mixed_script_style = crate::parser::docx::text::extract_run_style_from_json(
        &latin_and_east_asian,
        &ThemeFonts::default(),
    );
    assert_eq!(mixed_script_style.font_family.as_deref(), Some("Aptos"));
    assert_eq!(
        mixed_script_style.east_asian_font_family.as_deref(),
        Some("Noto Sans CJK JP")
    );
}

#[test]
fn latin_default_font_survives_script_only_paragraph_style() {
    let styles_xml = r#"<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
      <w:docDefaults><w:rPrDefault><w:rPr>
        <w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/>
      </w:rPr></w:rPrDefault></w:docDefaults>
      <w:style w:type="paragraph" w:default="1" w:styleId="Normal">
        <w:name w:val="Normal"/>
      </w:style>
      <w:style w:type="paragraph" w:styleId="BodyText">
        <w:name w:val="Body Text"/><w:basedOn w:val="Normal"/>
        <w:rPr><w:rFonts w:eastAsia="Noto Sans CJK SC" w:cs="Amiri"/></w:rPr>
      </w:style>
    </w:styles>"#;
    let body_xml = r#"<w:p>
      <w:pPr><w:pStyle w:val="BodyText"/></w:pPr>
      <w:r><w:t>Latin paragraph</w:t></w:r>
    </w:p>"#;
    let data = super::page_feature_tests::build_docx_with_raw_styles(styles_xml, body_xml);
    let (document, _warnings) = DocxParser
        .parse(&data, &ConvertOptions::default())
        .expect("the script-specific-font package parses");
    let target_run = first_run(&document);

    assert_eq!(
        target_run.style.font_family.as_deref(),
        Some("Calibri"),
        "the paragraph style's East Asian and complex-script fonts must not override the inherited Latin face"
    );
    assert_eq!(
        target_run.style.east_asian_font_family.as_deref(),
        Some("Noto Sans CJK SC"),
        "the style's East Asian face remains available to East Asian text"
    );
}

#[test]
fn test_doc_default_falls_back_to_words_face_only_when_none_resolves() {
    // Triangulation for issue #1196 on a package of a different shape from the
    // fixture that measured it: raw `word/styles.xml`, no header, no footer,
    // no theme part. The fallback is what a package resolving nothing takes,
    // so a `w:docDefaults` that does name a face must keep it.
    const STYLES_TEMPLATE: &str = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:docDefaults>
    <w:rPrDefault>
      <w:rPr>{FONTS}<w:sz w:val="20"/></w:rPr>
    </w:rPrDefault>
  </w:docDefaults>
  <w:style w:type="paragraph" w:default="1" w:styleId="Normal">
    <w:name w:val="Normal"/>
  </w:style>
</w:styles>"#;
    let body_xml = r#"<w:p><w:r><w:t>Quarterly revenue held flat.</w:t></w:r></w:p>"#;

    for (fonts_xml, expected) in [
        ("", "Times New Roman"),
        (
            r#"<w:rFonts w:ascii="Verdana" w:hAnsi="Verdana"/>"#,
            "Verdana",
        ),
    ] {
        let styles_xml = STYLES_TEMPLATE.replace("{FONTS}", fonts_xml);
        let data = super::page_feature_tests::build_docx_with_raw_styles(&styles_xml, body_xml);

        let (doc, _warnings) = DocxParser
            .parse(&data, &ConvertOptions::default())
            .expect("the package parses");

        assert_eq!(
            first_run(&doc).style.font_family.as_deref(),
            Some(expected),
            "a `w:rPrDefault` of {fonts_xml:?} must resolve {expected}"
        );
    }
}

/// A package of `[Content_Types].xml`, relationships and `word/document.xml`,
/// plus `word/theme/theme1.xml` when one is given: no styles part, the shape
/// of the docxide-pdf synthetic cases issue #2215 measured.
fn build_docx_without_styles_part(body_xml: &str, theme_xml: Option<&str>) -> Vec<u8> {
    use std::io::Write;

    let mut zip = zip::ZipWriter::new(Cursor::new(Vec::new()));
    let options = zip::write::SimpleFileOptions::default();
    let theme_override: &str = if theme_xml.is_some() {
        r#"<Override PartName="/word/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>"#
    } else {
        ""
    };
    let theme_relationship: &str = if theme_xml.is_some() {
        r#"<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="theme/theme1.xml"/>"#
    } else {
        ""
    };
    let parts: Vec<(&str, String)> = vec![
        (
            "[Content_Types].xml",
            format!(
                r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  {theme_override}
</Types>"#
            ),
        ),
        (
            "_rels/.rels",
            r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>"#
                .to_string(),
        ),
        (
            "word/_rels/document.xml.rels",
            format!(
                r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  {theme_relationship}
</Relationships>"#
            ),
        ),
        (
            "word/document.xml",
            format!(
                r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
    {body_xml}
    <w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr>
  </w:body>
</w:document>"#
            ),
        ),
    ];
    for (name, contents) in parts
        .iter()
        .map(|(name, contents)| (*name, contents.as_str()))
        .chain(theme_xml.map(|theme| ("word/theme/theme1.xml", theme)))
    {
        zip.start_file(name, options).unwrap();
        zip.write_all(contents.as_bytes()).unwrap();
    }
    zip.finish().unwrap().into_inner()
}

/// The body paragraph or table-cell paragraph whose runs read `text`.
fn paragraph_with_text<'a>(blocks: &'a [Block], text: &str) -> Option<&'a Paragraph> {
    blocks.iter().find_map(|block| match block {
        Block::Paragraph(paragraph) => paragraph
            .runs
            .iter()
            .any(|run| run.text == text)
            .then_some(paragraph),
        Block::Table(table) => table
            .rows
            .iter()
            .flat_map(|row| &row.cells)
            .find_map(|cell| paragraph_with_text(&cell.content, text)),
        _ => None,
    })
}

fn parsed_paragraph_with_text<'a>(doc: &'a Document, text: &str) -> &'a Paragraph {
    let Page::Flow(page) = &doc.pages[0] else {
        panic!("Expected FlowPage");
    };
    paragraph_with_text(&page.content, text)
        .unwrap_or_else(|| panic!("a paragraph reading {text:?} should be parsed"))
}

/// A styles part that states no document defaults, as #1196's fixture does.
const STYLES_WITHOUT_DOC_DEFAULTS: &str = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:style w:type="paragraph" w:default="1" w:styleId="Normal">
    <w:name w:val="Normal"/>
  </w:style>
</w:styles>"#;

/// Word fills a package with no styles part from its own built-in defaults:
/// every docxide-pdf reference of that shape embeds `Aptos` at 12pt for a run
/// that states no `w:rFonts` or `w:sz` (issue #2215). A styles part keeps
/// #1196's serif instead, at #3009's 11pt without a `w:rPrDefault` and at #2234's
/// 10pt with an empty one, and direct formatting still wins over the built-in
/// defaults.
#[test]
fn a_package_without_a_styles_part_takes_words_built_in_run_defaults() {
    let body_xml = r#"<w:p><w:r><w:t>Plain words</w:t></w:r></w:p>
      <w:p><w:r><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="20"/></w:rPr><w:t>Own face</w:t></w:r></w:p>
      <w:p><w:r><w:rPr><w:sz w:val="32"/></w:rPr><w:t>Own size</w:t></w:r></w:p>"#;

    let data = build_docx_without_styles_part(body_xml, None);
    let (doc, _warnings) = DocxParser
        .parse(&data, &ConvertOptions::default())
        .expect("the package without a styles part parses");
    for (text, family, size) in [
        ("Plain words", "Aptos", 12.0),
        ("Own face", "Arial", 10.0),
        ("Own size", "Aptos", 16.0),
    ] {
        let style = &parsed_paragraph_with_text(&doc, text).runs[0].style;
        assert_eq!(
            (style.font_family.as_deref(), style.font_size),
            (Some(family), Some(size)),
            "{text:?} must resolve {family} {size}pt in a package without a styles part"
        );
    }

    for (defaults, size) in [
        ("", 11.0),
        ("<w:docDefaults/>", 11.0),
        ("<w:docDefaults><w:pPrDefault/></w:docDefaults>", 11.0),
        (
            "<w:docDefaults><w:rPrDefault/><w:pPrDefault/></w:docDefaults>",
            10.0,
        ),
    ] {
        let styles_xml =
            STYLES_WITHOUT_DOC_DEFAULTS.replace("<w:style ", &format!("{defaults}<w:style "));
        let styled = super::page_feature_tests::build_docx_with_raw_styles(&styles_xml, body_xml);
        let (doc, _warnings) = DocxParser
            .parse(&styled, &ConvertOptions::default())
            .expect("the package with a styles part parses");
        let style = &parsed_paragraph_with_text(&doc, "Plain words").runs[0].style;
        assert_eq!(
            (style.font_family.as_deref(), style.font_size),
            (Some("Times New Roman"), Some(size)),
            "a styles part with {defaults:?} keeps Word's serif fallback"
        );
    }
}

/// Word's built-in defaults name the theme's minor font, so a package that has
/// a theme part but no styles part takes that face; only the theme-less form
/// is measured (issue #2215), where Word's own theme supplies Aptos.
#[test]
fn a_package_without_a_styles_part_takes_its_themes_minor_font() {
    let theme_xml = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Office Theme">
  <a:themeElements><a:fontScheme name="Office">
    <a:majorFont><a:latin typeface="Cambria"/></a:majorFont>
    <a:minorFont><a:latin typeface="Calibri"/></a:minorFont>
  </a:fontScheme></a:themeElements>
</a:theme>"#;
    let data = build_docx_without_styles_part(
        r#"<w:p><w:r><w:t>Plain words</w:t></w:r></w:p>"#,
        Some(theme_xml),
    );
    let (doc, _warnings) = DocxParser
        .parse(&data, &ConvertOptions::default())
        .expect("the package with only a theme part parses");
    let style = &parsed_paragraph_with_text(&doc, "Plain words").runs[0].style;
    assert_eq!(
        (style.font_family.as_deref(), style.font_size),
        (Some("Calibri"), Some(12.0))
    );
}

/// Word's built-in defaults also space lines at `w:line="278"`
/// `w:lineRule="auto"`. In the issue's reference, 12pt Arial lines with
/// `w:after="0"` and no `w:line` advance 16.00pt and 16.03pt, 1.16 times
/// Arial's 13.80pt line; in docxide-pdf case109, 14pt Times New Roman lines
/// advance 18.75pt and 18.50pt, 1.16 times its 16.10pt line (issue #2215).
/// The multiple applies wherever a paragraph states no `w:line`, in table
/// cells too; a stated rule still wins, and a styles part that states nothing
/// stays single.
#[test]
fn a_package_without_a_styles_part_spaces_lines_at_words_built_in_multiple() {
    let body_xml = r#"<w:p><w:r><w:t>No spacing</w:t></w:r></w:p>
      <w:p><w:pPr><w:spacing w:before="0" w:after="0"/></w:pPr><w:r><w:t>Gapless</w:t></w:r></w:p>
      <w:p><w:pPr><w:spacing w:line="240" w:lineRule="auto"/></w:pPr><w:r><w:t>Single</w:t></w:r></w:p>
      <w:p><w:pPr><w:spacing w:line="300" w:lineRule="exact"/></w:pPr><w:r><w:t>Exact</w:t></w:r></w:p>
      <w:tbl><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc>
        <w:p><w:pPr><w:spacing w:before="0" w:after="0"/></w:pPr><w:r><w:t>In a cell</w:t></w:r></w:p>
      </w:tc></w:tr></w:tbl>"#;
    let built_in_multiple: f64 = 278.0 / 240.0;

    let data = build_docx_without_styles_part(body_xml, None);
    let (doc, _warnings) = DocxParser
        .parse(&data, &ConvertOptions::default())
        .expect("the package without a styles part parses");
    for (text, expected) in [
        ("No spacing", LineSpacing::Proportional(built_in_multiple)),
        ("Gapless", LineSpacing::Proportional(built_in_multiple)),
        ("Single", LineSpacing::Proportional(1.0)),
        ("Exact", LineSpacing::Exact(15.0)),
        ("In a cell", LineSpacing::Proportional(built_in_multiple)),
    ] {
        let actual: Option<LineSpacing> = parsed_paragraph_with_text(&doc, text).style.line_spacing;
        let matches: bool = match (actual, expected) {
            (Some(LineSpacing::Proportional(actual)), LineSpacing::Proportional(expected))
            | (Some(LineSpacing::Exact(actual)), LineSpacing::Exact(expected)) => {
                (actual - expected).abs() < 1e-9
            }
            _ => false,
        };
        assert!(
            matches,
            "{text:?} in a package without a styles part must take {expected:?}, got {actual:?}"
        );
    }
    assert_eq!(
        parsed_paragraph_with_text(&doc, "No spacing")
            .style
            .space_after,
        Some(8.0),
        "the built-in defaults keep their 8pt gap below an unspaced paragraph"
    );

    let styled = super::page_feature_tests::build_docx_with_raw_styles(
        STYLES_WITHOUT_DOC_DEFAULTS,
        body_xml,
    );
    let (doc, _warnings) = DocxParser
        .parse(&styled, &ConvertOptions::default())
        .expect("the package with an empty styles part parses");
    let actual: Option<LineSpacing> = parsed_paragraph_with_text(&doc, "Gapless")
        .style
        .line_spacing;
    assert!(
        actual.is_none(),
        "a styles part that states no line spacing keeps single lines, got {actual:?}"
    );
}

/// The issue's own package: its first-page header run states no face or
/// size, and Word's reference embeds it as Aptos 12pt.
#[test]
fn a_header_run_in_a_package_without_a_styles_part_takes_the_built_in_face() {
    let fixture: &[u8] =
        include_bytes!("../../../../tests/fixtures/docx/docxide/first_header_small_control.docx");
    let (doc, _warnings) = DocxParser
        .parse(fixture, &ConvertOptions::default())
        .expect("the small first-page header fixture parses");
    let Page::Flow(page) = &doc.pages[0] else {
        panic!("Expected FlowPage");
    };
    let header = page
        .first_header
        .as_ref()
        .expect("the fixture has a first-page header");
    let style = header
        .paragraphs
        .iter()
        .flat_map(|paragraph| &paragraph.elements)
        .find_map(|element| match element {
            HFInline::Run(run) if run.text == "Header" => Some(&run.style),
            _ => None,
        })
        .expect("the header story holds the `Header` run");
    assert_eq!(
        (style.font_family.as_deref(), style.font_size),
        (Some("Aptos"), Some(12.0))
    );
}

/// Run defaults in the shape of docxide-pdf's `page-header-*-marker` and
/// `picture-padding-*` styles parts: `w:docDefaults` names a face and a
/// language, `Normal` a face and `w:szCs="24"`, and nothing states a `w:sz`.
fn styles_with_run_defaults(doc_default_run_xml: &str, normal_run_xml: &str) -> String {
    format!(
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:docDefaults>
    <w:rPrDefault><w:rPr>
      <w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/>{doc_default_run_xml}<w:lang w:val="ru-RU"/>
    </w:rPr></w:rPrDefault>
    <w:pPrDefault/>
  </w:docDefaults>
  <w:style w:type="paragraph" w:default="1" w:styleId="Normal">
    <w:name w:val="Normal"/>
    <w:rPr><w:rFonts w:ascii="Tahoma" w:hAnsi="Tahoma"/>{normal_run_xml}<w:szCs w:val="24"/></w:rPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="Caption">
    <w:name w:val="caption"/>
    <w:basedOn w:val="Normal"/>
    <w:rPr><w:i/></w:rPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="Large">
    <w:name w:val="Large"/>
    <w:basedOn w:val="Normal"/>
    <w:rPr><w:sz w:val="28"/></w:rPr>
  </w:style>
  <w:style w:type="character" w:styleId="Strong">
    <w:name w:val="Strong"/>
    <w:rPr><w:b/></w:rPr>
  </w:style>
</w:styles>"#
    )
}

/// Word sets a run at 10pt — `w:sz`'s 20 half-points — when nothing in its
/// cascade states a size: not the run, its character style, its paragraph
/// style chain or `w:docDefaults`. docxide-pdf's Word references embed such
/// runs as Tahoma 10, where Typst's own 11pt applied; `w:szCs` sizes only
/// complex-script text, so Normal's `w:szCs="24"` does not make them 12pt
/// (issue #2234). A size stated at any level still wins, and the document
/// default text style carries the same 10pt.
#[test]
fn a_run_whose_cascade_states_no_size_takes_words_ten_point_default() {
    let body_xml = r#"<w:p><w:r><w:t>Plain words</w:t></w:r></w:p>
      <w:p><w:pPr><w:pStyle w:val="Caption"/></w:pPr><w:r><w:t>Caption words</w:t></w:r></w:p>
      <w:p><w:r><w:rPr><w:rStyle w:val="Strong"/></w:rPr><w:t>Strong words</w:t></w:r></w:p>
      <w:p><w:pPr><w:pStyle w:val="Large"/></w:pPr><w:r><w:t>Large words</w:t></w:r></w:p>
      <w:p><w:r><w:rPr><w:sz w:val="32"/></w:rPr><w:t>Own size</w:t></w:r></w:p>
      <w:tbl><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc>
        <w:p><w:r><w:t>In a cell</w:t></w:r></w:p>
      </w:tc></w:tr></w:tbl>"#;
    let parse = |styles_xml: &str| -> Document {
        let data = super::page_feature_tests::build_docx_with_raw_styles(styles_xml, body_xml);
        DocxParser
            .parse(&data, &ConvertOptions::default())
            .expect("the package parses")
            .0
    };

    let unstated = parse(&styles_with_run_defaults("", ""));
    for (text, size) in [
        ("Plain words", 10.0),
        ("Caption words", 10.0),
        ("Strong words", 10.0),
        ("Large words", 14.0),
        ("Own size", 16.0),
        ("In a cell", 10.0),
    ] {
        assert_eq!(
            parsed_paragraph_with_text(&unstated, text).runs[0]
                .style
                .font_size,
            Some(size),
            "{text:?} must resolve {size}pt when nothing above it states a w:sz"
        );
    }
    assert_eq!(
        unstated
            .styles
            .default_text
            .as_ref()
            .and_then(|style| style.font_size),
        Some(10.0),
        "the document default text style must carry Word's unstated size"
    );

    for (doc_default_run_xml, normal_run_xml, size) in [
        (r#"<w:sz w:val="22"/>"#, "", 11.0),
        ("", r#"<w:sz w:val="24"/>"#, 12.0),
        (r#"<w:sz w:val="18"/>"#, r#"<w:sz w:val="26"/>"#, 13.0),
    ] {
        let stated = parse(&styles_with_run_defaults(
            doc_default_run_xml,
            normal_run_xml,
        ));
        for text in ["Plain words", "Caption words", "Strong words", "In a cell"] {
            assert_eq!(
                parsed_paragraph_with_text(&stated, text).runs[0]
                    .style
                    .font_size,
                Some(size),
                "{text:?} must keep the stated {size}pt (docDefaults \
                 {doc_default_run_xml:?}, Normal {normal_run_xml:?})"
            );
        }
    }
}

/// A heading whose style states no size has that of the document (issue #2176).
#[test]
fn a_bare_heading_has_the_size_of_the_document() {
    let heading_style = r#"<w:style w:type="paragraph" w:styleId="Heading1">
    <w:name w:val="heading 1"/>
    <w:basedOn w:val="Normal"/>
    <w:pPr><w:outlineLvl w:val="0"/></w:pPr>
  </w:style>
</w:styles>"#;
    let body_xml = r#"<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>Bare heading</w:t></w:r></w:p>"#;
    for (doc_default_run_xml, size) in [("", 10.0), (r#"<w:sz w:val="22"/>"#, 11.0)] {
        let styles_xml =
            styles_with_run_defaults(doc_default_run_xml, "").replace("</w:styles>", heading_style);
        let data = super::page_feature_tests::build_docx_with_raw_styles(&styles_xml, body_xml);
        let (doc, _warnings) = DocxParser
            .parse(&data, &ConvertOptions::default())
            .expect("the heading package parses");
        assert_eq!(
            parsed_paragraph_with_text(&doc, "Bare heading").runs[0]
                .style
                .font_size,
            Some(size),
            "a bare Heading1 under docDefaults {doc_default_run_xml:?} must resolve {size}pt"
        );
    }
}

#[test]
fn test_paragraph_shading_extracted_as_background() {
    // Word paints w:pPr/w:shd behind the whole paragraph (code blocks in
    // the CLI-manual fixture); the fill must reach the IR (issue #351).
    let document_xml = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
    <w:p>
      <w:pPr><w:shd w:val="clear" w:fill="F4F4F4"/></w:pPr>
      <w:r><w:t>$ cargo install office2pdf-cli</w:t></w:r>
    </w:p>
    <w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr>
  </w:body>
</w:document>"#;
    let data = build_docx_with_columns(document_xml);

    let parser = DocxParser;
    let (doc, _warnings) = parser.parse(&data, &ConvertOptions::default()).unwrap();
    let para = first_paragraph(&doc);

    assert_eq!(para.style.background, Some(Color::new(0xF4, 0xF4, 0xF4)));
}

#[test]
fn test_paragraph_bottom_border_extracted() {
    // w:pBdr bottom rules (resume header underline, letterhead frames) must
    // reach the IR with Word's eighth-point width unit (issue #368).
    let mut ruled = docx_rs::Paragraph::new().add_run(docx_rs::Run::new().add_text("JAMIE PARKER"));
    ruled.property = ruled.property.set_borders(
        docx_rs::ParagraphBorders::with_empty().set(
            docx_rs::ParagraphBorder::new(docx_rs::ParagraphBorderPosition::Bottom)
                .val(docx_rs::BorderType::Single)
                .size(6)
                .color("1E2761"),
        ),
    );
    let data = build_docx_bytes(vec![ruled]);

    let parser = DocxParser;
    let (doc, _warnings) = parser.parse(&data, &ConvertOptions::default()).unwrap();
    let para = first_paragraph(&doc);

    let border = para.style.border.as_ref().expect("border must be parsed");
    let bottom = border.bottom.as_ref().expect("bottom side present");
    assert_eq!(bottom.width, 0.75, "w:sz is eighths of a point");
    assert_eq!(bottom.color, Color::new(0x1E, 0x27, 0x61));
    assert_eq!(bottom.style, BorderLineStyle::Solid);
    assert!(border.top.is_none());
}

/// `w:docDefaults` carrying the justification, line spacing, and space-after a
/// generated document states once for its whole body.
const DOC_DEFAULT_STYLES_XML: &str = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:docDefaults>
    <w:pPrDefault>
      <w:pPr>
        <w:spacing w:after="100" w:line="278" w:lineRule="auto"/>
        <w:jc w:val="both"/>
      </w:pPr>
    </w:pPrDefault>
  </w:docDefaults>
  <w:style w:type="paragraph" w:styleId="Heading1">
    <w:name w:val="Heading 1"/>
    <w:pPr><w:spacing w:after="150"/><w:jc w:val="left"/><w:outlineLvl w:val="0"/></w:pPr>
  </w:style>
</w:styles>"#;

fn doc_default_paragraph(document_xml: &str) -> Paragraph {
    let data = build_docx_with_styles_xml(document_xml, DOC_DEFAULT_STYLES_XML);
    let (doc, _warnings) = DocxParser.parse(&data, &ConvertOptions::default()).unwrap();
    let Page::Flow(flow) = &doc.pages[0] else {
        panic!("expected flow page");
    };
    let Block::Paragraph(paragraph) = flow
        .content
        .iter()
        .find(|block| matches!(block, Block::Paragraph(_)))
        .expect("paragraph")
    else {
        unreachable!()
    };
    paragraph.clone()
}

fn proportional_line_spacing(style: &ParagraphStyle) -> Option<f64> {
    match style.line_spacing {
        Some(LineSpacing::Proportional(factor)) => Some(factor),
        _ => None,
    }
}

#[test]
fn test_doc_default_paragraph_properties_reach_a_paragraph_without_a_style() {
    // w:docDefaults/w:pPrDefault sits below every named style and below the
    // w:default="1" style. Reading only w:rPrDefault left a document that
    // states its body layout there ragged, single-spaced, and gapless, which
    // repaginated the technical brief from 39 pages to 31 (issue #574).
    let paragraph = doc_default_paragraph(
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body><w:p><w:r><w:t>본문 문단</w:t></w:r></w:p></w:body>
</w:document>"#,
    );

    assert_eq!(
        paragraph.style.alignment,
        Some(Alignment::Justify),
        "w:pPrDefault w:jc=both must reach a paragraph with no pStyle"
    );
    assert_eq!(
        paragraph.style.space_after,
        Some(5.0),
        "w:pPrDefault w:after=100 twips must reach a paragraph with no pStyle"
    );
    assert_eq!(
        proportional_line_spacing(&paragraph.style),
        Some(278.0 / 240.0),
        "w:pPrDefault w:line=278 auto must reach a paragraph with no pStyle"
    );
}

#[test]
fn test_named_style_overrides_doc_defaults_but_inherits_what_it_does_not_state() {
    // A named style states only what it changes. Heading1 here sets its own
    // alignment and space-after, so those win, but it states no line spacing
    // and must still inherit the document default's (issue #574).
    let paragraph = doc_default_paragraph(
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
    <w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>1. 개요</w:t></w:r></w:p>
  </w:body>
</w:document>"#,
    );

    assert_eq!(
        paragraph.style.alignment,
        Some(Alignment::Left),
        "the style's own w:jc must win over the document default"
    );
    assert_eq!(
        paragraph.style.space_after,
        Some(7.5),
        "the style's own 150 twips must win over the document default's 100"
    );
    assert_eq!(
        proportional_line_spacing(&paragraph.style),
        Some(278.0 / 240.0),
        "the line spacing the style does not state must come from w:pPrDefault"
    );
}

#[test]
fn test_direct_paragraph_formatting_overrides_doc_defaults() {
    // Direct w:pPr sits above both the style and the document default.
    let paragraph = doc_default_paragraph(
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
    <w:p>
      <w:pPr><w:spacing w:after="240" w:line="480" w:lineRule="auto"/><w:jc w:val="center"/></w:pPr>
      <w:r><w:t>가운데 문단</w:t></w:r>
    </w:p>
  </w:body>
</w:document>"#,
    );

    assert_eq!(paragraph.style.alignment, Some(Alignment::Center));
    assert_eq!(paragraph.style.space_after, Some(12.0));
    assert_eq!(proportional_line_spacing(&paragraph.style), Some(2.0));
}

#[test]
fn test_tracked_insertion_renders_and_tracked_deletion_does_not() {
    // Word's final view — "No Markup", and what accepting every revision
    // produces — keeps w:ins content and drops w:del content. Both were
    // falling through the paragraph child match, so an accepted insertion
    // vanished from the output along with the deletion (issue #583).
    let document_xml = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
    <w:p>
      <w:r><w:t xml:space="preserve">v0.6.4 기준 </w:t></w:r>
      <w:del w:id="901" w:author="문서 검토자" w:date="2026-07-26T10:00:00Z">
        <w:r><w:delText xml:space="preserve">기능 목록 재확인</w:delText></w:r>
      </w:del>
      <w:ins w:id="902" w:author="문서 검토자" w:date="2026-07-26T10:05:00Z">
        <w:r><w:t xml:space="preserve">기능·품질 지표 실측값 반영</w:t></w:r>
      </w:ins>
    </w:p>
  </w:body>
</w:document>"#;

    let data = build_docx_with_columns(document_xml);
    let (doc, _warnings) = DocxParser.parse(&data, &ConvertOptions::default()).unwrap();
    let Page::Flow(flow) = &doc.pages[0] else {
        panic!("expected flow page");
    };
    let Block::Paragraph(paragraph) = flow
        .content
        .iter()
        .find(|block| matches!(block, Block::Paragraph(_)))
        .expect("paragraph")
    else {
        unreachable!()
    };

    let text: String = paragraph
        .runs
        .iter()
        .map(|run| run.text.as_str())
        .collect::<String>();

    assert!(
        text.contains("기능·품질 지표 실측값 반영"),
        "the tracked insertion is ordinary final-document text: {text:?}"
    );
    assert!(
        !text.contains("기능 목록 재확인"),
        "the tracked deletion is not in the final document: {text:?}"
    );
    assert!(
        text.starts_with("v0.6.4 기준"),
        "the untracked run keeps its place: {text:?}"
    );
}

#[test]
fn test_tracked_move_keeps_its_destination_and_drops_its_origin() {
    // A tracked move is both kinds of revision at once: Word's final view
    // shows the text where it was moved to (w:moveTo) and not where it came
    // from (w:moveFrom). docx-rs reads both as their own paragraph children,
    // so falling through the child match dropped the destination as well.
    let document_xml = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
    <w:p>
      <w:moveToRangeStart w:id="905" w:author="Reviewer" w:date="2026-09-13T10:00:00Z" w:name="move1"/>
      <w:moveTo w:id="906" w:author="Reviewer" w:date="2026-09-13T10:00:00Z">
        <w:r><w:t xml:space="preserve">Quarterly summary</w:t></w:r>
      </w:moveTo>
      <w:moveToRangeEnd w:id="905"/>
    </w:p>
    <w:p>
      <w:r><w:t xml:space="preserve">Revenue grew. </w:t></w:r>
      <w:moveFromRangeStart w:id="907" w:author="Reviewer" w:date="2026-09-13T10:00:00Z" w:name="move1"/>
      <w:moveFrom w:id="908" w:author="Reviewer" w:date="2026-09-13T10:00:00Z">
        <w:r><w:t xml:space="preserve">Quarterly summary</w:t></w:r>
      </w:moveFrom>
      <w:moveFromRangeEnd w:id="907"/>
    </w:p>
  </w:body>
</w:document>"#;

    let data = build_docx_with_columns(document_xml);
    let (doc, _warnings) = DocxParser.parse(&data, &ConvertOptions::default()).unwrap();
    let Page::Flow(flow) = &doc.pages[0] else {
        panic!("expected flow page");
    };
    let paragraph_texts: Vec<String> = flow
        .content
        .iter()
        .filter_map(|block| match block {
            Block::Paragraph(paragraph) => Some(
                paragraph
                    .runs
                    .iter()
                    .map(|run| run.text.as_str())
                    .collect::<String>(),
            ),
            _ => None,
        })
        .collect();

    assert_eq!(
        paragraph_texts.len(),
        2,
        "both paragraphs remain: {paragraph_texts:?}"
    );
    assert_eq!(
        paragraph_texts[0], "Quarterly summary",
        "the move destination is final-document text"
    );
    assert_eq!(
        paragraph_texts[1].trim_end(),
        "Revenue grew.",
        "the move origin is not in the final document"
    );
}

#[test]
fn test_insertion_that_was_later_deleted_is_dropped() {
    // A w:del nested inside a w:ins is text that was inserted and then
    // deleted again, so the final document does not contain it (issue #583).
    let document_xml = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
    <w:p>
      <w:r><w:t xml:space="preserve">남는 문장</w:t></w:r>
      <w:ins w:id="903" w:author="검토자" w:date="2026-07-26T10:05:00Z">
        <w:del w:id="904" w:author="검토자" w:date="2026-07-26T10:06:00Z">
          <w:r><w:delText xml:space="preserve">되돌린 문장</w:delText></w:r>
        </w:del>
      </w:ins>
    </w:p>
  </w:body>
</w:document>"#;

    let data = build_docx_with_columns(document_xml);
    let (doc, _warnings) = DocxParser.parse(&data, &ConvertOptions::default()).unwrap();
    let Page::Flow(flow) = &doc.pages[0] else {
        panic!("expected flow page");
    };
    let Block::Paragraph(paragraph) = flow
        .content
        .iter()
        .find(|block| matches!(block, Block::Paragraph(_)))
        .expect("paragraph")
    else {
        unreachable!()
    };

    let text: String = paragraph
        .runs
        .iter()
        .map(|run| run.text.as_str())
        .collect::<String>();

    assert_eq!(text, "남는 문장");
}

#[test]
fn test_tracked_changes_resolve_the_same_way_in_a_footer() {
    // A header or footer resolves to the final view like the body does; the
    // two loops share one flattening so they cannot drift (issue #583).
    let data = std::fs::read(concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/../../tests/fixtures/docx/office2pdf_technical_brief_ko.docx"
    ))
    .expect("fixture");
    let (doc, _warnings) = DocxParser.parse(&data, &ConvertOptions::default()).unwrap();

    // The brief's footers carry a PAGE and a NUMPAGES field, which travel the
    // same match as the tracked-change variants.
    let footer_fields: usize = doc
        .pages
        .iter()
        .filter_map(|page| match page {
            Page::Flow(flow) => flow.footer.as_ref(),
            _ => None,
        })
        .flat_map(|footer| footer.paragraphs.iter())
        .flat_map(|paragraph| paragraph.elements.iter())
        .filter(|element| {
            matches!(
                element,
                crate::ir::HFInline::PageNumber(_) | crate::ir::HFInline::TotalPages(_)
            )
        })
        .count();

    assert!(
        footer_fields >= 12,
        "every section's footer keeps its PAGE and NUMPAGES fields, got {footer_fields}"
    );
}

#[test]
fn test_header_and_footer_runs_inherit_the_document_default_run_style() {
    // Header and footer parts are read before the stylesheet is, so their runs
    // were left with only what they state themselves and fell through to the
    // renderer's own family and size. Word resolves them through the same run
    // cascade as the body (issue #578).
    let data = std::fs::read(concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/../../tests/fixtures/docx/office2pdf_technical_brief_ko.docx"
    ))
    .expect("fixture");
    let (doc, _warnings) = DocxParser.parse(&data, &ConvertOptions::default()).unwrap();

    let Page::Flow(flow) = doc
        .pages
        .iter()
        .find(|page| matches!(page, Page::Flow(flow) if flow.header.is_some()))
        .expect("a section with a header")
    else {
        unreachable!()
    };
    let header = flow.header.as_ref().expect("header");

    // The brief's `w:rPrDefault` names Calibri at 10pt. The header's first run
    // states a colour, a weight, and 8pt, but no family.
    let styled_run = header
        .paragraphs
        .iter()
        .flat_map(|paragraph| paragraph.elements.iter())
        .find_map(|element| match element {
            crate::ir::HFInline::Run(run) if !run.text.trim().is_empty() => Some(&run.style),
            _ => None,
        })
        .expect("a header text run");

    assert_eq!(
        styled_run.font_family.as_deref(),
        Some("Calibri"),
        "the family the run does not state comes from w:rPrDefault"
    );
    assert_eq!(
        styled_run.font_size,
        Some(8.0),
        "the size the run does state still wins"
    );

    let footer = flow.footer.as_ref().expect("footer");
    let page_number_style = footer
        .paragraphs
        .iter()
        .flat_map(|paragraph| paragraph.elements.iter())
        .find_map(|element| match element {
            crate::ir::HFInline::PageNumber(style) => Some(style),
            _ => None,
        })
        .expect("a PAGE field");

    assert_eq!(
        page_number_style.font_family.as_deref(),
        Some("Calibri"),
        "a PAGE field resolves through the same cascade as the literals beside it"
    );
}

#[test]
fn test_footnote_text_resolves_its_paragraph_style_and_run_properties() {
    // A note is read before the stylesheet is, so its runs used to arrive as
    // one unstyled string and rendered at the engine's own footnote size and
    // face. Word resolves them through the same cascade as the body: the
    // note's w:pStyle supplies what the runs leave unstated (issue #580).
    let data = std::fs::read(concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/../../tests/fixtures/docx/office2pdf_technical_brief_ko.docx"
    ))
    .expect("fixture");
    let (doc, _warnings) = DocxParser.parse(&data, &ConvertOptions::default()).unwrap();

    let note_runs: Vec<&Run> = doc
        .pages
        .iter()
        .filter_map(|page| match page {
            Page::Flow(flow) => Some(flow),
            _ => None,
        })
        .flat_map(|flow| flow.content.iter())
        .filter_map(|block| match block {
            Block::Paragraph(paragraph) => Some(paragraph),
            _ => None,
        })
        .flat_map(|paragraph| paragraph.runs.iter())
        .filter_map(|run| run.footnote.as_ref())
        .flat_map(|note| &note.content)
        .filter(|run| run.text != NOTE_NUMBER_CHAR.to_string())
        .collect();

    assert!(!note_runs.is_empty(), "the brief carries footnotes");

    // `FootnoteBody` sets `w:sz="16"` and `w:color="404040"`, and inherits the
    // document default family.
    for note_run in &note_runs {
        assert_eq!(
            note_run.style.font_size,
            Some(8.0),
            "the note's style sets 8pt: {:?}",
            note_run.text
        );
        assert_eq!(
            note_run
                .style
                .color
                .map(|color| (color.r, color.g, color.b)),
            Some((0x40, 0x40, 0x40)),
            "the note's style sets #404040: {:?}",
            note_run.text
        );
        assert_eq!(
            note_run.style.font_family.as_deref(),
            Some("Calibri"),
            "the family the note does not state comes from the document default"
        );
    }
}

#[test]
fn test_footnote_run_properties_override_the_notes_style() {
    // A run inside a note states its own properties over the note's style.
    let document_xml = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body><w:p><w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr>
    <w:footnoteReference w:id="2"/></w:r></w:p></w:body>
</w:document>"#;
    let footnotes_xml = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:footnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:footnote w:id="2">
    <w:p>
      <w:pPr><w:pStyle w:val="FootnoteBody"/></w:pPr>
      <w:r><w:t xml:space="preserve">보통 </w:t></w:r>
      <w:r><w:rPr><w:b/><w:sz w:val="24"/></w:rPr><w:t xml:space="preserve">강조</w:t></w:r>
    </w:p>
  </w:footnote>
</w:footnotes>"#;
    let styles_xml = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:style w:type="paragraph" w:styleId="FootnoteBody">
    <w:name w:val="Footnote Body"/>
    <w:rPr><w:sz w:val="16"/></w:rPr>
  </w:style>
</w:styles>"#;

    let data = build_docx_with_notes_xml(document_xml, styles_xml, footnotes_xml);
    let (doc, _warnings) = DocxParser.parse(&data, &ConvertOptions::default()).unwrap();
    let Page::Flow(flow) = &doc.pages[0] else {
        panic!("expected flow page");
    };
    let note: &Vec<Run> = flow
        .content
        .iter()
        .filter_map(|block| match block {
            Block::Paragraph(paragraph) => Some(paragraph),
            _ => None,
        })
        .flat_map(|paragraph| paragraph.runs.iter())
        .find_map(|run| Some(&run.footnote.as_ref()?.content))
        .expect("a footnote");

    assert_eq!(note.len(), 2, "both runs survive: {note:?}");
    assert_eq!(note[0].text, "보통 ");
    assert_eq!(note[0].style.font_size, Some(8.0), "from the note's style");
    assert_eq!(note[1].text, "강조");
    assert_eq!(
        note[1].style.font_size,
        Some(12.0),
        "the run's own size wins"
    );
    assert_eq!(note[1].style.bold, Some(true), "the run's own weight wins");
}

#[test]
fn a_footnote_run_has_the_format_of_its_character_style_and_its_lines() {
    let document_xml = r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:footnoteReference w:id="2"/></w:r></w:p></w:body></w:document>"#;
    let footnotes_xml = r#"<w:footnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:footnote w:id="2"><w:p><w:pPr><w:pStyle w:val="Note"/></w:pPr>
        <w:r><w:rPr><w:rStyle w:val="Title"/></w:rPr><w:t>Harbour rules</w:t></w:r>
        <w:r><w:rPr><w:rStyle w:val="Title"/><w:i w:val="0"/><w:vertAlign w:val="baseline"/><w:u w:val="single"/></w:rPr><w:t>, page 4</w:t></w:r>
        <w:r><w:rPr><w:strike/><w:highlight w:val="yellow"/><w:caps/><w:spacing w:val="20"/></w:rPr><w:t>, 1998</w:t></w:r>
    </w:p></w:footnote></w:footnotes>"#;
    let styles_xml = r#"<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
        <w:style w:type="paragraph" w:styleId="Note"><w:name w:val="Note"/><w:rPr><w:sz w:val="16"/></w:rPr></w:style>
        <w:style w:type="character" w:styleId="Title"><w:name w:val="Title Cited"/><w:rPr><w:i/><w:color w:val="804000"/><w:vertAlign w:val="superscript"/></w:rPr></w:style>
    </w:styles>"#;
    let data = build_docx_with_notes_xml(document_xml, styles_xml, footnotes_xml);
    let (doc, _warnings) = DocxParser.parse(&data, &ConvertOptions::default()).unwrap();
    let Page::Flow(flow) = &doc.pages[0] else {
        panic!("expected flow page");
    };
    let note: &Vec<Run> = flow
        .content
        .iter()
        .find_map(|block| match block {
            Block::Paragraph(paragraph) => paragraph
                .runs
                .iter()
                .find_map(|run| Some(&run.footnote.as_ref()?.content)),
            _ => None,
        })
        .expect("a footnote");
    let [title, page, year] = note.as_slice() else {
        panic!("three runs, got {note:?}");
    };

    let brown = Some(Color::new(0x80, 0x40, 0));
    assert_eq!((title.style.italic, title.style.color), (Some(true), brown));
    assert!(title.style.vertical_align.is_some());
    assert_eq!((page.style.italic, page.style.color), (Some(false), brown));
    assert_eq!(page.style.underline, Some(true));
    assert_eq!(page.style.vertical_align, None);
    assert_eq!(year.style.strikethrough, Some(true));
    assert_eq!(year.style.highlight, Some(Color::new(255, 255, 0)));
    assert_eq!(year.style.all_caps, Some(true));
    assert_eq!(year.style.letter_spacing, Some(1.0));
    assert!(note.iter().all(|run| run.style.font_size == Some(8.0)));
}

/// Word draws an inline picture of a note in its line (issue #3045).
#[test]
fn a_picture_of_a_footnote_stands_between_the_text_around_it() {
    let document_xml = r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:footnoteReference w:id="2"/></w:r></w:p></w:body></w:document>"#;
    let drawing = |uri: &str| -> String {
        format!(
            r#"<w:drawing><wp:inline><wp:extent cx="762000" cy="381000"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/{uri}"><pic:pic><pic:blipFill><a:blip r:embed="rId7"/><a:srcRect l="25000"/></pic:blipFill></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing>"#
        )
    };
    let footnotes_xml: String = format!(
        r#"<w:footnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><w:footnote w:id="2"><w:p><w:del w:id="1" w:author="A"><w:r>{picture}</w:r></w:del><w:r><w:t xml:space="preserve">Seal </w:t>{picture}<w:t xml:space="preserve"> of 1998</w:t></w:r><w:r>{group}</w:r></w:p></w:footnote></w:footnotes>"#,
        picture = drawing("picture"),
        group = drawing("wordprocessingGroup"),
    );
    let relationships = br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId7" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/seal.bmp"/></Relationships>"#;
    let data = build_docx_with_notes_and_parts(
        document_xml,
        r#"<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"/>"#,
        &footnotes_xml,
        &[
            ("word/_rels/footnotes.xml.rels", relationships),
            ("word/media/seal.bmp", &super::image_tests::make_test_bmp()),
        ],
    );
    let (doc, _warnings) = DocxParser.parse(&data, &ConvertOptions::default()).unwrap();
    let Page::Flow(flow) = &doc.pages[0] else {
        panic!("expected flow page");
    };
    let note: &Vec<Run> = flow
        .content
        .iter()
        .find_map(|block| match block {
            Block::Paragraph(paragraph) => paragraph
                .runs
                .iter()
                .find_map(|run| Some(&run.footnote.as_ref()?.content)),
            _ => None,
        })
        .expect("a footnote");

    let [before, picture, after] = note.as_slice() else {
        panic!("text, picture and text, got {note:?}");
    };
    assert_eq!(
        (before.text.as_str(), after.text.as_str()),
        ("Seal ", " of 1998")
    );
    let seal = picture.inline_box.as_deref().expect("a picture");
    assert_eq!((seal.width, seal.height), (60.0, 30.0));
    let [Block::Image(image)] = seal.content.as_slice() else {
        panic!("one picture, got {:?}", seal.content);
    };
    assert_eq!(image.format, crate::ir::ImageFormat::Png);
    assert_eq!(image.crop.map(|crop| crop.left), Some(0.25));
}

#[test]
fn test_section_page_numbering_restarts_and_picks_its_numerals() {
    // A front matter that restarts at `i` states both the restart and the
    // format in w:pgNumType. office2pdf read neither and warned that it was
    // falling back to one global decimal counter (issue #582).
    let data = std::fs::read(concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/../../tests/fixtures/docx/office2pdf_technical_brief_ko.docx"
    ))
    .expect("fixture");
    let (doc, warnings) = DocxParser.parse(&data, &ConvertOptions::default()).unwrap();

    let numbering: Vec<Option<crate::ir::PageNumbering>> = doc
        .pages
        .iter()
        .filter_map(|page| match page {
            Page::Flow(flow) => Some(flow.page_numbering),
            _ => None,
        })
        .collect();

    // The cover states nothing, the front matter restarts at i, the body
    // restarts at 1 in decimal.
    assert_eq!(
        numbering[1],
        Some(crate::ir::PageNumbering {
            start: Some(1),
            format: crate::ir::PageNumberFormat::LowerRoman,
            first_page_parity: None,
        }),
        "the front matter restarts at i"
    );
    assert_eq!(
        numbering[2],
        Some(crate::ir::PageNumbering {
            start: Some(1),
            format: crate::ir::PageNumberFormat::Decimal,
            first_page_parity: None,
        }),
        "the body restarts at 1 in decimal"
    );

    assert!(
        !warnings.iter().any(|warning| matches!(
            warning,
            crate::error::ConvertWarning::FallbackUsed { from, .. }
                if from == "section page number restart"
        )),
        "the restart is no longer a fallback: {warnings:?}"
    );
}

#[test]
fn test_seq_fields_number_captions_in_document_order() {
    // Word keeps a caption's number in a SEQ field, not in its text. Dropping
    // the field left every caption in the brief without one (issue #577).
    let data = std::fs::read(concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/../../tests/fixtures/docx/office2pdf_technical_brief_ko.docx"
    ))
    .expect("fixture");
    let (doc, _warnings) = DocxParser.parse(&data, &ConvertOptions::default()).unwrap();

    let caption_text = |lead: &str| -> Vec<String> {
        doc.pages
            .iter()
            .filter_map(|page| match page {
                Page::Flow(flow) => Some(flow),
                _ => None,
            })
            .flat_map(|flow| flow.content.iter())
            .filter_map(|block| match block {
                Block::Paragraph(paragraph) => Some(paragraph),
                Block::Caption(caption) => Some(&caption.paragraph),
                _ => None,
            })
            .map(|paragraph| {
                paragraph
                    .runs
                    .iter()
                    .map(|run| run.text.as_str())
                    .collect::<String>()
            })
            // A caption leads with the label and the field's number; the
            // contents-page headings share the label but not a number.
            .filter(|text| {
                text.strip_prefix(lead)
                    .is_some_and(|rest| rest.starts_with(|c: char| c.is_ascii_digit()))
            })
            .collect()
    };

    let tables = caption_text("표 ");
    let figures = caption_text("그림 ");
    assert_eq!(tables.len(), 33, "every table caption: {tables:?}");
    assert_eq!(figures.len(), 5, "every figure caption: {figures:?}");

    // Each identifier counts from one, independently, in document order.
    for (index, caption) in tables.iter().enumerate() {
        assert!(
            caption.starts_with(&format!("표 {}", index + 1)),
            "table caption {} reads {caption:?}",
            index + 1
        );
    }
    for (index, caption) in figures.iter().enumerate() {
        assert!(
            caption.starts_with(&format!("그림 {}", index + 1)),
            "figure caption {} reads {caption:?}",
            index + 1
        );
    }
}

#[test]
fn test_east_asian_font_family_survives_beside_the_latin_one() {
    // Word shapes a run's Latin codepoints with w:ascii and its East Asian
    // ones with w:eastAsia. Collapsing the two into one family dropped
    // whichever came second, so Hangul was shaped by falling back from the
    // Latin family instead (issue #575).
    let data = std::fs::read(concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/../../tests/fixtures/docx/office2pdf_technical_brief_ko.docx"
    ))
    .expect("fixture");
    let (doc, _warnings) = DocxParser.parse(&data, &ConvertOptions::default()).unwrap();

    let body_run = doc
        .pages
        .iter()
        .filter_map(|page| match page {
            Page::Flow(flow) => Some(flow),
            _ => None,
        })
        .flat_map(|flow| flow.content.iter())
        .filter_map(|block| match block {
            Block::Paragraph(paragraph) => Some(paragraph),
            _ => None,
        })
        .flat_map(|paragraph| paragraph.runs.iter())
        .find(|run| run.text.contains("문서 변환은"))
        .expect("a body run");

    assert_eq!(
        body_run.style.font_family.as_deref(),
        Some("Calibri"),
        "the Latin family is unchanged"
    );
    assert_eq!(
        body_run.style.east_asian_font_family.as_deref(),
        Some("맑은 고딕"),
        "the East Asian family survives beside it"
    );
}

#[test]
fn test_dirty_toc_field_becomes_a_contents_block() {
    // A generated document ships its TOC field empty for Word to fill on
    // open, so the paragraph holding it has no text and the contents page
    // came out blank (issue #576).
    let data = std::fs::read(concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/../../tests/fixtures/docx/office2pdf_technical_brief_ko.docx"
    ))
    .expect("fixture");
    let (doc, _warnings) = DocxParser.parse(&data, &ConvertOptions::default()).unwrap();

    let contents: Vec<&crate::ir::TableOfContents> = doc
        .pages
        .iter()
        .filter_map(|page| match page {
            Page::Flow(flow) => Some(flow),
            _ => None,
        })
        .flat_map(|flow| flow.content.iter())
        .filter_map(|block| match block {
            Block::TableOfContents(contents) => Some(contents),
            _ => None,
        })
        .collect();

    assert_eq!(
        contents,
        vec![
            &crate::ir::TableOfContents::Headings { depth: 3 },
            &crate::ir::TableOfContents::Captions {
                identifier: "Figure".to_string()
            },
            &crate::ir::TableOfContents::Captions {
                identifier: "Table".to_string()
            },
        ],
        "the brief's three dirty fields each become the list they name"
    );
}

#[test]
fn test_seq_captions_become_caption_blocks_a_list_can_collect() {
    // A `TOC \a` list collects the paragraphs a `SEQ` identifier numbers, so
    // those paragraphs are marked as they are parsed rather than matched by
    // their text afterwards (issue #576).
    let data = std::fs::read(concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/../../tests/fixtures/docx/office2pdf_technical_brief_ko.docx"
    ))
    .expect("fixture");
    let (doc, _warnings) = DocxParser.parse(&data, &ConvertOptions::default()).unwrap();

    let captions: Vec<&crate::ir::Caption> = doc
        .pages
        .iter()
        .filter_map(|page| match page {
            Page::Flow(flow) => Some(flow),
            _ => None,
        })
        .flat_map(|flow| flow.content.iter())
        .filter_map(|block| match block {
            Block::Caption(caption) => Some(caption),
            _ => None,
        })
        .collect();

    let figures: Vec<&crate::ir::Caption> = captions
        .iter()
        .copied()
        .filter(|caption| caption.identifier == "Figure")
        .collect();
    let tables: Vec<&crate::ir::Caption> = captions
        .iter()
        .copied()
        .filter(|caption| caption.identifier == "Table")
        .collect();

    assert_eq!(figures.len(), 5, "every figure caption is collectable");
    assert_eq!(tables.len(), 33, "every table caption is collectable");

    // Word lists a caption without the label and number that precede it.
    assert_eq!(tables[0].entry_text, "문서 서지 정보");
    assert!(
        !tables[0].entry_text.starts_with("표"),
        "the list entry drops the label and the field's number: {:?}",
        tables[0].entry_text
    );
    assert!(
        tables[0].paragraph.runs.iter().any(|run| run.text == "1"),
        "the caption itself keeps its number"
    );
}

// ----- Pair kerning (issue #628) -----

#[test]
fn test_run_without_kern_element_resolves_to_never_kerned() {
    // Word writes no `w:kern` unless the user turns kerning on, and every
    // English business mock is written that way — so every glyph advances by
    // its nominal width.
    let data = build_docx_bytes(vec![
        docx_rs::Paragraph::new().add_run(docx_rs::Run::new().add_text("THE MONTHLY RENDER")),
    ]);

    let parser = DocxParser;
    let (doc, _warnings) = parser.parse(&data, &ConvertOptions::default()).unwrap();

    assert_eq!(
        first_run(&doc).style.pair_kerning,
        Some(PairKerning::Never),
        "an absent w:kern must resolve to 'never kerned', not to 'unstated'"
    );
    assert_eq!(
        doc.styles
            .default_text
            .as_ref()
            .and_then(|text| text.pair_kerning),
        Some(PairKerning::Never),
        "the document default carries the same decision for unwrapped runs"
    );
}

#[test]
fn test_kern_element_parses_as_a_half_point_size_threshold() {
    // `w:kern` is a threshold, not a switch: `w:val` is in half-points, so
    // `32` means "kern from 16pt up".
    let with_threshold = serde_json::json!({ "kern": 32 });
    assert_eq!(
        extract_pair_kerning(&with_threshold),
        Some(PairKerning::AtOrAbovePt(16.0))
    );

    let nested = serde_json::json!({ "kern": { "val": 28 } });
    assert_eq!(
        extract_pair_kerning(&nested),
        Some(PairKerning::AtOrAbovePt(14.0))
    );

    // Word records "off" as `w:val="0"`, which is not "kern from 0pt up".
    let explicit_off = serde_json::json!({ "kern": 0 });
    assert_eq!(
        extract_pair_kerning(&explicit_off),
        Some(PairKerning::Never)
    );

    // Absent properties state nothing at all: at run level that is "inherit",
    // and only the document default may read absence as a decision.
    let absent = serde_json::json!({ "sz": 44 });
    assert_eq!(extract_pair_kerning(&absent), None);
}

#[test]
fn test_doc_defaults_kern_is_read_from_the_raw_styles_part() {
    // docx-rs has no field for `w:kern`, so waiting on its parse reports a
    // document that asks Word to kern everything as unkerned. Word writes the
    // "kern everything" case as a 1pt threshold (issue #628 review).
    let rules = PairKerningRules::from_styles_xml(Some(
        r#"<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
             <w:docDefaults><w:rPrDefault><w:rPr>
               <w:kern w:val="2"/><w:sz w:val="22"/>
             </w:rPr></w:rPrDefault></w:docDefaults>
           </w:styles>"#,
    ));

    assert_eq!(rules.document_default(), PairKerning::AtOrAbovePt(1.0));
}

#[test]
fn test_absent_doc_defaults_kern_is_a_decision_not_an_inheritance() {
    let rules = PairKerningRules::from_styles_xml(Some(
        r#"<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
             <w:docDefaults><w:rPrDefault><w:rPr><w:sz w:val="22"/></w:rPr></w:rPrDefault></w:docDefaults>
           </w:styles>"#,
    ));

    assert_eq!(rules.document_default(), PairKerning::Never);
    assert_eq!(
        PairKerningRules::from_styles_xml(None).document_default(),
        PairKerning::Never
    );
}

#[test]
fn test_named_style_kern_is_read_and_scoped_to_that_style() {
    // Word's Title style states its own threshold — 28 half-points, so a 28pt
    // title kerns while the 11pt body under the same document default does
    // not (issue #628 review).
    let rules = PairKerningRules::from_styles_xml(Some(
        r#"<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
             <w:docDefaults><w:rPrDefault><w:rPr><w:sz w:val="22"/></w:rPr></w:rPrDefault></w:docDefaults>
             <w:style w:type="paragraph" w:styleId="Title">
               <w:name w:val="Title"/>
               <w:pPr><w:spacing w:after="80"/></w:pPr>
               <w:rPr><w:kern w:val="28"/><w:sz w:val="56"/></w:rPr>
             </w:style>
             <w:style w:type="paragraph" w:styleId="Normal"><w:name w:val="Normal"/></w:style>
           </w:styles>"#,
    ));

    assert_eq!(
        rules.for_style("Title"),
        Some(PairKerning::AtOrAbovePt(14.0))
    );
    assert_eq!(
        rules.for_style("Normal"),
        None,
        "a style that states nothing inherits rather than deciding"
    );
    assert_eq!(rules.for_style("NoSuchStyle"), None);
}

#[test]
fn test_word_document_stating_doc_defaults_kern_keeps_kerning() {
    // 1-page.docx is genuine Word output: `<w:kern w:val="2"/>` in
    // `w:docDefaults` asks Word to kern from 1pt up, i.e. everything. Reading
    // it as unkerned re-wrapped its body away from Word's line breaks.
    let data = std::fs::read(concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/../../tests/fixtures/docx/1-page.docx"
    ))
    .expect("fixture");
    let (doc, _warnings) = DocxParser.parse(&data, &ConvertOptions::default()).unwrap();

    let body_run = first_run(&doc);
    assert_eq!(
        body_run.style.pair_kerning,
        Some(PairKerning::AtOrAbovePt(1.0)),
        "the document default reaches the body"
    );
    assert!(
        body_run
            .style
            .pair_kerning
            .expect("stated")
            .applies_at(body_run.style.font_size),
        "11pt body text is above a 1pt threshold, so Word kerns it"
    );
}

#[test]
fn test_named_style_threshold_reaches_the_paragraphs_that_use_it() {
    // The brief's Title style states 28 half-points and 56 half-points of
    // size: the threshold has to survive the cascade for the 28pt title to
    // keep the kerning Word gives it.
    let styles_xml = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:docDefaults><w:rPrDefault><w:rPr><w:sz w:val="22"/></w:rPr></w:rPrDefault></w:docDefaults>
  <w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>
  <w:style w:type="paragraph" w:styleId="Title">
    <w:name w:val="Title"/>
    <w:rPr><w:kern w:val="28"/><w:sz w:val="56"/></w:rPr>
  </w:style>
</w:styles>"#;
    let document_xml = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>
  <w:p><w:pPr><w:pStyle w:val="Title"/></w:pPr><w:r><w:t>Quarterly Review</w:t></w:r></w:p>
  <w:p><w:r><w:t>Body copy that Word leaves unkerned.</w:t></w:r></w:p>
</w:body></w:document>"#;

    let data = build_docx_with_styles_xml(document_xml, styles_xml);
    let (doc, _warnings) = DocxParser.parse(&data, &ConvertOptions::default()).unwrap();
    let paragraphs: Vec<&Paragraph> = collect_paragraphs(&doc);

    let title: &Run = &paragraphs[0].runs[0];
    assert_eq!(title.style.font_size, Some(28.0));
    assert_eq!(
        title.style.pair_kerning,
        Some(PairKerning::AtOrAbovePt(14.0)),
        "the Title style's own threshold, not the document default"
    );
    assert!(
        title
            .style
            .pair_kerning
            .expect("stated")
            .applies_at(title.style.font_size),
        "a 28pt title is above a 14pt threshold"
    );

    let body: &Run = &paragraphs[1].runs[0];
    assert_eq!(
        body.style.pair_kerning,
        Some(PairKerning::Never),
        "a paragraph outside the Title style keeps the document default"
    );
}

#[test]
fn test_run_stating_no_kern_keeps_the_style_threshold() {
    // An absent `w:kern` in a run's `w:rPr` means "inherit", not "off": the
    // 28pt Title below states its size and nothing else, and must still be
    // kerned by its style's 14pt threshold (issue #628 review, defect 3).
    let styles_xml = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:docDefaults><w:rPrDefault><w:rPr><w:sz w:val="22"/></w:rPr></w:rPrDefault></w:docDefaults>
  <w:style w:type="paragraph" w:styleId="Title">
    <w:name w:val="Title"/>
    <w:rPr><w:kern w:val="28"/></w:rPr>
  </w:style>
</w:styles>"#;
    let document_xml = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>
  <w:p><w:pPr><w:pStyle w:val="Title"/></w:pPr>
    <w:r><w:rPr><w:sz w:val="56"/><w:b/></w:rPr><w:t>Quarterly Review</w:t></w:r>
  </w:p>
</w:body></w:document>"#;

    let data = build_docx_with_styles_xml(document_xml, styles_xml);
    let (doc, _warnings) = DocxParser.parse(&data, &ConvertOptions::default()).unwrap();
    let run = first_run(&doc);

    assert_eq!(run.style.font_size, Some(28.0));
    assert_eq!(
        run.style.pair_kerning,
        Some(PairKerning::AtOrAbovePt(14.0)),
        "a silent run must not overwrite its style's threshold"
    );
}

/// The `w:spacing w:after` a paragraph ends up with when the document states
/// nothing, keyed by what `word/styles.xml` declares.
///
/// Measured against native Word by the issue #1085 probes over
/// `korean_alignment_autospace.docx` — Malgun Gothic 10.5pt, no `w:spacing`
/// anywhere, intra-paragraph pitch 18.24pt:
///
/// - `issue-1085-space-after-declared` (patching every `w:pPr`): `w:after="0"`
///   pulls the page up 24.00pt over the three gaps, `w:after="240"` pushes it
///   down 12.00pt, and `w:after="160"` reproduces the untouched export exactly
///   — so the silent document already lays out as 8pt after.
/// - `issue-1085-space-after-pprdefault` and `-default-shape` (patching
///   `styles.xml`): any `w:docDefaults/w:pPrDefault` — carrying `w:after="0"`,
///   carrying only `w:before`, holding an empty `w:pPr`, or written as the bare
///   `<w:pPrDefault/>` element — collapses the gap to 0 (−24.00pt), while a
///   `Normal` style holding its own `w:pPr`, and deleting the `Normal`
///   definition outright, both leave the 8pt untouched.
const BUILT_IN_NORMAL_SPACE_AFTER_PT: f64 = 8.0;
const DECLARED_DEFAULTS_SPACE_AFTER_PT: f64 = 0.0;

#[test]
fn test_document_without_paragraph_property_defaults_opens_words_built_in_8pt() {
    // The fixture the issue measured: four paragraphs, none stating
    // `w:spacing`, over a `styles.xml` whose `w:docDefaults` holds only
    // `w:rPrDefault`. Word opens 8pt below each of them.
    let data = std::fs::read(concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/../../tests/fixtures/docx/korean_alignment_autospace.docx"
    ))
    .expect("fixture");
    let (doc, _warnings) = DocxParser.parse(&data, &ConvertOptions::default()).unwrap();
    let paragraphs: Vec<&Paragraph> = collect_paragraphs(&doc);

    assert_eq!(paragraphs.len(), 4);
    for (index, paragraph) in paragraphs.iter().enumerate() {
        assert_eq!(
            paragraph.style.space_after,
            Some(BUILT_IN_NORMAL_SPACE_AFTER_PT),
            "paragraph {index} states no w:spacing and the package declares no \
             w:pPrDefault, so Word's built-in Normal supplies w:after=\"160\""
        );
    }
}

#[test]
fn test_declared_paragraph_property_defaults_replace_the_built_in_8pt() {
    // A `w:pPrDefault` is the document taking over its own paragraph defaults,
    // and ECMA-376 leaves an unstated `w:after` at zero — so even one holding
    // an empty `w:pPr` closes the gap Word's built-in Normal would have opened.
    let styles_xml = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:docDefaults>
    <w:pPrDefault><w:pPr/></w:pPrDefault>
    <w:rPrDefault><w:rPr><w:sz w:val="22"/></w:rPr></w:rPrDefault>
  </w:docDefaults>
  <w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>
</w:styles>"#;
    let document_xml = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>
  <w:p><w:r><w:t>First clause of the agreement.</w:t></w:r></w:p>
  <w:p><w:r><w:t>Second clause of the agreement.</w:t></w:r></w:p>
</w:body></w:document>"#;

    let data = build_docx_with_styles_xml(document_xml, styles_xml);
    let (doc, _warnings) = DocxParser.parse(&data, &ConvertOptions::default()).unwrap();

    for paragraph in collect_paragraphs(&doc) {
        assert_eq!(
            paragraph.style.space_after,
            Some(DECLARED_DEFAULTS_SPACE_AFTER_PT),
            "a declared w:pPrDefault silences the built-in default"
        );
    }
}

#[test]
fn test_bare_paragraph_property_default_element_replaces_the_built_in_8pt() {
    // `<w:pPrDefault/>` carries no `w:pPr` at all, so nothing distinguishes it
    // from absence in the parsed model — yet Word's export moves by the same
    // 24pt as `w:after="0"` does. The element's presence is the whole signal.
    let styles_xml = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:docDefaults>
    <w:pPrDefault/>
    <w:rPrDefault><w:rPr><w:sz w:val="22"/></w:rPr></w:rPrDefault>
  </w:docDefaults>
</w:styles>"#;
    let document_xml = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>
  <w:p><w:r><w:t>Notice of the annual general meeting.</w:t></w:r></w:p>
</w:body></w:document>"#;

    let data = build_docx_with_styles_xml(document_xml, styles_xml);
    let (doc, _warnings) = DocxParser.parse(&data, &ConvertOptions::default()).unwrap();

    assert_eq!(
        collect_paragraphs(&doc)[0].style.space_after,
        Some(DECLARED_DEFAULTS_SPACE_AFTER_PT)
    );
}

#[test]
fn test_style_paragraph_properties_do_not_silence_the_built_in_8pt() {
    // A `Normal` definition holding its own `w:pPr` is not the document taking
    // over the defaults: the probe's `Normal style w:spacing w:before only`
    // variant exported at the untouched baselines, i.e. still 8pt after. Only
    // `w:docDefaults/w:pPrDefault` moves it.
    let styles_xml = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:docDefaults><w:rPrDefault><w:rPr><w:sz w:val="22"/></w:rPr></w:rPrDefault></w:docDefaults>
  <w:style w:type="paragraph" w:default="1" w:styleId="Normal">
    <w:name w:val="Normal"/>
    <w:pPr><w:spacing w:before="0"/></w:pPr>
  </w:style>
</w:styles>"#;
    let document_xml = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>
  <w:p><w:r><w:t>Notice of the annual general meeting.</w:t></w:r></w:p>
</w:body></w:document>"#;

    let data = build_docx_with_styles_xml(document_xml, styles_xml);
    let (doc, _warnings) = DocxParser.parse(&data, &ConvertOptions::default()).unwrap();

    assert_eq!(
        collect_paragraphs(&doc)[0].style.space_after,
        Some(BUILT_IN_NORMAL_SPACE_AFTER_PT)
    );
}

#[test]
fn test_stated_spacing_outranks_the_built_in_default_either_way() {
    // Triangulation: the default only fills a gap nothing states. A paragraph
    // stating `w:after="240"` keeps its 12pt with no `w:pPrDefault` in sight,
    // and one stating `w:after="0"` keeps its zero.
    let styles_xml = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:docDefaults><w:rPrDefault><w:rPr><w:sz w:val="22"/></w:rPr></w:rPrDefault></w:docDefaults>
</w:styles>"#;
    let document_xml = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>
  <w:p><w:pPr><w:spacing w:after="240"/></w:pPr><w:r><w:t>Widely spaced clause.</w:t></w:r></w:p>
  <w:p><w:pPr><w:spacing w:after="0"/></w:pPr><w:r><w:t>Tightly spaced clause.</w:t></w:r></w:p>
  <w:p><w:r><w:t>Silent clause.</w:t></w:r></w:p>
</w:body></w:document>"#;

    let data = build_docx_with_styles_xml(document_xml, styles_xml);
    let (doc, _warnings) = DocxParser.parse(&data, &ConvertOptions::default()).unwrap();
    let paragraphs: Vec<&Paragraph> = collect_paragraphs(&doc);

    assert_eq!(paragraphs[0].style.space_after, Some(12.0));
    assert_eq!(paragraphs[1].style.space_after, Some(0.0));
    assert_eq!(
        paragraphs[2].style.space_after,
        Some(BUILT_IN_NORMAL_SPACE_AFTER_PT)
    );
}

#[test]
fn test_paragraph_property_defaults_are_scanned_from_the_raw_styles_part() {
    // docx-rs models a missing `w:pPrDefault` and one holding an empty `w:pPr`
    // identically, so the presence has to come off the raw part — the reason
    // `PairKerningRules` reads `w:kern` there (issue #628).
    let declares = |xml: &str| styles::scan_declares_paragraph_property_defaults(xml);

    assert!(declares(
        r#"<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
             <w:docDefaults><w:pPrDefault><w:pPr/></w:pPrDefault></w:docDefaults>
           </w:styles>"#
    ));
    assert!(
        declares(
            r#"<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
             <w:docDefaults><w:pPrDefault/><w:rPrDefault><w:rPr/></w:rPrDefault></w:docDefaults>
           </w:styles>"#
        ),
        "the bare element declares the defaults just as a populated one does"
    );
    assert!(
        !declares(
            r#"<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
             <w:docDefaults><w:rPrDefault><w:rPr><w:sz w:val="21"/></w:rPr></w:rPrDefault></w:docDefaults>
             <w:style w:type="paragraph" w:default="1" w:styleId="Normal">
               <w:name w:val="Normal"/><w:pPr><w:spacing w:after="160"/></w:pPr>
             </w:style>
           </w:styles>"#
        ),
        "a style's own w:pPr is not a document-level default"
    );
    assert!(!declares(
        r#"<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"/>"#
    ));
}

// ----- Ligatures (issue #2205) -----

/// `w14:ligatures` lives in the Word 2010 namespace, which every test part
/// below declares beside the main one.
const LIGATURE_STYLES_NAMESPACES: &str = r#"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml""#;

const STANDARD_AND_CONTEXTUAL: Ligatures = Ligatures {
    standard: true,
    contextual: true,
    historical: false,
    discretional: false,
};

#[test]
fn test_run_without_ligatures_element_resolves_to_no_ligatures() {
    // Word draws no ligature that no `w14:ligatures` asks for: the Word
    // reference of docxide case8 sets the `ffi` of `officia` as three glyphs
    // in a face that has the ligature.
    let data = build_docx_bytes(vec![
        docx_rs::Paragraph::new()
            .add_run(docx_rs::Run::new().add_text("culpa qui officia deserunt")),
    ]);
    let (doc, _warnings) = DocxParser.parse(&data, &ConvertOptions::default()).unwrap();

    assert_eq!(
        first_run(&doc).style.ligatures,
        Some(Ligatures::NONE),
        "an absent w14:ligatures must resolve to 'no ligatures', not to 'unstated'"
    );
    assert_eq!(
        doc.styles
            .default_text
            .as_ref()
            .and_then(|text| text.ligatures),
        Some(Ligatures::NONE),
        "the document default carries the same decision"
    );
}

#[test]
fn test_ligatures_value_parses_each_class_and_their_combinations() {
    assert_eq!(parse_ligatures_value("none"), Some(Ligatures::NONE));
    assert_eq!(
        parse_ligatures_value("standard"),
        Some(Ligatures {
            standard: true,
            ..Ligatures::NONE
        })
    );
    assert_eq!(
        parse_ligatures_value("standardContextual"),
        Some(STANDARD_AND_CONTEXTUAL)
    );
    assert_eq!(
        parse_ligatures_value("historicalDiscretional"),
        Some(Ligatures {
            historical: true,
            discretional: true,
            ..Ligatures::NONE
        })
    );
    assert_eq!(
        parse_ligatures_value("contextualHistoricalDiscretional"),
        Some(Ligatures {
            contextual: true,
            historical: true,
            discretional: true,
            ..Ligatures::NONE
        })
    );
    assert_eq!(
        parse_ligatures_value("all"),
        Some(Ligatures {
            standard: true,
            contextual: true,
            historical: true,
            discretional: true,
        })
    );

    // ST_Ligatures names its classes in one fixed order and only once each;
    // anything else is not a value Word writes, so it states nothing.
    for invalid in [
        "",
        "contextualStandard",
        "standardStandard",
        "Standard",
        "bogus",
    ] {
        assert_eq!(parse_ligatures_value(invalid), None, "{invalid:?}");
    }
}

#[test]
fn test_doc_defaults_ligatures_are_read_from_the_raw_styles_part() {
    // docx-rs has no field for `w14:ligatures`. Word's current blank-document
    // template turns standard and contextual ligatures on in `w:docDefaults`,
    // and its exports then draw `fi`, `fl` and `ff` as ligature glyphs.
    let rules = LigatureRules::from_styles_xml(Some(&format!(
        r#"<w:styles {LIGATURE_STYLES_NAMESPACES}>
             <w:docDefaults><w:rPrDefault><w:rPr>
               <w:kern w:val="2"/><w:sz w:val="22"/><w14:ligatures w14:val="standardContextual"/>
             </w:rPr></w:rPrDefault></w:docDefaults>
           </w:styles>"#
    )));
    assert_eq!(rules.document_default(), STANDARD_AND_CONTEXTUAL);

    let silent = LigatureRules::from_styles_xml(Some(&format!(
        r#"<w:styles {LIGATURE_STYLES_NAMESPACES}>
             <w:docDefaults><w:rPrDefault><w:rPr><w:sz w:val="22"/></w:rPr></w:rPrDefault></w:docDefaults>
           </w:styles>"#
    )));
    assert_eq!(
        silent.document_default(),
        Ligatures::NONE,
        "an absent document default is Word's own answer, not an inheritance"
    );
    assert_eq!(
        LigatureRules::from_styles_xml(None).document_default(),
        Ligatures::NONE
    );
}

#[test]
fn test_style_ligatures_override_the_document_default_through_the_cascade() {
    // A template can switch ligatures on in `w:docDefaults` and off again in
    // its default paragraph style, then back on for its headings. Each run
    // takes the nearest level that states the property.
    let styles_xml = format!(
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles {LIGATURE_STYLES_NAMESPACES}>
  <w:docDefaults><w:rPrDefault><w:rPr><w:sz w:val="22"/><w14:ligatures w14:val="standardContextual"/></w:rPr></w:rPrDefault></w:docDefaults>
  <w:style w:type="paragraph" w:default="1" w:styleId="Normal">
    <w:name w:val="Normal"/><w:rPr><w14:ligatures w14:val="none"/></w:rPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="Heading1">
    <w:name w:val="heading 1"/><w:basedOn w:val="Normal"/>
    <w:rPr><w:sz w:val="32"/><w14:ligatures w14:val="standardContextual"/></w:rPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="BodyText">
    <w:name w:val="Body Text"/><w:basedOn w:val="Normal"/><w:rPr><w:sz w:val="24"/></w:rPr>
  </w:style>
  <w:style w:type="character" w:styleId="Plain">
    <w:name w:val="Plain"/><w:rPr><w14:ligatures w14:val="none"/></w:rPr>
  </w:style>
</w:styles>"#
    );
    let document_xml = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>
  <w:p><w:r><w:t>An official office</w:t></w:r></w:p>
  <w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>Affirmed findings</w:t></w:r></w:p>
  <w:p><w:pPr><w:pStyle w:val="BodyText"/></w:pPr><w:r><w:t>Suffix fluff</w:t></w:r></w:p>
  <w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr>
    <w:r><w:rPr><w:rStyle w:val="Plain"/></w:rPr><w:t>Final figures</w:t></w:r>
  </w:p>
</w:body></w:document>"#;

    let data = build_docx_with_styles_xml(document_xml, &styles_xml);
    let (doc, _warnings) = DocxParser.parse(&data, &ConvertOptions::default()).unwrap();
    let paragraphs: Vec<&Paragraph> = collect_paragraphs(&doc);

    assert_eq!(
        paragraphs[0].runs[0].style.ligatures,
        Some(Ligatures::NONE),
        "the default paragraph style's 'none' beats the document default"
    );
    assert_eq!(
        paragraphs[1].runs[0].style.ligatures,
        Some(STANDARD_AND_CONTEXTUAL),
        "a heading style that states its own value beats the style it is based on"
    );
    assert_eq!(
        paragraphs[2].runs[0].style.ligatures,
        Some(Ligatures::NONE),
        "a style that states nothing inherits through w:basedOn"
    );
    assert_eq!(
        paragraphs[3].runs[0].style.ligatures,
        Some(Ligatures::NONE),
        "a character style beats the paragraph style beneath it"
    );
}

#[test]
fn test_word_document_stating_doc_defaults_ligatures_keeps_them() {
    // 1-page.docx is genuine Word output whose `w:docDefaults` states
    // `standardContextual`, so its body keeps the ligatures Word draws.
    let data = std::fs::read(concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/../../tests/fixtures/docx/1-page.docx"
    ))
    .expect("fixture");
    let (doc, _warnings) = DocxParser.parse(&data, &ConvertOptions::default()).unwrap();

    assert_eq!(
        first_run(&doc).style.ligatures,
        Some(STANDARD_AND_CONTEXTUAL)
    );
}

/// The runs of a document's paragraphs, after styles stating
/// `rpr_default_extra` in their run defaults.
fn runs_with_run_defaults(rpr_default_extra: &str, body_xml: &str) -> Vec<Vec<Run>> {
    let styles_xml = format!(
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles {LIGATURE_STYLES_NAMESPACES}>
  <w:docDefaults><w:rPrDefault><w:rPr><w:sz w:val="22"/>{rpr_default_extra}</w:rPr></w:rPrDefault></w:docDefaults>
</w:styles>"#
    );
    let document_xml = format!(
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document {LIGATURE_STYLES_NAMESPACES}><w:body>{body_xml}</w:body></w:document>"#
    );
    let data = build_docx_with_styles_xml(&document_xml, &styles_xml);
    let (doc, _warnings) = DocxParser.parse(&data, &ConvertOptions::default()).unwrap();
    collect_paragraphs(&doc)
        .into_iter()
        .map(|paragraph| paragraph.runs.clone())
        .collect()
}

#[test]
fn test_run_stating_its_own_ligatures_beats_the_document_default() {
    // A run asks for standard ligatures in its own `w:rPr`, which docx-rs
    // drops; Word ligates that run and no other. The deleted run before it
    // states the opposite and never converts, so it must not take its slot.
    let paragraphs = runs_with_run_defaults(
        "",
        r#"<w:p>
          <w:del w:id="1" w:author="A"><w:r><w:rPr><w14:ligatures w14:val="none"/></w:rPr><w:delText>struck</w:delText></w:r></w:del>
          <w:r><w:rPr><w14:ligatures w14:val="standard"/></w:rPr><w:t xml:space="preserve">fifi </w:t></w:r>
          <w:r><w:t>office</w:t></w:r>
          <w:hyperlink w:anchor="target"><w:r><w:rPr><w14:ligatures w14:val="historicalDiscretional"/></w:rPr><w:t>flow</w:t></w:r></w:hyperlink>
        </w:p>"#,
    );
    let ligatures: Vec<(&str, Option<Ligatures>)> = paragraphs[0]
        .iter()
        .map(|run| (run.text.as_str(), run.style.ligatures))
        .collect();

    assert_eq!(
        ligatures,
        vec![
            (
                "fifi ",
                Some(Ligatures {
                    standard: true,
                    ..Ligatures::NONE
                })
            ),
            ("office", Some(Ligatures::NONE)),
            (
                "flow",
                Some(Ligatures {
                    historical: true,
                    discretional: true,
                    ..Ligatures::NONE
                })
            ),
        ],
        "each run keeps its own value, a hyperlink's included"
    );
}

#[test]
fn test_run_stating_no_ligatures_beats_defaults_that_turn_them_on() {
    let paragraphs = runs_with_run_defaults(
        r#"<w14:ligatures w14:val="standardContextual"/>"#,
        r#"<w:p><w:r><w:t>first</w:t></w:r></w:p>
        <w:p>
          <w:r><w:rPr><w14:ligatures w14:val="none"/></w:rPr><w:t>offset</w:t></w:r>
          <w:r><w:t>afflict</w:t></w:r>
        </w:p>"#,
    );

    assert_eq!(
        paragraphs[0][0].style.ligatures,
        Some(STANDARD_AND_CONTEXTUAL)
    );
    assert_eq!(
        paragraphs[1][0].style.ligatures,
        Some(Ligatures::NONE),
        "the run's own 'none' beats the document default"
    );
    assert_eq!(
        paragraphs[1][1].style.ligatures,
        Some(STANDARD_AND_CONTEXTUAL),
        "its sibling keeps the default"
    );
}

/// The glyphs the compiled layout draws for the `officia` paragraph of a
/// document whose run defaults state `rpr_default_extra`, in a bundled face
/// with standard `ffi` and `fi` ligatures.
#[cfg(not(target_arch = "wasm32"))]
fn shaped_officia_glyph_count(rpr_default_extra: &str) -> (usize, usize) {
    let styles_xml = format!(
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles {LIGATURE_STYLES_NAMESPACES}>
  <w:docDefaults><w:rPrDefault><w:rPr>
    <w:rFonts w:ascii="Libertinus Serif" w:hAnsi="Libertinus Serif"/><w:sz w:val="24"/>{rpr_default_extra}
  </w:rPr></w:rPrDefault></w:docDefaults>
</w:styles>"#
    );
    let document_xml = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>
  <w:p><w:r><w:t>officia</w:t></w:r></w:p>
</w:body></w:document>"#;

    let data = build_docx_with_styles_xml(document_xml, &styles_xml);
    let (doc, _warnings) = DocxParser.parse(&data, &ConvertOptions::default()).unwrap();
    let source: String = crate::render::typst_gen::generate_typst(&doc)
        .unwrap()
        .source;
    let runs = crate::render::pdf::compiled_glyph_runs(&source, 0, false).unwrap();
    let run = runs
        .iter()
        .find(|run| run.text == "officia")
        .unwrap_or_else(|| panic!("the paragraph must shape as one run: {runs:?}"));
    (run.advances_pt.len(), run.text.chars().count())
}

#[cfg(not(target_arch = "wasm32"))]
#[test]
fn a_document_stating_no_ligatures_draws_each_letter_of_officia() {
    // Word draws `ffi` as three glyphs unless the document asks otherwise;
    // the fused glyph pulled the rest of docxide case8's line one cell left.
    let (glyphs, characters) = shaped_officia_glyph_count("");
    assert_eq!(
        glyphs, characters,
        "every character of `officia` is its own glyph"
    );
}

#[cfg(not(target_arch = "wasm32"))]
#[test]
fn a_document_stating_standard_ligatures_fuses_officia() {
    // Triangulation: the face does ligate, and a document that asks for it
    // keeps the fused form Word draws for it.
    let (glyphs, characters) =
        shaped_officia_glyph_count(r#"<w14:ligatures w14:val="standardContextual"/>"#);
    assert!(
        glyphs < characters,
        "the bundled face must fuse `ffi` for this to test anything: \
         {glyphs} glyphs for {characters} characters"
    );
}

fn collect_paragraphs(doc: &Document) -> Vec<&Paragraph> {
    doc.pages
        .iter()
        .flat_map(|page| match page {
            Page::Flow(flow) => flow.content.iter(),
            _ => [].iter(),
        })
        .filter_map(|block| match block {
            Block::Paragraph(paragraph) => Some(paragraph),
            _ => None,
        })
        .collect()
}

#[cfg(not(target_arch = "wasm32"))]
#[test]
fn a_centred_title_style_with_an_outline_level_prints_centred() {
    // The Title style zh-CN Word ships is centred, bold 16pt and carries
    // `w:outlineLvl 0`, so the parser resolves it as a level-1 heading. A
    // template's `{Title}` placeholder in it printed flush left, while the
    // same paragraph in a style without the outline level printed centred
    // (issue #1820). The two must land on the same x.
    let styles_xml = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:docDefaults><w:rPrDefault><w:rPr><w:sz w:val="21"/></w:rPr></w:rPrDefault></w:docDefaults>
  <w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>
  <w:style w:type="paragraph" w:styleId="a3">
    <w:name w:val="Title"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/>
    <w:pPr><w:pBdr><w:bottom w:val="single" w:sz="6" w:space="1" w:color="auto"/></w:pBdr>
      <w:spacing w:before="240" w:after="60"/><w:jc w:val="center"/><w:outlineLvl w:val="0"/></w:pPr>
    <w:rPr><w:b/><w:bCs/><w:sz w:val="32"/><w:szCs w:val="32"/></w:rPr>
  </w:style>
  <w:style w:type="paragraph" w:customStyle="1" w:styleId="CentredLine">
    <w:name w:val="Centred Line"/><w:basedOn w:val="Normal"/>
    <w:pPr><w:pBdr><w:bottom w:val="single" w:sz="6" w:space="1" w:color="auto"/></w:pBdr>
      <w:spacing w:before="240" w:after="60"/><w:jc w:val="center"/></w:pPr>
    <w:rPr><w:b/><w:bCs/><w:sz w:val="32"/><w:szCs w:val="32"/></w:rPr>
  </w:style>
</w:styles>"#;
    let document_xml = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>
  <w:p><w:pPr><w:pStyle w:val="a3"/></w:pPr><w:r><w:t>{Title}</w:t></w:r></w:p>
  <w:p><w:pPr><w:pStyle w:val="CentredLine"/></w:pPr><w:r><w:t>{Title}</w:t></w:r></w:p>
  <w:p><w:r><w:t>Body copy under the title.</w:t></w:r></w:p>
  <w:sectPr><w:pgSz w:w="11906" w:h="16838"/>
    <w:pgMar w:top="1440" w:right="1800" w:bottom="1440" w:left="1800" w:header="851" w:footer="992" w:gutter="0"/></w:sectPr>
</w:body></w:document>"#;

    let data = build_docx_with_styles_xml(document_xml, styles_xml);
    let (doc, _warnings) = DocxParser.parse(&data, &ConvertOptions::default()).unwrap();
    let paragraphs: Vec<&Paragraph> = collect_paragraphs(&doc);
    assert_eq!(paragraphs[0].style.heading_level, Some(1));
    assert_eq!(paragraphs[1].style.heading_level, None);

    let source: String = crate::render::typst_gen::generate_typst(&doc)
        .unwrap()
        .source;
    let lefts: Vec<f64> = crate::render::pdf::compiled_text_runs(&source, 0)
        .unwrap()
        .into_iter()
        .filter(|run| run.text == "{Title}")
        .map(|run| run.left_pt)
        .collect();
    let [title, centred_line] = lefts[..] else {
        panic!("expected both placeholders on page 1, got {lefts:?}");
    };
    // w:left="1800" is a 90pt margin; a centred 16pt placeholder starts far
    // inside it on a 415pt measure.
    assert!(
        centred_line > 90.0 + 100.0,
        "the style without an outline level is centred: {centred_line}pt"
    );
    assert!(
        (title - centred_line).abs() < 0.01,
        "the outline-level Title starts at {title}pt, not where the same \
         centred paragraph does ({centred_line}pt)"
    );
}

/// `w:vertAlign w:val="baseline"` puts text back on the line that a style raises.
#[test]
fn a_baseline_run_or_style_undoes_the_script_of_its_style() {
    let document_xml = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p>
  <w:r><w:rPr><w:rStyle w:val="Raised"/></w:rPr><w:t>raised</w:t></w:r>
  <w:r><w:rPr><w:rStyle w:val="Raised"/><w:vertAlign w:val="baseline"/></w:rPr><w:t>run</w:t></w:r>
  <w:r><w:rPr><w:rStyle w:val="Level"/></w:rPr><w:t>style</w:t></w:r>
</w:p></w:body></w:document>"#;
    let styles_xml = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:style w:type="character" w:styleId="Raised"><w:name w:val="Raised"/>
    <w:rPr><w:vertAlign w:val="superscript"/></w:rPr></w:style>
  <w:style w:type="character" w:styleId="Level"><w:name w:val="Level"/><w:basedOn w:val="Raised"/>
    <w:rPr><w:vertAlign w:val="baseline"/></w:rPr></w:style>
</w:styles>"#;
    let data = build_docx_with_notes_xml(
        document_xml,
        styles_xml,
        r#"<w:footnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"/>"#,
    );
    let (doc, _warnings) = DocxParser.parse(&data, &ConvertOptions::default()).unwrap();
    let Page::Flow(flow) = &doc.pages[0] else {
        panic!("expected flow page");
    };
    let Block::Paragraph(paragraph) = &flow.content[0] else {
        panic!("expected a paragraph");
    };
    let scripts: Vec<(&str, Option<VerticalTextAlign>)> = paragraph
        .runs
        .iter()
        .map(|run| (run.text.as_str(), run.style.vertical_align))
        .collect();
    assert_eq!(
        scripts,
        [
            ("raised", Some(VerticalTextAlign::Superscript)),
            ("run", None),
            ("style", None),
        ]
    );
}
