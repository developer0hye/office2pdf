use super::*;
use std::io::Cursor;

fn build_docx_with_chart(document_xml: &str, chart_xml: &str) -> Vec<u8> {
    let mut zip = zip::ZipWriter::new(Cursor::new(Vec::new()));
    let options = zip::write::SimpleFileOptions::default();

    zip.start_file("[Content_Types].xml", options).unwrap();
    std::io::Write::write_all(
        &mut zip,
        br#"<?xml version="1.0" encoding="UTF-8"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  <Override PartName="/word/charts/chart1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>
</Types>"#,
    )
    .unwrap();

    zip.start_file("_rels/.rels", options).unwrap();
    std::io::Write::write_all(
        &mut zip,
        br#"<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>"#,
    )
    .unwrap();

    zip.start_file("word/_rels/document.xml.rels", options)
        .unwrap();
    std::io::Write::write_all(
        &mut zip,
        br#"<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="charts/chart1.xml"/>
</Relationships>"#,
    )
    .unwrap();

    zip.start_file("word/document.xml", options).unwrap();
    std::io::Write::write_all(&mut zip, document_xml.as_bytes()).unwrap();

    zip.start_file("word/charts/chart1.xml", options).unwrap();
    std::io::Write::write_all(&mut zip, chart_xml.as_bytes()).unwrap();

    zip.finish().unwrap().into_inner()
}

#[test]
fn test_parse_docx_with_bar_chart() {
    let document_xml = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
            xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
            xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
            xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"
            xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <w:body>
    <w:p>
      <w:r>
        <w:drawing>
          <wp:inline>
            <a:graphic>
              <a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart">
                <c:chart r:id="rId4"/>
              </a:graphicData>
            </a:graphic>
          </wp:inline>
        </w:drawing>
      </w:r>
    </w:p>
  </w:body>
</w:document>"#;

    let chart_xml = r#"<?xml version="1.0" encoding="UTF-8"?>
<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"
              xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
  <c:chart>
    <c:title><c:tx><c:rich><a:p><a:r><a:t>Sales</a:t></a:r></a:p></c:rich></c:tx></c:title>
    <c:plotArea>
      <c:barChart>
        <c:barDir val="col"/>
        <c:grouping val="clustered"/>
        <c:ser>
          <c:idx val="0"/>
          <c:tx><c:strRef><c:strCache><c:pt idx="0"><c:v>Revenue</c:v></c:pt></c:strCache></c:strRef></c:tx>
          <c:cat><c:strRef><c:strCache>
            <c:pt idx="0"><c:v>Q1</c:v></c:pt>
            <c:pt idx="1"><c:v>Q2</c:v></c:pt>
          </c:strCache></c:strRef></c:cat>
          <c:val><c:numRef><c:numCache>
            <c:pt idx="0"><c:v>100</c:v></c:pt>
            <c:pt idx="1"><c:v>200</c:v></c:pt>
          </c:numCache></c:numRef></c:val>
        </c:ser>
      </c:barChart>
    </c:plotArea>
  </c:chart>
</c:chartSpace>"#;

    let data = build_docx_with_chart(document_xml, chart_xml);
    let parser = DocxParser;
    let (doc, _warnings) = parser
        .parse(&data, &ConvertOptions::default())
        .expect("parse should succeed");

    let content = match &doc.pages[0] {
        Page::Flow(flow_page) => &flow_page.content,
        _ => panic!("Expected FlowPage"),
    };
    let chart_blocks: Vec<&Chart> = content
        .iter()
        .filter_map(|block| match block {
            Block::Chart(chart) => Some(chart.as_ref()),
            _ => None,
        })
        .collect();

    assert_eq!(chart_blocks.len(), 1);
    assert_eq!(chart_blocks[0].chart_type, ChartType::Column);
    assert_eq!(chart_blocks[0].title.as_deref(), Some("Sales"));
    assert_eq!(chart_blocks[0].categories, vec!["Q1", "Q2"]);
    assert_eq!(chart_blocks[0].series.len(), 1);
    assert_eq!(chart_blocks[0].series[0].name.as_deref(), Some("Revenue"));
    assert_eq!(chart_blocks[0].series[0].values, vec![100.0, 200.0]);
}

/// The texts and the charts of a document in reading order; a chart is written as `[w x h]`,
/// or as `[chart]` when it has no size of its own.
fn texts_and_charts(blocks: &[Block], found: &mut Vec<String>) {
    for block in blocks {
        match block {
            Block::Paragraph(paragraph) => {
                for run in &paragraph.runs {
                    if let Some(frame) = &run.inline_box {
                        if matches!(&frame.content[..], [Block::DrawingGroup(group)]
                            if matches!(&group.elements[..], [element]
                                if matches!(element.kind, FixedElementKind::Chart(_))))
                        {
                            found.push(format!("[{} x {}]", frame.width, frame.height));
                        } else {
                            texts_and_charts(&frame.content, found);
                        }
                    } else if !run.text.is_empty() {
                        found.push(run.text.clone());
                    }
                }
            }
            Block::Table(table) => {
                for cell in table.rows.iter().flat_map(|row| &row.cells) {
                    texts_and_charts(&cell.content, found);
                }
            }
            Block::Chart(_) => found.push("[chart]".to_string()),
            _ => {}
        }
    }
}

const COLUMN_CHART: &str = r#"<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart><c:plotArea><c:barChart><c:barDir val="col"/><c:ser><c:idx val="0"/><c:val><c:numLit><c:pt idx="0"><c:v>3</c:v></c:pt></c:numLit></c:val></c:ser></c:barChart></c:plotArea></c:chart></c:chartSpace>"#;

/// The texts and the charts of a document with this body.
fn texts_and_charts_of(body: &str) -> Vec<String> {
    let document_xml: String = format!(
        r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><w:body>{body}</w:body></w:document>"#
    );
    let data: Vec<u8> = build_docx_with_chart(&document_xml, COLUMN_CHART);
    let (document, _) = DocxParser
        .parse(&data, &ConvertOptions::default())
        .expect("parse should succeed");
    let mut found: Vec<String> = Vec::new();
    for page in &document.pages {
        let Page::Flow(page) = page else {
            panic!("expected a flow page");
        };
        texts_and_charts(&page.content, &mut found);
    }
    found
}

/// A run with a chart of this size in points.
fn inline_chart(width_pt: u32, height_pt: u32) -> String {
    format!(
        r#"<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="{}" cy="{}"/><wp:docPr id="1" name="Chart 1"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart r:id="rId4"/></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>"#,
        width_pt * 12_700,
        height_pt * 12_700,
    )
}

#[test]
fn inline_charts_stand_in_their_own_paragraphs_at_their_own_size() {
    let text = |text: &str| format!("<w:r><w:t>{text}</w:t></w:r>");
    let body: String = format!(
        r#"<w:p>{}{}{}</w:p><w:bookmarkStart w:id="0" w:name="x"/><w:bookmarkEnd w:id="0"/><w:p/><w:p>{}</w:p><w:p>{}{}</w:p><w:tbl><w:tr><w:tc><w:p>{}</w:p></w:tc><w:tc><w:p>{}</w:p></w:tc></w:tr></w:tbl><w:sdt><w:sdtContent><w:p>{}{}</w:p></w:sdtContent></w:sdt><w:p>{}</w:p>"#,
        text("One"),
        inline_chart(360, 216),
        text("Two"),
        text("Three"),
        inline_chart(100, 50),
        inline_chart(120, 60),
        text("Cell"),
        inline_chart(90, 40),
        text("Control"),
        inline_chart(80, 30),
        text("End"),
    );
    assert_eq!(
        texts_and_charts_of(&body),
        [
            "One",
            "[360 x 216]",
            "Two",
            "Three",
            "[100 x 50]",
            "[120 x 60]",
            "Cell",
            "[90 x 40]",
            "Control",
            "[80 x 30]",
            "End",
        ]
    );
}

#[test]
fn a_chart_in_a_text_box_is_drawn_once() {
    let text = |text: &str| format!("<w:p><w:r><w:t>{text}</w:t></w:r></w:p>");
    let content: String = format!(
        "<w:txbxContent>{}<w:p>{}</w:p></w:txbxContent>",
        text("In the box"),
        inline_chart(100, 50)
    );
    let body: String = format!(
        r#"<w:p xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" xmlns:v="urn:schemas-microsoft-com:vml"><w:r><mc:AlternateContent><mc:Choice Requires="wps"><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="2540000" cy="1270000"/><wp:docPr id="2" name="Box"/><a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp><wps:cNvSpPr txBox="1"/><wps:spPr><a:prstGeom prst="rect"/></wps:spPr><wps:txbx>{content}</wps:txbx><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing></mc:Choice><mc:Fallback><w:pict><v:shape style="width:200pt;height:100pt"><v:textbox>{content}</v:textbox></v:shape></w:pict></mc:Fallback></mc:AlternateContent></w:r></w:p>{}"#,
        text("End"),
    );
    assert_eq!(
        texts_and_charts_of(&body),
        ["In the box", "[100 x 50]", "End"]
    );
}

#[test]
fn charts_without_a_place_of_their_own_follow_what_holds_them() {
    // No `wp:extent`, so nothing states a size.
    let chart: &str = r#"<w:r><w:drawing><wp:inline><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart r:id="rId4"/></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>"#;
    let paragraph =
        |text: &str, chart: &str| format!("<w:p><w:r><w:t>{text}</w:t></w:r>{chart}</w:p>");
    let body: String = format!(
        r#"{}<w:bookmarkStart w:id="0" w:name="x"/><w:bookmarkEnd w:id="0"/><w:p/>{}{}<w:tbl><w:tr><w:tc>{}</w:tc></w:tr></w:tbl><w:sdt><w:sdtContent>{}</w:sdtContent></w:sdt>{}"#,
        paragraph("One", chart),
        paragraph("Two", chart),
        paragraph("Three", ""),
        paragraph("Cell", chart),
        paragraph("Control", chart),
        paragraph("End", ""),
    );
    assert_eq!(
        texts_and_charts_of(&body),
        [
            "One", "[chart]", "Two", "[chart]", "Three", "Cell", "[chart]", "Control", "[chart]",
            "End",
        ]
    );
}

#[test]
fn test_parse_docx_with_pie_chart() {
    let document_xml = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
            xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
            xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
            xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"
            xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <w:body>
    <w:p>
      <w:r>
        <w:drawing>
          <wp:inline>
            <a:graphic>
              <a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart">
                <c:chart r:id="rId4"/>
              </a:graphicData>
            </a:graphic>
          </wp:inline>
        </w:drawing>
      </w:r>
    </w:p>
  </w:body>
</w:document>"#;

    let chart_xml = r#"<?xml version="1.0" encoding="UTF-8"?>
<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart">
  <c:chart>
    <c:plotArea>
      <c:pieChart>
        <c:ser>
          <c:cat><c:strLit>
            <c:pt idx="0"><c:v>A</c:v></c:pt>
            <c:pt idx="1"><c:v>B</c:v></c:pt>
            <c:pt idx="2"><c:v>C</c:v></c:pt>
          </c:strLit></c:cat>
          <c:val><c:numLit>
            <c:pt idx="0"><c:v>30</c:v></c:pt>
            <c:pt idx="1"><c:v>50</c:v></c:pt>
            <c:pt idx="2"><c:v>20</c:v></c:pt>
          </c:numLit></c:val>
        </c:ser>
      </c:pieChart>
    </c:plotArea>
  </c:chart>
</c:chartSpace>"#;

    let data = build_docx_with_chart(document_xml, chart_xml);
    let parser = DocxParser;
    let (doc, _warnings) = parser
        .parse(&data, &ConvertOptions::default())
        .expect("parse should succeed");

    let content = match &doc.pages[0] {
        Page::Flow(flow_page) => &flow_page.content,
        _ => panic!("Expected FlowPage"),
    };
    let chart_blocks: Vec<&Chart> = content
        .iter()
        .filter_map(|block| match block {
            Block::Chart(chart) => Some(chart.as_ref()),
            _ => None,
        })
        .collect();

    assert_eq!(chart_blocks.len(), 1);
    assert_eq!(chart_blocks[0].chart_type, ChartType::Pie);
    assert!(chart_blocks[0].title.is_none());
    assert_eq!(chart_blocks[0].categories, vec!["A", "B", "C"]);
    assert_eq!(chart_blocks[0].series[0].values, vec![30.0, 50.0, 20.0]);
}

fn build_docx_with_metadata(core_xml: &str) -> Vec<u8> {
    let mut zip = zip::ZipWriter::new(Cursor::new(Vec::new()));
    let options = zip::write::SimpleFileOptions::default();

    zip.start_file("[Content_Types].xml", options).unwrap();
    std::io::Write::write_all(
        &mut zip,
        br#"<?xml version="1.0" encoding="UTF-8"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
</Types>"#,
    )
    .unwrap();

    zip.start_file("_rels/.rels", options).unwrap();
    std::io::Write::write_all(
        &mut zip,
        br#"<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>"#,
    )
    .unwrap();

    zip.start_file("word/_rels/document.xml.rels", options)
        .unwrap();
    std::io::Write::write_all(
        &mut zip,
        br#"<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
</Relationships>"#,
    )
    .unwrap();

    zip.start_file("word/document.xml", options).unwrap();
    std::io::Write::write_all(
        &mut zip,
        br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
    <w:body>
        <w:p><w:r><w:t>Hello</w:t></w:r></w:p>
        <w:sectPr/>
    </w:body>
</w:document>"#,
    )
    .unwrap();

    zip.start_file("docProps/core.xml", options).unwrap();
    std::io::Write::write_all(&mut zip, core_xml.as_bytes()).unwrap();

    zip.finish().unwrap().into_inner()
}

#[test]
fn test_parse_docx_extracts_metadata() {
    let core_xml = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties"
    xmlns:dc="http://purl.org/dc/elements/1.1/"
    xmlns:dcterms="http://purl.org/dc/terms/"
    xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">
  <dc:title>My DOCX Title</dc:title>
  <dc:creator>DOCX Author</dc:creator>
  <dc:subject>DOCX Subject</dc:subject>
  <dc:description>DOCX description text</dc:description>
  <dcterms:created xsi:type="dcterms:W3CDTF">2024-03-15T08:00:00Z</dcterms:created>
  <dcterms:modified xsi:type="dcterms:W3CDTF">2024-04-20T12:30:00Z</dcterms:modified>
</cp:coreProperties>"#;

    let data = build_docx_with_metadata(core_xml);
    let parser = DocxParser;
    let (doc, _warnings) = parser.parse(&data, &ConvertOptions::default()).unwrap();

    assert_eq!(doc.metadata.title.as_deref(), Some("My DOCX Title"));
    assert_eq!(doc.metadata.author.as_deref(), Some("DOCX Author"));
    assert_eq!(doc.metadata.subject.as_deref(), Some("DOCX Subject"));
    assert_eq!(
        doc.metadata.description.as_deref(),
        Some("DOCX description text")
    );
    assert_eq!(
        doc.metadata.created.as_deref(),
        Some("2024-03-15T08:00:00Z")
    );
    assert_eq!(
        doc.metadata.modified.as_deref(),
        Some("2024-04-20T12:30:00Z")
    );
}

#[test]
fn test_parse_docx_without_metadata_no_crash() {
    let data = build_docx_with_document_xml(
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
    <w:body>
        <w:p><w:r><w:t>No metadata</w:t></w:r></w:p>
        <w:sectPr/>
    </w:body>
</w:document>"#,
    );
    let parser = DocxParser;
    let (doc, _warnings) = parser.parse(&data, &ConvertOptions::default()).unwrap();

    assert!(doc.metadata.title.is_none());
    assert!(doc.metadata.author.is_none());
}
