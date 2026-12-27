use crate::ir::*;

pub(super) fn make_simple_document(text: &str) -> Document {
    Document {
        metadata: Metadata::default(),
        pages: vec![Page::Flow(FlowPage {
            first_header: None,
            even_pages: None,
            first_footer: None,
            size: PageSize::default(),
            margins: Margins::default(),
            content: vec![Block::Paragraph(Paragraph {
                style: ParagraphStyle::default(),
                runs: vec![Run {
                    text: text.to_string(),
                    style: TextStyle::default(),
                    href: None,
                    footnote: None,
                    inline_box: None,
                }],
            })],
            header: None,
            footer: None,
            columns: None,
            line_grid_pitch: None,
            line_grid_snaps_lines: false,
            line_grid_snaps_cell_lines: false,
            page_numbering: None,
            page_borders: None,
            line_numbering: None,
            vertical_alignment: None,
        })],
        styles: StyleSheet::default(),
    }
}

pub(super) fn build_docx_with_title(title: &str) -> Vec<u8> {
    use std::io::{Cursor, Write};

    let mut zip = zip::ZipWriter::new(Cursor::new(Vec::new()));
    let options = zip::write::SimpleFileOptions::default();

    zip.start_file("[Content_Types].xml", options).unwrap();
    Write::write_all(&mut zip, br#"<?xml version="1.0" encoding="UTF-8"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
</Types>"#).unwrap();

    zip.start_file("_rels/.rels", options).unwrap();
    Write::write_all(&mut zip, br#"<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>"#).unwrap();

    zip.start_file("word/_rels/document.xml.rels", options)
        .unwrap();
    Write::write_all(
        &mut zip,
        br#"<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
</Relationships>"#,
    )
    .unwrap();

    zip.start_file("word/document.xml", options).unwrap();
    Write::write_all(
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
    let core_xml = format!(
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties"
    xmlns:dc="http://purl.org/dc/elements/1.1/">
  <dc:title>{title}</dc:title>
</cp:coreProperties>"#
    );
    Write::write_all(&mut zip, core_xml.as_bytes()).unwrap();

    zip.finish().unwrap().into_inner()
}

pub(super) fn make_test_png() -> Vec<u8> {
    fn png_crc32(chunk_type: &[u8], data: &[u8]) -> u32 {
        let mut crc: u32 = 0xFFFF_FFFF;
        for &byte in chunk_type.iter().chain(data.iter()) {
            crc ^= byte as u32;
            for _ in 0..8 {
                if crc & 1 != 0 {
                    crc = (crc >> 1) ^ 0xEDB8_8320;
                } else {
                    crc >>= 1;
                }
            }
        }
        crc ^ 0xFFFF_FFFF
    }

    let mut png = Vec::new();
    png.extend_from_slice(&[0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A]);
    let ihdr_data: [u8; 13] = [
        0x00, 0x00, 0x00, 0x01, 0x00, 0x00, 0x00, 0x01, 0x08, 0x02, 0x00, 0x00, 0x00,
    ];
    let ihdr_type = b"IHDR";
    png.extend_from_slice(&(ihdr_data.len() as u32).to_be_bytes());
    png.extend_from_slice(ihdr_type);
    png.extend_from_slice(&ihdr_data);
    png.extend_from_slice(&png_crc32(ihdr_type, &ihdr_data).to_be_bytes());
    let idat_data: [u8; 15] = [
        0x78, 0x01, 0x01, 0x04, 0x00, 0xFB, 0xFF, 0x00, 0xFF, 0x00, 0x00, 0x03, 0x01, 0x01, 0x00,
    ];
    let idat_type = b"IDAT";
    png.extend_from_slice(&(idat_data.len() as u32).to_be_bytes());
    png.extend_from_slice(idat_type);
    png.extend_from_slice(&idat_data);
    png.extend_from_slice(&png_crc32(idat_type, &idat_data).to_be_bytes());
    let iend_type = b"IEND";
    png.extend_from_slice(&0u32.to_be_bytes());
    png.extend_from_slice(iend_type);
    png.extend_from_slice(&png_crc32(iend_type, &[]).to_be_bytes());
    png
}

pub(super) fn build_test_docx() -> Vec<u8> {
    use std::io::Cursor;

    let docx = docx_rs::Docx::new()
        .add_paragraph(
            docx_rs::Paragraph::new().add_run(docx_rs::Run::new().add_text("Hello from DOCX")),
        )
        .add_paragraph(
            docx_rs::Paragraph::new()
                .add_run(docx_rs::Run::new().add_text("Second paragraph").bold()),
        );
    let mut cursor = Cursor::new(Vec::new());
    docx.build().pack(&mut cursor).unwrap();
    cursor.into_inner()
}

pub(super) fn build_test_xlsx() -> Vec<u8> {
    use std::io::Cursor;

    let mut book = umya_spreadsheet::new_file();
    {
        let sheet = book.get_sheet_mut(&0).unwrap();
        sheet.get_cell_mut("A1").set_value("Name");
        sheet.get_cell_mut("B1").set_value("Value");
        sheet.get_cell_mut("A2").set_value("Item 1");
        sheet.get_cell_mut("B2").set_value("100");
    }
    let mut cursor = Cursor::new(Vec::new());
    umya_spreadsheet::writer::xlsx::write_writer(&book, &mut cursor).unwrap();
    cursor.into_inner()
}

pub(super) fn build_test_pptx() -> Vec<u8> {
    use std::io::{Cursor, Write};

    let mut zip = zip::ZipWriter::new(Cursor::new(Vec::new()));
    let opts = zip::write::SimpleFileOptions::default();

    zip.start_file("[Content_Types].xml", opts).unwrap();
    zip.write_all(
        br#"<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/ppt/slides/slide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/></Types>"#,
    ).unwrap();

    zip.start_file("_rels/.rels", opts).unwrap();
    zip.write_all(
        br#"<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/></Relationships>"#,
    ).unwrap();

    zip.start_file("ppt/presentation.xml", opts).unwrap();
    zip.write_all(
        br#"<?xml version="1.0" encoding="UTF-8"?><p:presentation xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:sldSz cx="9144000" cy="6858000"/><p:sldIdLst><p:sldId id="256" r:id="rId2"/></p:sldIdLst></p:presentation>"#,
    ).unwrap();

    zip.start_file("ppt/_rels/presentation.xml.rels", opts)
        .unwrap();
    zip.write_all(
        br#"<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide1.xml"/></Relationships>"#,
    ).unwrap();

    zip.start_file("ppt/slides/slide1.xml", opts).unwrap();
    zip.write_all(
        br#"<?xml version="1.0" encoding="UTF-8"?><p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/><p:sp><p:nvSpPr><p:cNvPr id="2" name="TextBox 1"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="457200" y="274638"/><a:ext cx="8229600" cy="1143000"/></a:xfrm></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Hello from PPTX</a:t></a:r></a:p></p:txBody></p:sp></p:spTree></p:cSld></p:sld>"#,
    ).unwrap();

    zip.start_file("ppt/slides/_rels/slide1.xml.rels", opts)
        .unwrap();
    zip.write_all(
        br#"<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>"#,
    ).unwrap();

    zip.finish().unwrap().into_inner()
}

pub(super) fn make_test_docx_bytes() -> Vec<u8> {
    let docx = docx_rs::Docx::new().add_paragraph(
        docx_rs::Paragraph::new().add_run(docx_rs::Run::new().add_text("Hello metrics")),
    );
    let mut buf = std::io::Cursor::new(Vec::new());
    docx.build().pack(&mut buf).unwrap();
    buf.into_inner()
}

// ── Shared OOXML fixture builders ───────────────────────────────────────
// Builders used verbatim by more than one sibling `*_tests.rs` module live
// here; single-use or diverging variants stay local to their test file.

/// One `<a:tr>` PPTX table row with a plain text cell per entry.
pub(crate) fn make_table_row(cells: &[&str]) -> String {
    let mut xml = String::from(r#"<a:tr h="370840">"#);
    for text in cells {
        xml.push_str(&format!(
            r#"<a:tc><a:txBody><a:bodyPr/><a:p><a:r><a:rPr lang="en-US"/><a:t>{text}</a:t></a:r></a:p></a:txBody><a:tcPr/></a:tc>"#
        ));
    }
    xml.push_str("</a:tr>");
    xml
}

/// A `<p:graphicFrame>` wrapping a PPTX table with the given geometry (EMU).
pub(crate) fn make_table_graphic_frame(
    x: i64,
    y: i64,
    cx: i64,
    cy: i64,
    col_widths_emu: &[i64],
    rows_xml: &str,
) -> String {
    let mut grid = String::new();
    for width in col_widths_emu {
        grid.push_str(&format!(r#"<a:gridCol w="{width}"/>"#));
    }
    format!(
        r#"<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="4" name="Table"/><p:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="{x}" y="{y}"/><a:ext cx="{cx}" cy="{cy}"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr/><a:tblGrid>{grid}</a:tblGrid>{rows_xml}</a:tbl></a:graphicData></a:graphic></p:graphicFrame>"#
    )
}

/// A minimal 1x1 red-rect SVG image.
pub(crate) fn make_test_svg() -> Vec<u8> {
    br##"<svg xmlns="http://www.w3.org/2000/svg" width="1" height="1" viewBox="0 0 1 1"><rect width="1" height="1" fill="#ff0000"/></svg>"##.to_vec()
}

/// A legacy `kern` table holding one horizontal format-0 pair.
///
/// The value is the one `Posterama Bold` states for `T`/`A`, which is where
/// the two kern sources of issue #1116 disagree.
pub(crate) fn make_legacy_kern_table() -> Vec<u8> {
    let mut kern: Vec<u8> = Vec::new();
    kern.extend_from_slice(&0u16.to_be_bytes()); // version
    kern.extend_from_slice(&1u16.to_be_bytes()); // nTables
    kern.extend_from_slice(&0u16.to_be_bytes()); // subtable version
    kern.extend_from_slice(&22u16.to_be_bytes()); // subtable length
    kern.extend_from_slice(&1u16.to_be_bytes()); // coverage: horizontal, format 0
    kern.extend_from_slice(&1u16.to_be_bytes()); // nPairs
    kern.extend_from_slice(&0u16.to_be_bytes()); // searchRange
    kern.extend_from_slice(&0u16.to_be_bytes()); // entrySelector
    kern.extend_from_slice(&0u16.to_be_bytes()); // rangeShift
    kern.extend_from_slice(&1u16.to_be_bytes()); // left glyph
    kern.extend_from_slice(&2u16.to_be_bytes()); // right glyph
    kern.extend_from_slice(&(-102i16).to_be_bytes()); // value
    kern
}

/// A real, shapeable face carrying both kern sources: `data` with a legacy
/// `kern` table appended and its table directory rebuilt around the extra
/// record.
///
/// No face the repository ships states its pairs twice, so a test that needs
/// the shape issue #1116 is about has to build one.
pub(crate) fn make_face_carrying_both_kern_sources(data: &[u8]) -> Vec<u8> {
    make_face_with_legacy_kern_table(data, &make_legacy_kern_table())
}

/// Attach a test's horizontal pair table to a shapeable face without changing
/// its glyphs or nominal advances.
pub(crate) fn make_face_with_legacy_kern_table(data: &[u8], kern: &[u8]) -> Vec<u8> {
    let read_u16 = |offset: usize| -> usize {
        usize::from(u16::from_be_bytes(
            data[offset..offset + 2].try_into().expect("two bytes"),
        ))
    };
    let count: usize = read_u16(4);

    // One more record pushes every table body 16 bytes along. The bodies hold
    // table-relative offsets only, so they move unchanged.
    let body_start: usize = 12 + 16 * (count + 1);
    let mut body: Vec<u8> = Vec::new();
    let mut records: Vec<([u8; 4], u32, u32)> = Vec::with_capacity(count + 1);
    for index in 0..count {
        let record: usize = 12 + 16 * index;
        let tag: [u8; 4] = data[record..record + 4].try_into().expect("four bytes");
        let offset: u32 = u32::from_be_bytes(
            data[record + 8..record + 12]
                .try_into()
                .expect("four bytes"),
        );
        let length: u32 = u32::from_be_bytes(
            data[record + 12..record + 16]
                .try_into()
                .expect("four bytes"),
        );
        while !(body_start + body.len()).is_multiple_of(4) {
            body.push(0);
        }
        records.push((tag, (body_start + body.len()) as u32, length));
        let start: usize = offset as usize;
        body.extend_from_slice(&data[start..start + length as usize]);
    }

    while !(body_start + body.len()).is_multiple_of(4) {
        body.push(0);
    }
    records.push((
        *b"kern",
        (body_start + body.len()) as u32,
        kern.len() as u32,
    ));
    body.extend_from_slice(kern);

    // A table directory is stated in tag order.
    records.sort_by_key(|(tag, _, _)| *tag);

    let mut face: Vec<u8> = Vec::new();
    face.extend_from_slice(&data[..4]); // sfntVersion
    face.extend_from_slice(&((count + 1) as u16).to_be_bytes());
    face.extend_from_slice(&data[6..12]); // searchRange, entrySelector, rangeShift
    for (tag, offset, length) in &records {
        face.extend_from_slice(tag);
        face.extend_from_slice(&0u32.to_be_bytes()); // checkSum
        face.extend_from_slice(&offset.to_be_bytes());
        face.extend_from_slice(&length.to_be_bytes());
    }
    face.extend_from_slice(&body);
    face
}

/// Whether a face still offers the GPOS `kern` feature a shaper would take its
/// pair adjustments from.
pub(crate) fn states_a_gpos_kern_feature(font: &typst::text::Font) -> bool {
    crate::render::pdf::measured_instance(font)
        .ttf()
        .tables()
        .gpos
        .is_some_and(|gpos| {
            gpos.features
                .into_iter()
                .any(|feature| feature.tag.to_bytes() == *b"kern")
        })
}

/// `font_bytes` with its `hhea` line gap rewritten to `line_gap` font units,
/// leaving every other table — the PostScript name above all — untouched.
///
/// Works on any sfnt table directory, CFF-flavoured OpenType included, so a
/// tracked face can stand in for one whose only difference is its line gap.
pub(crate) fn make_face_with_hhea_line_gap(mut font_bytes: Vec<u8>, line_gap: i16) -> Vec<u8> {
    let table_count = usize::from(u16::from_be_bytes([font_bytes[4], font_bytes[5]]));
    let hhea_offset: usize = (0..table_count)
        .map(|record| 12 + record * 16)
        .find(|&record| &font_bytes[record..record + 4] == b"hhea")
        .map(|record| {
            u32::from_be_bytes([
                font_bytes[record + 8],
                font_bytes[record + 9],
                font_bytes[record + 10],
                font_bytes[record + 11],
            ]) as usize
        })
        .expect("an sfnt face carries an hhea table");
    // `hhea`: version (4 bytes), ascender (2), descender (2), lineGap (2).
    font_bytes[hhea_offset + 8..hhea_offset + 10].copy_from_slice(&line_gap.to_be_bytes());
    font_bytes
}

/// The face this host substitutes for Trebuchet MS, the Normal font of the
/// budget workbook `issue_1181_fit_to_height.xlsx`, when it has one.
///
/// Tests pinning that workbook's native geometry skip on such a host. The
/// sheet's column unit is priced off the Normal font's digit advance, and a
/// substitute with other digits re-fits the whole sheet: Ubuntu's 564/1000em
/// prints a 6pt unit at 10pt where Trebuchet MS's 1074/2048em prints 5pt, so
/// the sheet fits at 0.74 instead of Excel's 0.78 (issue #2208). A host with
/// no face at all still runs them, on the Calibri default's same 5pt unit.
///
/// TODO(#2210): the column unit should not follow a substitute.
pub(crate) fn budget_normal_font_substitute() -> Option<String> {
    crate::render::pdf::substitute_face_family("Trebuchet MS")
}

/// Whether `family`'s own face answers its metric lookups on this host: not a
/// substitute its chain reached, and not nothing at all.
///
/// `font_line_metrics_em(family).is_some()` alone holds for a substitute too,
/// which then answers with its own metrics (issue #2208), and for a family
/// with reference line metrics even where no face resolves (issue #2247). The
/// cap height is read from the shaped face alone, so it tells a resolved face
/// from none.
#[cfg(not(target_arch = "wasm32"))]
pub(crate) fn has_own_face(family: &str) -> bool {
    crate::render::pdf::font_cap_height_em(family).is_some()
        && crate::render::pdf::substitute_face_family(family).is_none()
}
