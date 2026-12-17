use super::*;
use crate::config::{ConvertOptions, PaperSize};
use crate::ir::PageSize;

fn letter_mapping() -> ConvertOptions {
    ConvertOptions {
        default_paper_size: Some(PaperSize::Letter),
        map_paper_size: true,
        ..ConvertOptions::default()
    }
}

fn apply(t: Transform, x: f64, y: f64) -> (f64, f64) {
    let p = typst::layout::Point::new(Abs::pt(x), Abs::pt(y)).transform(t);
    (p.x.to_pt(), p.y.to_pt())
}

/// Portrait A4 on Letter: 92%, centred across, a quarter of the spare
/// length down, as Excel's exports place it.
#[test]
fn portrait_a4_shrinks_onto_letter_where_excel_puts_it() {
    let t = mapping_transform((595.0, 842.0), (612.0, 792.0));
    let (x0, y0) = apply(t, 0.0, 0.0);
    let (x1, y1) = apply(t, 595.0, 842.0);
    assert!((x1 - x0 - 595.0 * 0.92).abs() < 1e-9);
    assert!((y1 - y0 - 842.0 * 0.92).abs() < 1e-9);
    assert!(
        (x0 - (612.0 - 547.4) / 2.0).abs() < 1e-9,
        "centred across: {x0}"
    );
    assert!(
        (y0 - (792.0 - 774.64) / 4.0).abs() < 1e-9,
        "quarter down: {y0}"
    );
}

/// Landscape swaps the axes: centred down the short side, a quarter of the
/// spare length across.
#[test]
fn landscape_a4_shrinks_onto_landscape_letter() {
    let t = mapping_transform((842.0, 595.0), (792.0, 612.0));
    let (x0, y0) = apply(t, 0.0, 0.0);
    assert!(
        (x0 - (792.0 - 774.64) / 4.0).abs() < 1e-9,
        "quarter across: {x0}"
    );
    assert!(
        (y0 - (612.0 - 547.4) / 2.0).abs() < 1e-9,
        "centred down: {y0}"
    );
}

#[test]
fn only_a4_pages_map_and_only_when_asked() {
    let a4 = PageSize {
        width: 595.0,
        height: 842.0,
    };
    let a4_landscape = PageSize {
        width: 842.0,
        height: 595.0,
    };
    let letter = PageSize {
        width: 612.0,
        height: 792.0,
    };
    let legal = PageSize {
        width: 612.0,
        height: 1008.0,
    };

    assert_eq!(mapped_paper(&a4, &letter_mapping()), Some((612.0, 792.0)));
    assert_eq!(
        mapped_paper(&a4_landscape, &letter_mapping()),
        Some((792.0, 612.0))
    );
    assert_eq!(mapped_paper(&letter, &letter_mapping()), None);
    assert_eq!(mapped_paper(&legal, &letter_mapping()), None);

    let off = ConvertOptions {
        map_paper_size: false,
        ..letter_mapping()
    };
    assert_eq!(mapped_paper(&a4, &off), None, "mapping is opt-in");
    let a4_default = ConvertOptions {
        default_paper_size: Some(PaperSize::A4),
        ..letter_mapping()
    };
    assert_eq!(
        mapped_paper(&a4, &a4_default),
        None,
        "A4 on A4 needs no mapping"
    );
    let forced = ConvertOptions {
        paper_size: Some(PaperSize::A4),
        ..letter_mapping()
    };
    assert_eq!(
        mapped_paper(&a4, &forced),
        None,
        "--paper overrides every sheet"
    );
}

#[cfg(not(target_arch = "wasm32"))]
mod rendered {
    use crate::config::{ConvertOptions, PaperSize};
    use crate::ir::{
        Block, Document, Margins, Metadata, Page, PageSize, Paragraph, ParagraphStyle, Run,
        SheetPage, StyleSheet, Table, TableCell, TableRow, TextStyle,
    };

    fn sheet(width: f64, height: f64) -> Page {
        let cell = TableCell {
            content: vec![Block::Paragraph(Paragraph {
                style: ParagraphStyle::default(),
                runs: vec![Run {
                    text: "Mapped".to_string(),
                    style: TextStyle::default(),
                    href: None,
                    footnote: None,
                    inline_box: None,
                }],
            })],
            ..TableCell::default()
        };
        Page::Sheet(SheetPage {
            name: "Sheet1".to_string(),
            size: PageSize { width, height },
            margins: Margins {
                top: 54.0,
                bottom: 54.0,
                left: 50.4,
                right: 50.4,
            },
            table: Table {
                rows: vec![TableRow {
                    cant_split: false,
                    minimum_height: None,
                    cells: vec![cell],
                    height: None,
                }],
                column_widths: vec![64.0],
                ..Table::default()
            },
            header: None,
            footer: None,
            charts: vec![],
            images: Vec::new(),
            text_boxes: Vec::new(),
            shapes: Vec::new(),
        })
    }

    #[derive(Default)]
    struct Probe {
        boxes: Vec<(f64, f64)>,
        /// Page index and origin of each glyph's baseline.
        glyphs: Vec<(usize, f64, f64)>,
    }

    impl pdf_extract::OutputDev for Probe {
        fn begin_page(
            &mut self,
            _page_num: u32,
            media_box: &pdf_extract::MediaBox,
            _art_box: Option<(f64, f64, f64, f64)>,
        ) -> Result<(), pdf_extract::OutputError> {
            self.boxes
                .push((media_box.urx - media_box.llx, media_box.ury - media_box.lly));
            Ok(())
        }
        fn end_page(&mut self) -> Result<(), pdf_extract::OutputError> {
            Ok(())
        }
        fn output_character(
            &mut self,
            transform: &pdf_extract::Transform,
            _width: f64,
            _spacing: f64,
            _font_size: f64,
            _character: &str,
        ) -> Result<(), pdf_extract::OutputError> {
            self.glyphs
                .push((self.boxes.len() - 1, transform.m31, transform.m32));
            Ok(())
        }
        fn begin_word(&mut self) -> Result<(), pdf_extract::OutputError> {
            Ok(())
        }
        fn end_word(&mut self) -> Result<(), pdf_extract::OutputError> {
            Ok(())
        }
        fn end_line(&mut self) -> Result<(), pdf_extract::OutputError> {
            Ok(())
        }
    }

    fn render(pages: Vec<Page>, options: &ConvertOptions) -> Probe {
        let doc = Document {
            metadata: Metadata::default(),
            pages,
            styles: StyleSheet::default(),
        };
        let output = crate::render::typst_gen::generate_typst_with_options(&doc, options).unwrap();
        let pdf = crate::render::pdf::compile_to_pdf(
            &output.source,
            &output.images,
            None,
            &[],
            false,
            false,
        )
        .unwrap();
        let document = pdf_extract::Document::load_mem(&pdf).unwrap();
        let mut probe = Probe::default();
        pdf_extract::output_doc(&document, &mut probe).unwrap();
        probe
    }

    fn letter_mapping() -> ConvertOptions {
        ConvertOptions {
            default_paper_size: Some(PaperSize::Letter),
            map_paper_size: true,
            ..ConvertOptions::default()
        }
    }

    /// An A4 sheet comes out on Letter, its first glyph moved where 92% about
    /// Excel's seat puts it; the next, unmapped Letter sheet keeps its own
    /// paper and placement.
    #[test]
    fn a4_sheet_prints_shrunk_onto_letter_and_the_next_sheet_is_left_alone() {
        let plain = render(
            vec![sheet(595.0, 842.0), sheet(612.0, 792.0)],
            &ConvertOptions::default(),
        );
        let mapped = render(
            vec![sheet(595.0, 842.0), sheet(612.0, 792.0)],
            &letter_mapping(),
        );
        assert_eq!(plain.boxes, vec![(595.0, 842.0), (612.0, 792.0)]);
        assert_eq!(mapped.boxes, vec![(612.0, 792.0), (612.0, 792.0)]);

        let first = |probe: &Probe, page: usize| {
            *probe
                .glyphs
                .iter()
                .find(|glyph| glyph.0 == page)
                .expect("a glyph on the page")
        };
        // PDF y runs up from the bottom; turn it into distance from the top.
        let (_, x, y) = first(&plain, 0);
        let (_, mx, my) = first(&mapped, 0);
        let (top, mapped_top) = (842.0 - y, 792.0 - my);
        let dx = (612.0 - 595.0 * 0.92) / 2.0;
        let dy = (792.0 - 842.0 * 0.92) / 4.0;
        assert!((mx - (x * 0.92 + dx)).abs() < 0.05, "x {x} -> {mx}");
        assert!(
            (mapped_top - (top * 0.92 + dy)).abs() < 0.05,
            "top {top} -> {mapped_top}"
        );

        assert_eq!(first(&plain, 1), first(&mapped, 1));
    }

    #[test]
    fn without_the_option_an_a4_sheet_stays_a4() {
        let options = ConvertOptions {
            default_paper_size: Some(PaperSize::Letter),
            ..ConvertOptions::default()
        };
        assert_eq!(
            render(vec![sheet(595.0, 842.0)], &options).boxes,
            vec![(595.0, 842.0)]
        );
    }
}
