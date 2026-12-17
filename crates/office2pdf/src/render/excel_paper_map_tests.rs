use super::*;

fn margins(left: f64, right: f64, top: f64, bottom: f64) -> Margins {
    Margins {
        top,
        right,
        bottom,
        left,
    }
}

/// Portrait A4 on Letter keeps its margins: the top margin stays where it
/// is, and the shrunk width between the side margins is centred.
#[test]
fn portrait_a4_keeps_its_top_margin_and_centres_across() {
    let page = margins(50.4, 50.4, 54.0, 54.0);
    let mapping = mapping((595.0, 842.0), (612.0, 792.0), &page, 0.92);
    // The top margin line maps onto itself.
    assert!((mapping.dy + 0.92 * 54.0 - 54.0).abs() < 1e-9);
    // As much room left of the shrunk printable width as right of it.
    let left = mapping.dx + 0.92 * 50.4;
    let right = mapping.dx + 0.92 * (595.0 - 50.4);
    assert!((left - 50.4 - (612.0 - 50.4 - right)).abs() < 1e-9);
}

/// Unequal side margins are centred between, not across the paper.
#[test]
fn unequal_side_margins_centre_between_the_margins() {
    let page = margins(18.0, 108.0, 54.0, 54.0);
    let mapping = mapping((595.0, 842.0), (612.0, 792.0), &page, 0.91);
    let left = mapping.dx + mapping.scale * 18.0;
    let right = mapping.dx + mapping.scale * (595.0 - 108.0);
    assert!((left - 18.0 - (612.0 - 108.0 - right)).abs() < 1e-9);
}

/// Landscape swaps the axes: the left margin stays and the shrunk height is
/// centred between the top and bottom margins.
#[test]
fn landscape_a4_keeps_its_left_margin_and_centres_down() {
    let page = margins(108.0, 108.0, 54.0, 54.0);
    let mapping = mapping((842.0, 595.0), (792.0, 612.0), &page, 0.91);
    assert!((mapping.dx + 0.91 * 108.0 - 108.0).abs() < 1e-9);
    let top = mapping.dy + 0.91 * 54.0;
    let bottom = mapping.dy + 0.91 * (595.0 - 54.0);
    assert!((top - 54.0 - (612.0 - 54.0 - bottom)).abs() < 1e-9);
}

#[cfg(not(target_arch = "wasm32"))]
mod rendered {
    use crate::config::{ConvertOptions, PaperSize};
    use crate::ir::{
        Block, Document, Margins, Metadata, Page, PageSize, PaperMap, Paragraph, ParagraphStyle,
        Run, SheetPage, StyleSheet, Table, TableCell, TableRow, TextStyle,
    };

    const LETTER: PaperMap = PaperMap {
        paper: PageSize {
            width: 612.0,
            height: 792.0,
        },
        scale: 0.92,
    };

    fn sheet(width: f64, height: f64, paper_map: Option<PaperMap>) -> Page {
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
            paper_map,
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
            vec![sheet(595.0, 842.0, Some(LETTER)), sheet(612.0, 792.0, None)],
            &ConvertOptions::default(),
        );
        let mapped = render(
            vec![sheet(595.0, 842.0, Some(LETTER)), sheet(612.0, 792.0, None)],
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
        let expected = super::super::mapping(
            (595.0, 842.0),
            (612.0, 792.0),
            &Margins {
                top: 54.0,
                bottom: 54.0,
                left: 50.4,
                right: 50.4,
            },
            0.92,
        );
        let (dx, dy) = (expected.dx, expected.dy);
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
            render(vec![sheet(595.0, 842.0, Some(LETTER))], &options).boxes,
            vec![(595.0, 842.0)]
        );
    }

    /// A glyph run's start: x and a distance from one edge of the page.
    type Glyph = (f64, f64);

    /// Glyph baselines of the header (above `band`) and footer (below it from
    /// the bottom) of one page, as (x, distance from the top) and (x,
    /// distance from the bottom).
    fn marginals(probe: &Probe, page: usize, height: f64, band: f64) -> (Vec<Glyph>, Vec<Glyph>) {
        let on_page = probe.glyphs.iter().filter(|glyph| glyph.0 == page);
        let header = on_page
            .clone()
            .map(|&(_, x, y)| (x, height - y))
            .filter(|&(_, top)| top < band)
            .collect();
        let footer = on_page
            .map(|&(_, x, y)| (x, y))
            .filter(|&(_, bottom)| bottom < band)
            .collect();
        (header, footer)
    }

    /// On a mapped page Excel shrinks the header and footer text with the
    /// page but keeps them at their own margins from the paper's edges, and
    /// the right section at its right margin; only the left section moves
    /// with the page (issue #2515). Compared here against the same sheet
    /// unmapped, so the rule is tested rather than where Typst seats text.
    #[test]
    fn mapped_header_and_footer_keep_their_margins_from_the_paper() {
        let data = include_bytes!(concat!(
            env!("CARGO_MANIFEST_DIR"),
            "/../../tests/fixtures/xlsx/excel_paper_map.xlsx"
        ));
        let pdf = |options: &ConvertOptions| {
            let result = crate::convert_bytes(data, crate::config::Format::Xlsx, options).unwrap();
            let document = pdf_extract::Document::load_mem(&result.pdf).unwrap();
            let mut probe = Probe::default();
            pdf_extract::output_doc(&document, &mut probe).unwrap();
            probe
        };
        let plain = pdf(&ConvertOptions::default());
        let mapped = pdf(&letter_mapping());
        // 0.3in header and footer margins; the fixture's first page is A4
        // portrait and its third A4 landscape.
        let (margin, s) = (21.6, 0.92);
        for (page, a4, letter) in [
            (0, (595.0, 842.0), (612.0, 792.0)),
            (2, (842.0, 595.0), (792.0, 612.0)),
        ] {
            let (header, footer) = marginals(&plain, page, a4.1, 45.0);
            let (mapped_header, mapped_footer) = marginals(&mapped, page, letter.1, 45.0);
            assert!(!header.is_empty() && !footer.is_empty(), "page {page}");
            assert_eq!(header.len(), mapped_header.len(), "page {page}");
            assert_eq!(footer.len(), mapped_footer.len(), "page {page}");

            // Down the page: shrunk about the header margin and the footer
            // margin, measured from the paper's own edges.
            for (&(_, top), &(_, mapped_top)) in header.iter().zip(&mapped_header) {
                let expected = margin + s * (top - margin);
                assert!(
                    (mapped_top - expected).abs() < 0.1,
                    "page {page} header {mapped_top} vs {expected}"
                );
            }
            for (&(_, bottom), &(_, mapped_bottom)) in footer.iter().zip(&mapped_footer) {
                let expected = margin + s * (bottom - margin);
                assert!(
                    (mapped_bottom - expected).abs() < 0.1,
                    "page {page} footer {mapped_bottom} vs {expected}"
                );
            }

            // Across: the left section starts where the page moves it; the
            // right section, which pdf-extract reports by where its run
            // starts, still ends on the right margin (0.7in), now measured
            // from the paper's right edge, at 92% of its own width.
            let right_margin = 50.4;
            let page_margins = Margins {
                top: 54.0,
                bottom: 54.0,
                left: 50.4,
                right: right_margin,
            };
            let mapping = super::super::mapping(a4, letter, &page_margins, 0.92);
            let (tx, s) = (mapping.dx, mapping.scale);
            let first = |glyphs: &[(f64, f64)]| glyphs.iter().map(|g| g.0).fold(f64::MAX, f64::min);
            let last = |glyphs: &[(f64, f64)]| glyphs.iter().map(|g| g.0).fold(f64::MIN, f64::max);
            for (own, moved) in [(&header, &mapped_header), (&footer, &mapped_footer)] {
                let expected_left = tx + s * first(own);
                assert!(
                    (first(moved) - expected_left).abs() < 0.1,
                    "page {page} left {} vs {expected_left}",
                    first(moved)
                );
                let own_width = a4.0 - right_margin - last(own);
                let expected_right = letter.0 - right_margin - s * own_width;
                assert!(
                    (last(moved) - expected_right).abs() < 0.1,
                    "page {page} right {} vs {expected_right}",
                    last(moved)
                );
            }
        }
    }
}
