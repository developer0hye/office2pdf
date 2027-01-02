/// Supported input document formats.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
#[cfg_attr(feature = "typescript", derive(ts_rs::TS))]
pub enum Format {
    Docx,
    Pptx,
    Xlsx,
}

impl Format {
    /// Detect format from file extension.
    pub fn from_extension(ext: &str) -> Option<Self> {
        match ext.to_ascii_lowercase().as_str() {
            "docx" => Some(Self::Docx),
            "pptx" => Some(Self::Pptx),
            "xlsx" => Some(Self::Xlsx),
            _ => None,
        }
    }
}

/// A range of slide numbers (1-indexed) for PPTX conversion.
#[derive(Debug, Clone, PartialEq, Eq)]
#[cfg_attr(feature = "typescript", derive(ts_rs::TS))]
pub struct SlideRange {
    /// Start slide number (1-indexed, inclusive).
    pub start: u32,
    /// End slide number (1-indexed, inclusive).
    pub end: u32,
}

impl SlideRange {
    /// Create a new slide range (1-indexed, inclusive on both ends).
    pub fn new(start: u32, end: u32) -> Self {
        Self { start, end }
    }

    /// Check if a 1-indexed slide number is within this range.
    pub fn contains(&self, slide_number: u32) -> bool {
        slide_number >= self.start && slide_number <= self.end
    }

    /// Parse a slide range string like "1-5" or "3".
    pub fn parse(s: &str) -> Result<Self, String> {
        if let Some((start_str, end_str)) = s.split_once('-') {
            let start: u32 = start_str
                .trim()
                .parse()
                .map_err(|_| format!("invalid start number: {start_str}"))?;
            let end: u32 = end_str
                .trim()
                .parse()
                .map_err(|_| format!("invalid end number: {end_str}"))?;
            if start == 0 || end == 0 {
                return Err("slide numbers must be >= 1".to_string());
            }
            if start > end {
                return Err(format!("start ({start}) must be <= end ({end})"));
            }
            Ok(Self::new(start, end))
        } else {
            let n: u32 = s
                .trim()
                .parse()
                .map_err(|_| format!("invalid slide number: {s}"))?;
            if n == 0 {
                return Err("slide number must be >= 1".to_string());
            }
            Ok(Self::new(n, n))
        }
    }
}

/// PDF/A level (ISO 19005 part and conformance level) to enforce compliance
/// with.
///
/// The exporter validates the output against the level and fails the
/// conversion when the document uses something the level forbids, such as
/// transparency under PDF/A-1. Accessible levels (`a`) require a tagged PDF,
/// so they turn tagging on as [`ConvertOptions::pdf_ua`] does. PDF/A-4
/// requires PDF 2.0, which PDF/UA-1 does not allow, so the PDF/A-4 levels
/// cannot be combined with `pdf_ua`. The converter writes no embedded files;
/// the PDF/A-3 and PDF/A-4f levels only declare that a later tool may attach
/// them.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
#[cfg_attr(feature = "typescript", derive(ts_rs::TS))]
pub enum PdfStandard {
    /// PDF/A-1b: PDF 1.4 based, basic conformance.
    PdfA1b,
    /// PDF/A-1a: PDF/A-1 with accessible conformance; implies tagging.
    PdfA1a,
    /// PDF/A-2b: PDF 1.7 based, basic conformance.
    PdfA2b,
    /// PDF/A-2u: PDF/A-2 with Unicode conformance.
    PdfA2u,
    /// PDF/A-2a: PDF/A-2 with accessible conformance; implies tagging.
    PdfA2a,
    /// PDF/A-3b: PDF/A-2b that allows embedded files of any type.
    PdfA3b,
    /// PDF/A-3u: PDF/A-3 with Unicode conformance.
    PdfA3u,
    /// PDF/A-3a: PDF/A-3 with accessible conformance; implies tagging.
    PdfA3a,
    /// PDF/A-4: PDF 2.0 based.
    PdfA4,
    /// PDF/A-4f: PDF/A-4 that allows embedded files.
    PdfA4f,
    /// PDF/A-4e: PDF/A-4 for engineering documents.
    PdfA4e,
}

impl PdfStandard {
    /// Whether the level requires a tagged PDF: the accessible levels
    /// (a-1a, a-2a, a-3a). Krilla writes a structure tree for them by itself,
    /// but only Typst's tagging fills it with the document's headings,
    /// paragraphs and tables.
    pub(crate) fn requires_tagging(self) -> bool {
        matches!(self, Self::PdfA1a | Self::PdfA2a | Self::PdfA3a)
    }

    /// Parse a PDF/A level name (case-insensitive): "a-1b", "a-1a", "a-2b",
    /// "a-2u", "a-2a", "a-3b", "a-3u", "a-3a", "a-4", "a-4f" or "a-4e".
    pub fn parse(s: &str) -> Result<Self, String> {
        match s.to_ascii_lowercase().as_str() {
            "a-1b" => Ok(Self::PdfA1b),
            "a-1a" => Ok(Self::PdfA1a),
            "a-2b" => Ok(Self::PdfA2b),
            "a-2u" => Ok(Self::PdfA2u),
            "a-2a" => Ok(Self::PdfA2a),
            "a-3b" => Ok(Self::PdfA3b),
            "a-3u" => Ok(Self::PdfA3u),
            "a-3a" => Ok(Self::PdfA3a),
            "a-4" => Ok(Self::PdfA4),
            "a-4f" => Ok(Self::PdfA4f),
            "a-4e" => Ok(Self::PdfA4e),
            _ => Err(format!(
                "unknown PDF/A level: {s}; expected one of: \
                 a-1b, a-1a, a-2b, a-2u, a-2a, a-3b, a-3u, a-3a, a-4, a-4f, a-4e"
            )),
        }
    }
}

/// Paper size for output PDF.
#[derive(Debug, Clone, PartialEq)]
#[cfg_attr(feature = "typescript", derive(ts_rs::TS))]
pub enum PaperSize {
    /// A4: 595.28pt × 841.89pt (210mm × 297mm).
    A4,
    /// US Letter: 612pt × 792pt (8.5in × 11in).
    Letter,
    /// US Legal: 612pt × 1008pt (8.5in × 14in).
    Legal,
    /// Custom dimensions in points.
    Custom { width: f64, height: f64 },
}

impl PaperSize {
    /// Returns (width, height) in points.
    pub fn dimensions(&self) -> (f64, f64) {
        use crate::defaults;
        match self {
            Self::A4 => (defaults::A4_WIDTH_PT, defaults::A4_HEIGHT_PT),
            Self::Letter => (defaults::LETTER_WIDTH_PT, defaults::LETTER_HEIGHT_PT),
            Self::Legal => (defaults::LEGAL_WIDTH_PT, defaults::LEGAL_HEIGHT_PT),
            Self::Custom { width, height } => (*width, *height),
        }
    }

    /// Parse a paper size string (case-insensitive): "a4", "letter", "legal".
    pub fn parse(s: &str) -> Result<Self, String> {
        match s.to_ascii_lowercase().as_str() {
            "a4" => Ok(Self::A4),
            "letter" => Ok(Self::Letter),
            "legal" => Ok(Self::Legal),
            _ => Err(format!(
                "unknown paper size: {s}; expected one of: a4, letter, legal"
            )),
        }
    }
}

/// The user-interface script of the Excel installation whose printing an XLSX
/// conversion reproduces.
///
/// A font that defers to the theme (`<scheme val="minor"/>`, often the
/// Normal font) is resolved through the theme face for the script of
/// Excel's *user interface*, not of the cell text. The same workbook therefore
/// paints, lays out rows and sizes columns in a different face depending on
/// the language Excel runs in.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
#[cfg_attr(feature = "typescript", derive(ts_rs::TS))]
pub enum XlsxUiScript {
    /// A Korean user interface: the theme's `<a:font script="Hang">` face,
    /// then its East Asian `<a:ea>` face. The default preserves the historical
    /// calibration against native Korean-UI Excel exports.
    #[default]
    Hangul,
    /// A Latin-script user interface (English, Danish, German, ...): the
    /// theme's `<a:latin>` face, which then lays out like a face the font
    /// names outright.
    Latin,
}

impl XlsxUiScript {
    /// Parse a UI script name (case-insensitive): "hangul" or "latin".
    pub fn parse(s: &str) -> Result<Self, String> {
        match s.to_ascii_lowercase().as_str() {
            "hangul" => Ok(Self::Hangul),
            "latin" => Ok(Self::Latin),
            _ => Err(format!(
                "unknown XLSX UI script: {s}; expected one of: hangul, latin"
            )),
        }
    }
}

/// Options controlling the conversion process.
#[derive(Debug, Clone, Default)]
#[cfg_attr(feature = "typescript", derive(ts_rs::TS))]
pub struct ConvertOptions {
    /// Filter XLSX sheets by name. Only sheets whose names are in this list
    /// are included, hidden ones among them. If `None`, every sheet the
    /// workbook does not hide is included — Excel prints no `hidden` or
    /// `veryHidden` sheet.
    pub sheet_names: Option<Vec<String>>,
    /// The UI script of the Excel whose printing XLSX conversion reproduces;
    /// it decides which theme face a scheme font resolves to. Defaults to
    /// [`XlsxUiScript::Hangul`]; use [`XlsxUiScript::Latin`] for workbooks
    /// printed from an English, Danish, German or other Latin-script Excel.
    pub xlsx_ui_script: XlsxUiScript,
    /// Print XLSX rows the workbook hides (`<row hidden="1">`), rows an
    /// AutoFilter hides among them. Defaults to `false`, matching Excel and
    /// LibreOffice: a hidden row prints at zero height with nothing in it.
    pub include_hidden_rows: bool,
    /// Print XLSX columns the workbook hides (`<col hidden="1">`). Defaults to
    /// `false`, matching Excel and LibreOffice: a hidden column prints at zero
    /// width with nothing in it.
    pub include_hidden_columns: bool,
    /// Filter PPTX slides by range (1-indexed). If `None`, all visible slides
    /// are included unless `include_hidden_slides` is enabled.
    pub slide_range: Option<SlideRange>,
    /// Include PPTX slides marked hidden with `show="0"` or `show="false"`.
    /// Defaults to `false`, matching PowerPoint PDF export. Slide ranges still
    /// use source slide ordinals whether hidden slides are included or omitted.
    pub include_hidden_slides: bool,
    /// PDF/A level to enforce. If `None`, produces a standard PDF 1.7.
    pub pdf_standard: Option<PdfStandard>,
    /// Replace the page dimensions before applying `landscape`. If `None`,
    /// keep the dimensions determined by the input format.
    pub paper_size: Option<PaperSize>,
    /// Paper for an XLSX worksheet with no print state of its own (neither
    /// `<pageSetup>` nor `<pageMargins>`). Excel prints such a sheet on its
    /// application paper, which follows the default printer and locale: A4 on
    /// the reference machine, Letter on a US setup. If `None`, A4. Sheets that
    /// declare print state keep their paper; `paper_size` overrides both.
    pub default_paper_size: Option<PaperSize>,
    /// Excel's "Scale content for A4 or 8.5 x 11" paper sizes"
    /// (`MapPaperSize`), on by default in US English Office: with
    /// `default_paper_size` Letter, an XLSX sheet that declares A4 and prints at
    /// its own scale keeps its A4 layout and prints shrunk onto Letter, as Excel
    /// does on a Letter printer; one fitted to pages, or declaring
    /// `usePrinterDefaults="0"`, is laid out on Letter at full size. Has no
    /// effect when `paper_size` or `landscape` is set. Defaults to `false`.
    pub map_paper_size: bool,
    /// Additional font directories to search for fonts.
    #[cfg_attr(feature = "typescript", ts(type = "Array<string>"))]
    pub font_paths: Vec<std::path::PathBuf>,
    /// Standalone font or font-collection bytes to make available during this
    /// conversion. In-memory fonts work on native and WASM targets and take
    /// priority over filesystem and bundled fallback fonts.
    #[cfg_attr(feature = "typescript", ts(type = "Array<Uint8Array>"))]
    pub font_bytes: Vec<Vec<u8>>,
    /// Family to append as the final candidate in every generated font chain.
    /// This lets a caller-provided face cover glyphs that none of the
    /// document's declared families or built-in substitutes can render.
    pub last_resort_font_family: Option<String>,
    /// Installed families to omit from per-character coverage fallbacks.
    /// Both names are trimmed and lowercased before comparison. This can
    /// keep decorative faces out of body text. A declared family and the
    /// configured last resort remain available.
    pub excluded_fallback_font_families: Vec<String>,
    /// Orient the selected paper. `Some(true)` requests landscape and
    /// `Some(false)` requests portrait. Square pages stay square. `None`
    /// keeps the width and height selected by `paper_size` or the input format.
    pub landscape: Option<bool>,
    /// Request structure tags (H1-H6, P, Table, Figure) for assistive
    /// technologies. Truncating a preview with `first_pages` disables optional
    /// tags. A standard requiring tags rejects truncation.
    pub tagged: bool,
    /// Enable PDF/UA (Universal Accessibility) compliance. Implies `tagged: true`.
    /// Combines tagged PDF with the PDF/UA-1 standard for full accessibility compliance.
    /// PDF/UA-1 requires a title: see `fallback_title`. It also requires a description
    /// of every picture: one that the document does not describe gets its name there, or
    /// "Picture", and a [`crate::error::ConvertWarning`] names it.
    pub pdf_ua: bool,
    /// Title to use when the document title is missing or blank.
    /// With [`Self::pdf_ua`], if both titles are missing or blank, the native
    /// `convert_with_options` function tries the file name without its extension.
    /// [`crate::convert_bytes`] has no file name and returns an error in that case.
    pub fallback_title: Option<String>,
    /// Write at most the first N pages. Pass `None` for every page. Zero is
    /// invalid. The limit applies across the whole document, including all
    /// chunks of a streamed workbook, after any blank sheet page removal.
    /// [`ConvertMetrics::page_count`](crate::error::ConvertMetrics) reports
    /// the number of pages available before this limit. A truncated PDF has
    /// no structure tags, even with `tagged`. Truncation is an error for
    /// `pdf_ua` and PDF/A levels that require tags (a-1a, a-2a, a-3a).
    pub first_pages: Option<u32>,
    /// Compile XLSX rows in page-aligned chunks to limit Typst layout memory.
    /// Requires the `pdf-ops` feature for merging the resulting PDFs.
    /// With `tagged`, `pdf_ua` or any `pdf_standard`, the converter warns
    /// and exports the workbook in one pass to preserve document structure
    /// and metadata. This can use more memory.
    pub streaming: bool,
    /// Target row count for each streaming compilation chunk. The converter
    /// extends a chunk to the end of its current PDF page. Defaults to 1000 if `None`.
    /// Ignored when the workbook is exported in one pass.
    pub streaming_chunk_size: Option<usize>,
    /// Most page-columns one XLSX sheet prints across. Excel prints every
    /// column of a sheet wider than the page on further pages; past this cap,
    /// office2pdf leaves the remaining columns on the last page-column,
    /// clipped at its edge (on a sheet holding only drawings, the drawings'
    /// parts past the cap are dropped), and reports a
    /// [`crate::error::ConvertWarning`] when that loses anything printable.
    /// `None` uses [`DEFAULT_MAX_PAGE_COLUMNS`]; `Some(0)` prints every column.
    /// The cap bounds the pages a sheet whose used range runs thousands of
    /// columns wide can produce.
    pub max_page_columns: Option<usize>,
    /// Leave out XLSX pages that carry no ink: no cell text, fill, border,
    /// gridline, spilled text, chart, image, text box or shape. A header or
    /// footer alone does not count. Excel prints such pages; every page that
    /// does print is unchanged, so a header or footer page number (`&P`,
    /// `&N`) still counts the blank pages. Off by default. At least one page
    /// is kept. Requesting tags (`tagged`, `pdf_ua`, or a PDF/A level that
    /// requires tags) disables blank-page removal with a warning because the
    /// table spans pages. This decision precedes the `first_pages` limit.
    pub skip_empty_pages: bool,
    /// Before an XLSX sheet is paginated, collapse each run of columns that
    /// is empty on every row of the sheet and at least one printable width
    /// wide, so content far to the right moves next to the rest. Narrower
    /// gaps, such as spacer columns, are kept. Empty means
    /// nothing could paint there: no value, fill, border, table-style or
    /// conditional paint, sparkline, merge, spilled text or drawing. A sheet
    /// that prints its row and column headings keeps every column. Excel
    /// prints these columns, so the layout differs from Excel's. Off by
    /// default.
    pub skip_empty_columns: bool,
}

/// The default of [`ConvertOptions::max_page_columns`]: page-columns one XLSX
/// sheet prints across before the remaining columns are clipped.
pub const DEFAULT_MAX_PAGE_COLUMNS: usize = 12;

impl ConvertOptions {
    /// Apply paper and orientation before resolving section-relative coordinates.
    /// Reapplying the same options when emitting the sheet leaves its size unchanged.
    pub(crate) fn resolve_page_size(&self, original: crate::ir::PageSize) -> crate::ir::PageSize {
        let (mut width, mut height) = self
            .paper_size
            .as_ref()
            .map(PaperSize::dimensions)
            .unwrap_or((original.width, original.height));
        if let Some(landscape) = self.landscape
            && ((landscape && width < height) || (!landscape && width > height))
        {
            std::mem::swap(&mut width, &mut height);
        }
        crate::ir::PageSize { width, height }
    }

    /// Requested or required tags keep the table intact across sheet
    /// pages during layout, even if a preview later drops optional tags.
    pub(crate) fn drops_blank_sheet_pages(&self) -> bool {
        self.skip_empty_pages && !self.writes_tags()
    }

    /// Whether layout is preparing for tags. A later page limit can
    /// suppress optional tags after the full count is known.
    pub(crate) fn writes_tags(&self) -> bool {
        self.tagged || self.requires_descriptions()
    }

    /// Whether the output must describe every picture and equation: PDF/UA and the
    /// accessible PDF/A levels do not allow one without.
    pub(crate) fn requires_descriptions(&self) -> bool {
        self.pdf_ua || self.pdf_standard.is_some_and(PdfStandard::requires_tagging)
    }

    /// The page-column cap to apply: `None` when every column prints.
    pub(crate) fn page_column_cap(&self) -> Option<usize> {
        match self.max_page_columns {
            None => Some(DEFAULT_MAX_PAGE_COLUMNS),
            Some(0) => None,
            Some(cap) => Some(cap),
        }
    }
}

#[cfg(test)]
#[path = "config_tests.rs"]
mod tests;

#[cfg(all(test, feature = "typescript"))]
#[path = "config_ts_tests.rs"]
mod ts_tests;
