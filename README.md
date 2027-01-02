# office2pdf

[![CI](https://github.com/developer0hye/office2pdf/actions/workflows/ci.yml/badge.svg)](https://github.com/developer0hye/office2pdf/actions/workflows/ci.yml)
[![crates.io](https://img.shields.io/crates/v/office2pdf.svg)](https://crates.io/crates/office2pdf)
[![docs.rs](https://docs.rs/office2pdf/badge.svg)](https://docs.rs/office2pdf)
[![License](https://img.shields.io/crates/l/office2pdf.svg)](LICENSE)

Pure-Rust library and CLI for converting DOCX, XLSX, and PPTX files to PDF.

No LibreOffice, no Chromium, no Docker — just a single binary powered by [Typst](https://github.com/typst/typst).

## Features

- **DOCX** — paragraphs, inline formatting (bold/italic/underline/color), tables (including floating tables), Word body-flow inline text boxes with paragraphs/tables/pictures, images, drawing shapes, ordered/nested lists, syntax-highlighted code, headers/footers, page setup; hidden text (`w:vanish`) is left out, as Word prints it
- **PPTX** — slides, text boxes, shapes, tables (with theme-based table styles), images, slide masters, speaker notes, gradient backgrounds, shadow/reflection effects, clickable hyperlinks (URLs and slide jumps on text runs and shapes, including those inherited from layouts and masters); objects hidden in the selection pane are not drawn; hidden slides are omitted by default and can be included explicitly
- **XLSX** — sheets (hidden ones skipped, as Excel does), chartsheets (one page-sized chart each), cell formatting including accounting currency alignment, merged cells, column widths, row heights, print scaling, Excel tables (built-in style banding, header/foot rules, bold header), conditional formatting (value, rank, average, duplicate, text, and formula rules, color scales, data bars, and icon sets)
- **PDF/A** — archival-compliant output via `--pdf-a` (PDF/A-2b) or `--pdf-a=<LEVEL>` for PDF/A-1, -2, -3 and -4 levels (`ConvertOptions::pdf_standard` in the library)
- **Embedded font extraction** — fonts embedded in PPTX/DOCX are automatically extracted, deobfuscated, and used during conversion
- **macOS Office font auto-discovery** — PowerPoint/Word/Excel bundled fonts are searched automatically; mutable per-user Office cloud caches require an explicit font path
- **WASM** — runs in browsers and Node.js via WebAssembly, with optional caller-provided or feature-gated Simplified Chinese fonts
- **Zero external dependencies** — runs as a standalone executable

DOCX packages with conflicting ASCII ZIP part names are rejected.

## Installation

### Library

```toml
[dependencies]
office2pdf = "0.12.1"
```

### Native builds without Typst's bundled fonts

The default `embedded-fonts` Cargo feature includes Typst's bundled font set.
To omit that set (including `NewCM10-Regular.otf`) from a native build, disable
default features (available since 0.8.0):

```toml
[dependencies]
office2pdf = { version = "0.12.1", default-features = false }
```

For the CLI:

```sh
cargo install office2pdf-cli --locked --no-default-features
```

Native font discovery, document-embedded fonts, caller-provided fonts, and
Office-specific bundled Noto/Selawik fallbacks remain available. When Libertinus
Serif is missing, Latin text and printable ASCII without a named font use an
available text face, preferring a serif. This keeps ordinary numbers out of
emoji fonts when a suitable text face is available.

Documents using Typst's fonts may render differently. Supply suitable fonts with
`ConvertOptions::font_paths` or `font_bytes` (`--font-path` in the CLI). Equations need
a suitable math font installed when Typst's math fonts are omitted.

Cargo features are additive: another dependency enabling
`office2pdf/embedded-fonts` or `typst-kit/embedded-fonts` can include the assets
again. WASM builds always retain Typst's bundled fonts because they cannot
search system font directories.

### CLI

```sh
cargo install office2pdf-cli
```

#### Prebuilt binaries

Every [GitHub release](https://github.com/developer0hye/office2pdf/releases) ships standalone CLI binaries — no Rust toolchain needed:

| Platform | Asset |
|----------|-------|
| Linux x86_64 (glibc 2.28 or newer) | `office2pdf-<version>-x86_64-unknown-linux-gnu.tar.gz` |
| Linux x86_64 (static musl) | `office2pdf-<version>-x86_64-unknown-linux-musl.tar.gz` |
| Linux ARM64 (glibc 2.28 or newer) | `office2pdf-<version>-aarch64-unknown-linux-gnu.tar.gz` |
| macOS Apple Silicon | `office2pdf-<version>-aarch64-apple-darwin.tar.gz` |
| macOS Intel | `office2pdf-<version>-x86_64-apple-darwin.tar.gz` |
| Windows x86_64 | `office2pdf-<version>-x86_64-pc-windows-msvc.zip` |

The glibc 2.28 floor (RHEL 8, Debian 10) applies to releases after v0.12.1. The v0.12.1 glibc binaries need 2.43 on x86_64 and 2.35 on ARM64; on an older x86_64 system, use the static musl build.

On Linux and macOS, download, extract, and place the binary on your `PATH`:

```sh
VERSION=v0.12.1
TARGET=x86_64-unknown-linux-gnu  # pick your platform's target from the table above
curl -L "https://github.com/developer0hye/office2pdf/releases/download/${VERSION}/office2pdf-${VERSION}-${TARGET}.tar.gz" | tar xz
sudo install "office2pdf-${VERSION}-${TARGET}/office2pdf" /usr/local/bin/
```

On Windows, unzip the archive and add `office2pdf.exe` to your `PATH`.

The macOS binaries are not notarized. Binaries downloaded with a browser are quarantined by Gatekeeper; clear the flag with `xattr -d com.apple.quarantine office2pdf` (downloads via `curl` are unaffected).

## Quick Start

### As a library

```rust
// Simple one-liner
let result = office2pdf::convert("report.docx").unwrap();
std::fs::write("report.pdf", &result.pdf).unwrap();

// With options
use office2pdf::config::{ConvertOptions, PaperSize};

let options = ConvertOptions {
    paper_size: Some(PaperSize::A4),
    include_hidden_slides: true,
    ..Default::default()
};
let result = office2pdf::convert_with_options("slides.pptx", &options).unwrap();
std::fs::write("slides.pdf", &result.pdf).unwrap();

// In-memory conversion
use office2pdf::config::Format;

let docx_bytes = std::fs::read("report.docx").unwrap();
let result = office2pdf::convert_bytes(
    &docx_bytes,
    Format::Docx,
    &ConvertOptions::default(),
).unwrap();
std::fs::write("report.pdf", &result.pdf).unwrap();
```

For a preview, set `ConvertOptions::first_pages` to `Some(n)` with `n > 0`.
The converter still lays out the document and reports the full page count in
`result.metrics`. It writes up to `n` pages across the whole document, including
streamed workbooks. Truncating the output disables optional tags and returns an
error for PDF/UA or PDF/A levels that require tags.

For large XLSX files, enable the `pdf-ops` feature and set
`ConvertOptions::streaming` to compile rows in page-aligned chunks. If you
also request tags, PDF/A or PDF/UA, the converter warns and exports the
whole workbook at once to preserve its structure and metadata. This can
use more memory.

XLSX headers and footers share one page sequence across printed sheets and
streaming chunks. The first printed sheet's enabled **First page number**
sets the starting label for `&P` (default 1). `&N` counts the pages in the
full layout. The parser exposes the start as
`ir::StyleSheet::sheet_first_page_number` (`None` for automatic numbering).

When constructing `ir::GradientStop`, set `opacity` to `None` for an opaque
stop or `Some(value)` from 0.0 (clear) to 1.0 (opaque). The renderer applies
any whole-fill opacity to all stops.

Use `ir::PatternFill::new(preset, foreground, background)` for an opaque
pattern. Struct literals also need `foreground_opacity` and `background_opacity`.
Both accept `None` for opaque or `Some(value)` from 0.0 to 1.0.

### CLI

```sh
# Single file
office2pdf report.docx

# Explicit output path
office2pdf report.docx -o output.pdf

# Batch conversion
office2pdf *.docx --outdir pdfs/

# With options
office2pdf report.docx --paper letter --landscape
office2pdf slides.pptx --paper a4 --landscape
office2pdf slides.pptx --include-hidden-slides
office2pdf spreadsheet.xlsx --sheets "Sheet1,Summary"
office2pdf spreadsheet.xlsx --xlsx-ui-script latin
office2pdf spreadsheet.xlsx --default-paper letter
office2pdf spreadsheet.xlsx --default-paper letter --map-paper
office2pdf wide-sheet.xlsx --max-page-columns 0
office2pdf wide-sheet.xlsx --max-page-columns 0 --skip-empty-pages --skip-empty-columns
office2pdf filtered.xlsx --include-hidden-rows --include-hidden-columns
office2pdf document.docx --pdf-a
office2pdf document.docx --pdf-a=a-3b
office2pdf report.docx --font-path /usr/share/fonts/custom
```

Font names such as `Arial Narrow` select the family's width member when available.
Aptos and its width members require an explicit font input.
When a font such as `Arial Bold` is missing, the converter can use the base
family's preferred substitute if it has the requested weight. For example,
with Arial absent and Liberation Sans Bold installed, `Arial Bold` can use
the same face as `Arial` with bold formatting.

Native font substitution, text measurement and PDF compilation share the
default system font catalog. Additional directory lists use separate
catalogs, preserving their font priority.

On macOS, `office2pdf` automatically searches fonts bundled in Microsoft Office
applications before falling back to regular system fonts. Where a face under
`/System/Library/Fonts` shares the PostScript name of the bundled face, line
boxes are measured from the system copy, as Word does. It does not
automatically read the mutable per-user `CloudFonts` or `PreviewFont` caches,
whose contents depend on previously opened documents. Pass such a cache (or any
other custom font directory) explicitly with `--font-path` or
`ConvertOptions::font_paths` when that host-specific behavior is intentional.

XLSX theme fonts (`<scheme val="minor"/>`, as Excel writes the default font)
resolve through the theme face for the script of Excel's user interface. The
default reproduces an Excel with a Korean UI, used for the converter's historical
reference exports; pass `--xlsx-ui-script latin`
(`ConvertOptions::xlsx_ui_script = XlsxUiScript::Latin`) to reproduce an
English, Danish, German or other Latin-script Excel.

For XLSX cell text, a direct font takes precedence, including one selected by
an explicit `s="0"`. Otherwise the converter checks the formatted row
(`customFormat` enabled), then the column, then the first cell format.
This preserves the inherited face, size, emphasis, underline, strike and
colour. Cells without an index also use that order for vertical alignment.
If the resolved format has no vertical setting, the sheet uses bottom alignment.
The first workbook font still sets the print grid.

In wrapped, centred XLSX cells that mix text directions, the converter
preserves the relative horizontal positions of text runs on each line.
This keeps numbers beside Arabic and Hebrew words, including when the
number has a different style.

An XLSX sheet with no print settings of its own (neither `<pageSetup>` nor
`<pageMargins>`) prints on Excel's application paper, which follows the default
printer and locale. The default reproduces A4; pass `--default-paper letter`
(`ConvertOptions::default_paper_size`, server `?default_paper=letter`) to
reproduce a US setup. Sheets that set their paper keep it; `--paper` overrides
every sheet.

US English Office also turns on "Scale content for A4 or 8.5 x 11" paper
sizes" by default, so a sheet that declares A4 keeps its A4 page breaks and
prints shrunk onto Letter, to 92% at Excel's default margins and less as
they grow, keeping its margins and header and footer where they are. Add
`--map-paper` (`ConvertOptions::map_paper_size`, server `?map_paper=true`) with
`--default-paper letter` to reproduce that. A sheet that fits itself to a
number of pages, or declares `usePrinterDefaults="0"`, is laid out on Letter
at full size instead, as Excel does. `--paper` and `--landscape` turn the
mapping off.

### WASM (Browser / Node.js)

Build with `wasm-pack`:

```sh
wasm-pack build crates/office2pdf --target web --features wasm --locked
```

The default build does not add a CJK font. For zero-configuration Simplified
Chinese fallback, opt in to the 3.3 MiB GB2312 subset (this feature implies
`wasm`):

```sh
wasm-pack build crates/office2pdf --target web --features wasm-cjk-font --locked
```

Use from JavaScript:

```js
import init, {
  Office2PdfConverter,
  convertDocxToPdf,
  convertToPdf,
} from './pkg/office2pdf.js';

await init();

const docxBytes = new Uint8Array(await file.arrayBuffer());
const pdfBytes = convertDocxToPdf(docxBytes);

// Or use the generic API with a format string
const pdfBytes2 = convertToPdf(xlsxBytes, "xlsx");

// Register a font for this converter and make it the final fallback for every
// emitted font chain. The result-bearing API preserves structured warnings.
const fontBytes = new Uint8Array(await fontFile.arrayBuffer());
const converter = new Office2PdfConverter();
converter.registerFont(fontBytes);
converter.setLastResortFontFamily("Noto Sans SC");

const result = converter.convertDocxToPdf(docxBytes);
for (let index = 0; index < result.warningCount; index += 1) {
  const warning = result.warningAt(index);
  console.warn(warning.kind, warning.from, warning.to, warning.message);
}
const pdfBytes3 = result.pdf;
```

The compatibility functions return PDF bytes directly:
`convertToPdf(data, format)`, `convertDocxToPdf(data)`,
`convertPptxToPdf(data)`, and `convertXlsxToPdf(data)`. Their
`*WithResult` counterparts return `ConversionResult`, which exposes `pdf`,
`warningCount`, and `warningAt(index)`. `Office2PdfConverter` provides the same
result-bearing methods together with `registerFont`, `clearFonts`,
`setLastResortFontFamily`, and `clearLastResortFontFamily`.

Browser and Node.js builds use the bundled Typst fallback fonts and also honor
font faces embedded inside DOCX and PPTX files. Filesystem font paths remain
unavailable in WASM, but callers can supply standalone TTF, OTF, or TTC bytes
through `Office2PdfConverter`. When no registered or embedded face covers a
CJK run, the result-bearing API emits a `fallback-used` warning whose `to`
value is `.notdef` in the default build.

With `wasm-cjk-font`, `Noto Sans CJK SC` is automatically appended when the
caller has not configured another last-resort family. The subset covers the
complete GB2312 repertoire (7,445 characters, including 6,763 Han characters)
plus printable ASCII. It is not full Traditional Chinese, Japanese, or Korean
coverage. The warning `to` value identifies `Noto Sans CJK SC` when the bundle
is used. An explicit `setLastResortFontFamily` call takes precedence.

Native Rust callers can use the same per-conversion path through
`ConvertOptions::font_bytes` and `ConvertOptions::last_resort_font_family`.
Set `ConvertOptions::excluded_fallback_font_families` to keep decorative
fonts out of automatic per-character fallbacks. The converter trims and
lowercases names for comparison. Families named in the document and the
configured last resort remain available.

## CLI Options

| Flag | Description |
|------|-------------|
| `-o, --output <PATH>` | Output file path (single input only) |
| `--outdir <DIR>` | Output directory for batch conversion |
| `--paper <SIZE>` | Paper size: `a4`, `letter`, `legal` |
| `--default-paper <SIZE>` | XLSX paper for a sheet with no print settings, as Excel's own default paper: `a4` (default), `letter`, `legal` |
| `--map-paper` | With `--default-paper letter`, print XLSX sheets that declare A4 on Letter, shrunk unless fitted to pages or declaring `usePrinterDefaults="0"`, as Excel's "Scale content for A4 or 8.5 x 11" paper sizes" does; `--paper` and `--landscape` turn it off |
| `--landscape` | Force landscape orientation |
| `--pdf-a[=<LEVEL>]` | Produce PDF/A compliant output: PDF/A-2b, or `a-1b`, `a-1a`, `a-2b`, `a-2u`, `a-2a`, `a-3b`, `a-3u`, `a-3a`, `a-4`, `a-4f`, `a-4e`; the accessible levels (`a-1a`, `a-2a`, `a-3a`) also tag the PDF and describe its pictures as `--pdf-ua` does, and the PDF/A-4 levels cannot be combined with `--pdf-ua` |
| `--pdf-ua` | Produce tagged PDF/UA-1 output for accessibility. PDF/UA requires a title: a document that states none gets its file name without the extension (in the library, `ConvertOptions::fallback_title`). It also requires a description of every picture and equation: a picture without one gets its name in the document, or "Picture", and a warning; an equation gets its text |
| `--sheets <NAMES>` | XLSX sheet filter (comma-separated); the only way to print a hidden sheet |
| `--streaming` | Compile XLSX rows in chunks. With `--tagged`, `--pdf-a` or `--pdf-ua`, warn and export the workbook in one pass, which can use more memory |
| `--streaming-chunk-size <ROWS>` | Target rows per chunk (default 1000). Chunks extend to the end of the current page. Ignored for single-pass exports |
| `--xlsx-ui-script <SCRIPT>` | UI script of the Excel to reproduce: `hangul` (default) or `latin`; picks the theme face for theme (scheme) fonts |
| `--max-page-columns <N>` | Most pages one XLSX sheet prints across (default 12); columns past them are clipped, with a warning. `0` prints every column, so a cell far to the right can add thousands of pages |
| `--skip-empty-pages` | Leave out XLSX pages with nothing printed on them (a header or footer alone does not count); Excel prints them. Header/footer page numbers still count them; ignored with `--tagged`/`--pdf-ua` and the accessible `--pdf-a` levels (`a-1a`, `a-2a`, `a-3a`) |
| `--skip-empty-columns` | Collapse runs of XLSX columns that are empty on every row and at least a page wide, so far-off content moves next to the rest; narrower gaps, such as spacer columns, are kept (a sheet printing its row and column headings keeps every column); Excel prints them |
| `--include-hidden-rows` | Print XLSX rows the workbook hides, AutoFilter-hidden rows among them (default: left out, as Excel and LibreOffice print) |
| `--include-hidden-columns` | Print XLSX columns the workbook hides (default: left out) |
| `--slides <RANGE>` | PPTX slide range by source ordinal (e.g. `1-5` or `3`); hidden slides are omitted unless opted in |
| `--include-hidden-slides` | Include PPTX slides marked `show="0"` or `show="false"` (default: omitted) |
| `--font-path <DIR>` | Additional font directory override (repeatable) |

With `--pdf-ua`, text that is both underlined and struck through keeps both
visible lines. The PDF structure records the strike because it can indicate a
deletion. PDF/A-1 uses PDF 1.4, so combining it with `--pdf-ua` keeps the
tagged text and both lines but omits the decoration attribute.

## Supported Formats

| Format | Status | Key Features |
|--------|--------|-------------|
| DOCX | Supported | Text, tables (including floating tables), Word body-flow inline text boxes with paragraphs/tables/pictures, images, drawing shapes, lists, code highlighting, headers/footers, page setup |
| PPTX | Supported | Slides, text boxes, shapes, tables, images, masters, gradients, effects, hyperlinks |
| XLSX | Supported | Sheets, formatting, merged cells, column/row sizing, conditional formatting |

A DOCX picture in line with text that states a size stands on its paragraph's
line, in run order, with its bottom edge on the baseline, also where the
paragraph holds nothing else; in the IR it rides `Run::inline_box`. So does the
picture of an embedded object without a position, except in header and footer
paragraphs outside a table.
An inline picture is scaled evenly into its extent, which is its room on the line,
and is turned and mirrored in it. An inline Word drawing group occupies one
position on the line in body, header and footer paragraphs. The group's shapes,
labels and pictures keep their relative positions. Anchored groups in headers
and footers use a single frame. Grouped text boxes retain paragraphs and tables
inside block-level content controls, including nested controls. Rotation and
flipping of the whole group are unsupported.

In a DOCX text box with `a:noAutofit`, the bottom inset can cut through
the last visible line. A partly visible run remains searchable. Runs
entirely below the cut are omitted. This applies to inline and anchored
boxes in the body, grouped labels and anchored boxes in headers and
footers. Linked boxes still keep the story in the first box (#2970).
Growing a shape to fit its text remains open (#2965).

For DOCX, `--paper` and `--landscape` apply before each section lays out
text boxes, paragraph frames and floating tables. Each section keeps its
margins and gutter. The current sheet limits the body width of a
continuous section.
Named paper sizes are portrait unless you also pass `--landscape`.
The library options are `ConvertOptions::paper_size` and `ConvertOptions::landscape`.

Top-level anchored DOCX text boxes in the body, headers and footers can
use a percentage of the page, the area between its margins or a named
left, right, top or bottom margin. Each section uses its own page setup.
A positive percentage in `wp14:sizeRelH` sets the width before text wraps.
`wp14:sizeRelV` sets the height only for unlinked `a:noAutofit` boxes.
Linked boxes keep their stored height (#2970). A missing or zero percentage
leaves that dimension unchanged. Inside and outside margin sizes still
use the stored dimension (#3218).

DOCX picture crops apply per picture, including body, header and footer images.
Crops extending beyond the original image are not yet rendered.
Published library builds can omit the rotation of anchored DOCX pictures.

When a DOCX body paragraph contains only pictures anchored in front of or
behind the text without wrapping, it keeps one line. Its paragraph mark
supplies the font size for that line. Paragraph spacing still applies.

DOCX cells inherit line spacing and space after paragraphs from table styles,
including conditional rows and columns. Paragraph styles and direct formatting
take precedence for each setting.

In top-level tables flowing in a single-column DOCX body, a minimum row
height reserves space where the row starts. Longer content can continue
across pages unless the row sets `w:cantSplit`. A minimum taller than the
space left on a fresh page after repeating headings and horizontal rules
can also span pages. Rows in nested tables and tables placed in a frame
stay whole.

Vertical borders on automatic-height DOCX table cells follow the laid-out cell
bounds, including split rows and continuation fragments of merged cells.
Diagonal rules of DOCX table cells run between the rules around the cell, over its
text, and start again in each part of a row that continues on the next page; a
vertically merged cell has them on its first page only. Custom
`TableCell` values use `diagonals: None` for a cell without them; PPTX and XLSX
diagonals are not drawn.

DOCX pictures can keep their JPEG compression in the PDF. For supported
8-bit grayscale and three-component JPEGs, the parser retains the first
image without Exif, comments or embedded thumbnails. It leaves the rotation
to the Word drawing. CMYK pictures still go through PNG conversion.

Damaged DOCX PNG pictures recover available pixels with warnings and keep their
drawing extent; undecodable headers use a black placeholder. Partial previews
may differ from Word's damaged-image rendering.

EMF and WMF pictures become vector drawings with searchable text in all three
formats. A WMF also shows its device-independent bitmaps; the bitmaps of an EMF
are not drawn yet.

DOCX line-based section page borders support page/text offsets, per-edge paint,
first-page selection, and front/back placement. Custom `FlowPage` values use
`page_borders: None` to omit decorations. Decorative art borders are not supported.

DOCX legal numbering renders a list level's placeholders as decimal, preserving
the parent's own format. On/off flags and complete level overrides are honored.
Numbering-level run properties format marker fonts, sizes, weight and color
without changing body text. Inline prefixes retain ancestor counters, decimal
and zero-padded decimal, alphabetic and Roman formats, and literal label text.
Inline markers retain their size without stretching body line spacing.
Table cells and text boxes draw list labels in the first line of the paragraph.
Numbers run in document order through tables and sections; text boxes share a
sequence of their own. List paragraphs directly in a header or footer have no
labels yet (#2893), nor do items that hold only an anchored shape or a break.
Custom `TextStyle` values use `line_box: None` for automatic run edges,
`shading: None` for text without a box behind it and `raise_pt: None` for text
that is neither raised nor lowered.
Custom `ParagraphStyle` values use `frame_hanging: 0.0`; a negative
`indent_first_line` moves shading and borders out by itself. With
`snap_to_grid: None` the line grid of the section applies, in table cells only
where the `FlowPage` has `line_grid_snaps_cell_lines: true`.

DOCX child numbering supports never-restart and earlier-level restart rules;
omitted rules restart after any higher-level item. Word ignores restart rules
inside complete level overrides. Skipped child levels retain their actual style
and indentation. Skipped resettable ancestors advance later visible counters;
child levels with restart values of 0 or above 7 count physical items only.
Child restart values 1–7
suppress markers and numbering indents when they name the same/later level;
root flags are ignored. Wide numbered markers with tab suffixes advance the
first body line to default or custom left tab stops. Space/nothing suffixes
place list text after the marker, including inline numbers; continuations keep
their indent. Tabs in a list item's first paragraph, when it has a hanging
indent, advance from where its text starts to the paragraph's next stop,
counted from the margin.

DOCX body and table cell tabs in left-to-right paragraphs that are neither
centred nor right-aligned also count stops and the default grid from the
margin, or from the cell's text edge, past the paragraph's left and first-line
indents. A tab advances from where its line really ends, wrapped text included.
A stop between the right indent and the margin holds. From compatibility mode
15, a centred, right or decimal stop past the margin acts at the line's end,
and a tab whose next word does not fit starts the next line with that word.
Below mode 15, text at a stop on or past the line's end runs on without a
limit. A last line that holds only tabs is as tall as the paragraph mark.
A decimal stop holds the first decimal sign of the text, or the end of a number
before it. The sign is a point, or a comma that separates no group of three
digits; the setting of the computer is not known. In a table cell, a paragraph
whose only stop is a decimal one needs no tab character, though lines reached by
wrapping do not move to the stop yet.
Headers, footers and justified lines do not follow all of these rules yet
(#2330, #2408, #2467, #2457).

Justified DOCX lines below compatibility mode 15, or without a mode, hold the
words that fit at their natural width. From mode 15, a line of a body or table
cell paragraph also keeps one more word when its spaces can be squeezed for it,
by at most a quarter of their width. Justified list items hold only the words
that fit (#2957). Documents that are hyphenated automatically, paragraphs beside
a float and paragraphs whose character widths are not known in advance, such as
those with footnotes, tabs, kerning, letter spacing or East Asian text, do not
follow the mode 15 rule yet: the typesetter chooses their breaks.

DOCX keeps leading spaces, spaces between runs and spaces beside tabs. A
line of spaces still takes a line. Ordinary spaces after the last word
before a hard line break or paragraph end usually take no width when
wrapping or aligning text. Nonbreaking spaces keep their width. The source
runs retain their text. In `ir::StyleSheet`, `word_trailing_spaces` carries
the DOCX compatibility settings. `wrapTrailSpaces` exempts all trailing spaces
from trimming and `ulTrailSpace` exempts underlined spaces. Typst can still
drop a single literal space at the end of a line. Other formats use `None`.

A negative left or right indent widens a body paragraph's lines into the
margin, as Word does; table cells still clamp it to zero until they clip their
content at the cell edge (#2261). A body list item's marker likewise starts at
its signed left indent minus its hanging span, and its lines at the signed left
indent, even left of the margin. While a paragraph style's `w:ind` still
stands in for a direct `w:numPr` level's (#2383), such an item keeps its marker
at the margin.

DOCX body paragraphs honor `keepNext`, `keepLines` and `widowControl`, including
style inheritance and explicit overrides. Widow control defaults to on. A
paragraph kept together can still split if it exceeds a full page. For
ordinary text, only the end of a splittable paragraph needs to stay with its
neighbour. More complex layouts, including headings, bordered paragraphs,
tabs and text beside floats, may move the entire paragraph instead. Custom
IR uses `ParagraphStyle::pagination` for these resolved settings.

DOCX section body text supports top, centered and bottom page alignment,
including paragraph after-spacing and page breaks. Continuous sections use their
common alignment; mixed alignments fall back to top on their shared explicit
page. Automatic pagination within mixed continuous sections is approximate and
warns. Vertical justification (`both`) warns and retains top-aligned content.
Custom `FlowPage` values use `vertical_alignment: None` for top alignment.

DOCX continuous sections can change the body width and side margins mid-page.
The converter uses the narrower of the current sheet and the section's
requested width, then subtracts the section's margins. An explicit page
break applies the section's full page setup. Explicit column widths
(`w:col`) can still push text off the shared sheet (#3230).
Text and splittable rows in a single-column body continue across automatic
page breaks, which can retain the preceding section's vertical margins,
header and footer (#2373).

DOCX section line numbering supports intervals, starts, page/section restarts,
continuous numbering and margin clearance. The start is a zero-based offset
(default 0 displays 1). A missing or zero interval disables numbering.
Numbers use the document default font;
custom line-number styles and paragraph suppression are not supported. Multi-column
number placement follows Typst's outside-margin behavior. Custom `FlowPage` values
use `line_numbering: None` to disable numbering.

DOCX section columns of different widths (`w:equalWidth="0"`) hold text that flows from
column to column and page to page, as in Word. A list item, a table row or a paragraph
with tabs moves to the next column as a whole, and footnotes stand below the columns at
full width (#1874). Custom `ColumnLayout` values use `column_gaps: None` for gaps of one
width.

Custom `Run` values give a note as `footnote: Some(Box::new(Footnote { content,
..Default::default() }))`, which numbers it in order.

DOCX and PPTX default language tags set the PDF language and text-layout language.
Per-run languages and DOCX East Asian/complex-script language tags are not yet used.

Characters that DOCX states in a symbol font (`w:sym`) are drawn in that font and,
as in a PDF from Word, have the number of their glyph as text, except where the
installed font has only the common character (the Symbol font of macOS), which is
then drawn and written. Without the font, those of Symbol, Wingdings, Wingdings 2,
Webdings, Zapf Dingbats and Monotype Sorts become the common character that looks
like them, or a box if there is none; those of Wingdings 3, Marlett, MT Extra and
Bookshelf Symbol 7 become a box. In DOCX, a non-breaking hyphen
(`w:noBreakHyphen`, U+2011 or U+00AD) is the ordinary hyphen of its font. A line
may end at a `w:softHyphen`, which prints a hyphen only there. After a line that ends
with a hyphen of the text, the next one starts without another in every language, as in
Word, PowerPoint and Excel (#2409).

Check boxes and drop-down lists of legacy DOCX form fields show their state: a
`FORMCHECKBOX` is a drawn square, crossed when it is checked, and a `FORMDROPDOWN`
the text of the chosen entry. As in a PDF from Word, a check box adds nothing to the
text of the page.

Automatic hyphenation is off unless enabled in the DOCX document settings.
Paragraph-level suppression and advanced hyphenation controls are not yet supported.

XLSX workbooks with cells beyond Excel's 16,384-column or 1,048,576-row grid
are rejected before layout expansion.

A workbook whose shared string table holds an item longer than Excel's
32,767-character cell limit is rejected as well, before the reader copies that
item into every cell referencing it.

## Workspace Crates

| Crate | Published | Purpose |
|-------|-----------|---------|
| `office2pdf` | [crates.io](https://crates.io/crates/office2pdf) | Conversion library (this README) |
| `office2pdf-cli` | [crates.io](https://crates.io/crates/office2pdf-cli) | Command-line interface |
| `ooxml-package` | not yet | Lossless OPC (OOXML container) model: byte-for-byte round trip, dirty-part tracking, surgical save |
| `pptx-model` | not yet | Lossless, editable PPTX model over `ooxml-package`: slide enumeration, surgical text-run edits |

From the repository root, `cargo doc --locked --workspace --no-deps` builds
the library indexes. The default output for the conversion API is
`target/doc/office2pdf/index.html`. The CLI has the same target name.
To inspect its implementation separately, run
`cargo doc --locked -p office2pdf-cli --bin office2pdf --no-deps --target-dir target/cli-docs`.

`ooxml-package` and `pptx-model` are the foundation for round-trip OOXML
editing: a load/save cycle preserves every package part — including parts and
XML they do not model — and saving rewrites only edited entries. The
`office2pdf` rendering pipeline stays a derived projection for PDF
preview/export; it is not the editable source of truth.

`ooxml-package` is unpublished. Its public `PackageError::Container` variant
exposes `zip::ZipError` from ZIP 9, so maintainers must choose the crate's
semver/API compatibility strategy before publication. ZIP 9 cannot preserve an
invalid DOS timestamp while raw-copying an entry; `ooxml-package` rejects
entries when ZIP 9 reports an invalid DOS timestamp during load, before a
rewrite can normalize it. Round-trip tests cover valid, matching timestamps
in the local and central ZIP headers of untouched entries.

DOCX internal HTML/MHTML `altChunk` imports retain text, inline formatting,
headings, basic tables, and simple lists. Tag/class/id and inline CSS support
font, color, alignment, spacing, indentation, and cell widths. Images and row
spans in imports emit warnings while retaining surrounding text; RTF and
external imports are skipped with warnings. This is not a browser CSS engine.

## DOCX compatibility triage

The [docxide-pdf reference](references/docxide-pdf.md) documents a pinned external
Word-reference corpus and its current baseline. With that checkout and a current
CLI build, run `scripts/audit_docxide_corpus.py --help` for repeatable conversion,
page-count, and searchable-text triage. Geometry, pixels, fonts, and direct visual
inspection remain required before calling a document correct.

For a LibreOffice Writer reference, run
`python3 scripts/check_gt_integrity.py GT.pdf --source INPUT.docx`.
With `pdfinfo` available, the check can flag [implicit cell margins in unstyled
tables](references/writer-cell-margins.md) and [reduced spacing on blank
lines](references/writer-blank-line-spacing.md). The optional JSON fields
`writer_implicit_cell_margins` and `writer_reduced_line_spacing` give one-based
table and paragraph numbers respectively. Each counts only direct children
of the document body of that type. Both advisories leave the exit status unchanged.

The render differ labels the raw 5% pixel-difference mask so thin horizontal
and vertical rules survive the cluster census. Its 20pt² reporting floor does
not establish materiality: inspect smaller marks and disconnected hairline
fragments even when no cluster is listed.

Picture outlines in PPTX and cached DOCX drawings retain ellipse, rounded-rectangle
and custom-path geometry, line opacity, and picture flips/rotation.
PPTX and DOCX shapes and PPTX backgrounds preserve `<a:alpha>` on individual
linear gradient stops. Opacity changes evenly between stops. PPTX shapes also
honour opacity on solid fills, outlines and `<p:style>` references.

DOCX and PPTX shapes with `<a:pattFill>` use a repeating vector motif over
the background colour. Each paint has its own opacity. Pattern spacing and
line weights are approximate. Standalone text boxes in the DOCX body use
only the background colour. For archival output with transparency, use
PDF/A-2b or a later compatible profile. PDF/A-1a and PDF/A-1b exports fail
when a gradient or pattern requires transparency.

Outer shadows use the opacity of a solid fill and its outline independently.
An unfilled shape casts a ring under its outline. Shadows still ignore changes
in opacity between gradient stops. A picture cut to a shape casts the shadow
of that shape.

An embedded (OLE) object on a slide prints its preview picture, filling the
object's frame and turned and mirrored with it; a hidden object prints nothing.
A preview kept only in the slide's VML drawing is not drawn. A warning reports it,
except when the object is offered only as a VML choice in `mc:AlternateContent`,
with no fallback.
PPTX click actions become PDF links: an external URL becomes a URI link, and a
slide jump or a next/previous/first/last-slide jump becomes a link to the page
that slide prints on. A jump to a slide that is not printed is dropped. A
shape's link covers its bounding box. Actions on shapes nested inside a group
are not yet linked, and neither are links on charts or SmartArt; the group's
own action and the text runs inside it are.

DOCX body SmartArt imports saved drawing caches as vector shapes and searchable
text, inline or anchored in Word flow. The IR represents them as `DrawingGroup`
blocks; inline frames reserve their effect extents. Picture fills apply source
crops and signed stretch rectangles before shape clipping. Unavailable linked caches
and presets that the standard does not name produce warnings.
Header and footer diagrams are not yet imported.

Anchored text boxes, shapes, groups, pictures and charts of a DOCX body stand in the frames
that their `wp:positionH` and `wp:positionV` name. Not covered yet: text boxes, pictures and
diagrams that text wraps beside, and diagrams with text above and below them, which float at
the top of the page; the offset from its paragraph of a picture with text above and below it;
aligned drawings in table cells, which do not align to the cell; and the offset of an anchored
chart positioned in percent.

A chart in line with the text of a DOCX body rides a run: `Run::inline_box` holds a box of its
`wp:extent` plus its `wp:effectExtent`, with a `DrawingGroup` of the chart in it, in table cells
and content controls too. Wrapped charts, charts in groups, and anchored ones in table cells and
text boxes follow the block that holds them as a `Chart` block, at a size the renderer gives it.

Custom `FloatingShape` values use `FrameAnchor::Text` for both anchors and `None` for both
alignments, custom `FloatingImage` values `horizontal_anchor: FrameAnchor::Text` with both
alignments `None`, and custom `DrawingGroupAnchor` values `None` for both alignments.
For existing `FloatingTextBox` and `InlineTextBox` literals, add `clip_text: false`
to keep overflow visible. Use `text_clip_height: None` on `HeaderFooterFrame`
for the same behavior. With `Some(height)` a paragraph frame uses the supplied
height in points after vertical insets. For `HeaderFooterShapeContent::TextBox`,
`Some` enables clipping and the shape's height and padding determine the cut.
Custom `ImageData`, `Chart`, `Shape`, `SmartArt` and `DrawingGroup` values use
`description: Default::default()`, and custom `MathEquation` values use `text: String::new()`,
which a tagged PDF reads as "Equation".
Custom `DataBarInfo` values take their other fields from `..DataBarInfo::new(color, fill_pct)`,
and custom `SparklineInfo` values from `..SparklineInfo::line(values, color)`.

## Unattended issue runner

With Git, Python 3, authenticated `gh` with repository write access, and the selected
agent CLI logged in, run a single attempt from a trusted repository:

```sh
scripts/issue_loop.sh --agent codex --expect-user developer0hye --max-issues 1
scripts/issue_loop_watch.py --agent codex --dump 20
```

Claude remains the default. Both agents start fresh per issue and use the same
queue, prior-attempt history, main-check preflight, and optional `--reflect-every N`
prompt-improvement proposer; reflection opens a PR for review and must not merge it.
The Codex adapter uses CLI authentication, structured reports and JSONL events,
with `--max-runtime 7200` seconds by default instead of Claude's `--max-turns`.
`--model NAME` selects either CLI's model. The default Codex sandbox is
`danger-full-access` with approvals disabled; `--codex-sandbox` can restrict it.

Each attempt keeps its prompt, report and outcome, plus the transcript and exact
session ID when emitted by the CLI,
under `target/issue-loop-logs/runs/issue-N/`; Codex also writes live `events.jsonl`
and `events.stderr.log`. Inspect past runs with `scripts/issue_loop_history.py list`.
API failures abort rather than indicate an empty queue; Codex setup failures stop
without blocking an issue, and timeouts stop its process group. A final report is
not completion proof: the runner checks GitHub issue/PR state for progress, while
the agent must complete and verify CI, merge and cleanup under `AGENTS.md`.
Progress counts use every page of the repository's merged and open PR listings,
matching issue references in PR bodies without relying on the search index.
Inspect an issue's merged count and newest open citing PR with
`scripts/issue_loop.sh --print-progress N`; an API failure returns an error
without reporting a partial count.
See `scripts/issue_loop.sh --help` for limits, paths and stop behavior.

## Contributing files

Before attaching files to help improve office2pdf, complete a security review
and obtain your organization's internal approval for public sharing where
applicable. Submitters are responsible for authorized, lawful disclosure;
office2pdf and its maintainers disclaim related liability to the extent
permitted by applicable law. Read the [submission policy](CONTRIBUTING.md)
before submitting documents, screenshots, logs, or test fixtures.

Visual PRs follow the [evidence contract](assets/bugfixes/README.md) and finish
the [memory and speed pass](AGENTS.md#final-memory-and-speed-pass) after visual
acceptance. CI requires its completion record or a non-placeholder exemption
explanation; review verifies no runtime impact for exemptions, measurements,
and any revalidation.

## License

Licensed under [Apache License, Version 2.0](LICENSE).
