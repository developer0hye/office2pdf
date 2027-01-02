# Reference Projects

Curated open-source projects relevant to office2pdf's architecture (OOXML → IR → Typst → PDF).

## OOXML Parsing

| Project | Lang | Focus | Detail |
|---------|------|-------|--------|
| [docx4j](https://github.com/plutext/docx4j) | Java | OOXML parsing, DOCX text box content controls and PDF export | [docx4j.md](docx4j.md) |
| [LibreOffice WpgContext](https://github.com/LibreOffice/core/blob/fb774c058e76b6e315555880985ecbae865e1a4e/oox/source/shape/WpgContext.cxx#L35-L79) and docx4j | C++ / Java | Anchored and inline Word drawing groups in headers and footers | [word-drawing-groups.md](word-drawing-groups.md) |
| [LibreOffice WpsContext](https://github.com/LibreOffice/core/blob/fb774c058e76b6e315555880985ecbae865e1a4e/oox/source/shape/WpsContext.cxx#L844-L869) and Typst | C++ / Rust | Fixed-height Word text boxes and searchable text | [word-text-box-clipping.md](word-text-box-clipping.md) |
| [Open XML SDK](https://github.com/dotnet/Open-XML-SDK), LibreOffice Writer and docx4j | C# / C++ / Java | Word text box percentages, page dimensions and margins | [docx-relative-box-size.md](docx-relative-box-size.md) |
| [python-docx](https://github.com/python-openxml/python-docx) | Python | DOCX object model | [python-docx.md](python-docx.md) |
| [python-pptx](https://github.com/scanny/python-pptx) | Python | PPTX slide master/layout inheritance | [python-pptx.md](python-pptx.md) |
| [Apache POI](https://github.com/apache/poi) | Java | Active DrawingML theme colors and the OOXML row/column/cell object model | [apache-poi.md](apache-poi.md) |
| [.NET / Apache POI compatibility readers](https://source.dot.net/System.IO.Packaging/System/IO/Packaging/XmlCompatibilityReader.cs.html) | C# / Java | PPTX alternate-content branch selection | [pptx-alternate-content.md](pptx-alternate-content.md) |
| [openpyxl](https://github.com/ericgazoni/openpyxl) | Python | XLSX reader/writer and indexed color palette | [openpyxl.md](openpyxl.md) |
| [excelize](https://github.com/qax-os/excelize) | Go | XLSX (most complete impl) | [excelize.md](excelize.md) |
| [Excelize and Apache POI](https://github.com/qax-os/excelize) | Go / Java | XLSX default cell fonts and row or column overrides | [xlsx-cell-fonts.md](xlsx-cell-fonts.md) |
| [Excelize](https://github.com/qax-os/excelize), [Apache POI](https://github.com/apache/poi) and [Typst](https://github.com/typst/typst) | Go / Java / Rust | XLSX vertical alignment, omitted cell style indices and centred lines | [xlsx-cell-alignment.md](xlsx-cell-alignment.md) |
| [Open-XML-SDK](https://github.com/dotnet/Open-XML-SDK) | C# | Microsoft's official OOXML SDK | [open-xml-sdk.md](open-xml-sdk.md) |
| [docxjs](https://github.com/VolodymyrBaydalka/docxjs) | TS | DOCX → HTML renderer | [docxjs.md](docxjs.md) |
| [PptxGenJS](https://github.com/gitbrent/PptxGenJS) | TS | PPTX table text layout heuristics | [pptxgenjs.md](pptxgenjs.md) |

## Document Conversion & IR Design

| Project | Lang | Focus | Detail |
|---------|------|-------|--------|
| [html5ever / mailparse](https://github.com/servo/html5ever) | Rust | HTML and MIME decoding for DOCX imports | [html-import.md](html-import.md) |
| [docxide-pdf](https://github.com/sverrejb/docxide-pdf) | Rust | Word-based DOCX fixtures and direct PDF rendering | [docxide-pdf.md](docxide-pdf.md) |
| [docxide-pdf line layout](https://github.com/sverrejb/docxide-pdf/blob/1bb140b662a69f8786015c1b532d37d6084d0934/src/pdf/layout.rs#L2051-L2066) | Rust | Pending spaces before a word, tab or line ending | [word-trailing-spaces.md](word-trailing-spaces.md) |
| [pandoc](https://github.com/jgm/pandoc) | Haskell | Universal converter (DOCX reader + Typst writer) | [pandoc.md](pandoc.md) |
| [mammoth.js](https://github.com/mwilliamson/mammoth.js) | JS | DOCX → semantic HTML | [mammoth.md](mammoth.md) |
| [ONLYOFFICE](https://github.com/ONLYOFFICE/sdkjs) and [LibreOffice Writer](https://github.com/LibreOffice/core) | JavaScript / C++ | Continuous DOCX sections and changes in sheet dimensions | [onlyoffice.md](onlyoffice.md) |
| [LibreOffice Writer](https://github.com/LibreOffice/core/blob/022c34f162f94d59499ec48e48edbfd075f583b0/sw/source/core/text/itrform2.cxx#L2445-L2469) | C++ | Exact and at-least line heights | [libreoffice-writer-line-height.md](libreoffice-writer-line-height.md) |
| [LibreOffice Writer](https://github.com/LibreOffice/core/blob/f35aaec880d081205dc42ce36a4161c5acbbdefa/sw/source/core/text/txtfld.cxx#L329-L416) | C++ | List labels formatted by the paragraph mark | [libreoffice-writer-numbering-label-font.md](libreoffice-writer-numbering-label-font.md) |

## Typst & PDF Generation

| Project | Lang | Focus | Detail |
|---------|------|-------|--------|
| [typst](https://github.com/typst/typst) | Rust | Typesetting engine, breakable blocks and continuous section margins | [typst.md](typst.md) |
| [Typst](https://github.com/typst/typst) and [unicode-bidi](https://github.com/servo/unicode-bidi) | Rust | Centring wrapped XLSX cells with bidirectional text | [xlsx-bidi-centering.md](xlsx-bidi-centering.md) |
| [Typst font selection](https://github.com/typst/typst/blob/v0.15.1/crates/typst-library/src/text/mod.rs#L1082-L1098) | Rust | Text without a named font when the default family is missing | [typst-default-text-face.md](typst-default-text-face.md) |
| [Typst paragraph and heading model](https://typst.app/docs/reference/model/par/) | Rust | Valid heading/paragraph nesting and first-line indents | [word-heading-paragraphs.md](word-heading-paragraphs.md) |
| [Typst flow distribution](https://github.com/typst/typst/blob/v0.15.1/crates/typst-layout/src/flow/distribute.rs) | Rust | Word paragraph keeps and widow control | [word-paragraph-pagination.md](word-paragraph-pagination.md) |
| [Typst and krilla](https://github.com/typst/typst/blob/v0.15.1/crates/typst-pdf/src/tags/tree/text.rs#L245-L284) | Rust | Combined underline and strikethrough in PDF/UA | [pdf-ua-decorations.md](pdf-ua-decorations.md) |
| [krilla](https://github.com/LaurenzV/krilla) | Rust | PDF generation (PDF/A + PDF/UA) | [krilla.md](krilla.md) |
| [hayro](https://github.com/LaurenzV/hayro) | Rust | PDF renderer (visual comparison testing) | [hayro.md](hayro.md) |
| [veraPDF](https://github.com/veraPDF/veraPDF-library) | Java | PDF/A and PDF/UA validation | [verapdf.md](verapdf.md) |
| [libjpeg-turbo](https://github.com/libjpeg-turbo/libjpeg-turbo) | C | JPEG scan boundaries, thumbnails and color markers | [libjpeg-turbo.md](libjpeg-turbo.md) |
| [zune-image](https://github.com/etemesi254/zune-image) | Rust | JPEG decoding used through image and Typst | [zune-image.md](zune-image.md) |

## Math Equations

| Project | Lang | Focus | Detail |
|---------|------|-------|--------|
| [texmath](https://github.com/jgm/texmath) | Haskell | OMML ↔ Typst math conversion | [texmath.md](texmath.md) |
| [tex2typst](https://github.com/qwinsi/tex2typst) | TS | LaTeX ↔ Typst math mappings | [tex2typst.md](tex2typst.md) |

## Font Handling

| Project | Lang | Focus | Detail |
|---------|------|-------|--------|
| [rustybuzz](https://github.com/harfbuzz/rustybuzz) | Rust | Text shaping (used by Typst) | [rustybuzz.md](rustybuzz.md) |
| [Typst Kit and PDFBox](system-font-discovery.md) | Rust / Java | Sharing discovered fonts across substitution, measurement and compilation |
| [Typst and docxide-pdf](weight-member-substitution.md) | Rust | Resolving a missing weight member through its base family |
| [allsorts](https://github.com/yeslogic/allsorts) | Rust | Font parsing, shaping, subsetting | [allsorts.md](allsorts.md) |
| [LibreOffice VCL.xcu](https://github.com/LibreOffice/core/blob/a11496e66e08c820df21e7985ba79e6a9bd6d7f0/officecfg/registry/data/org/openoffice/VCL.xcu) | XML/C++ | Missing-font substitution table | [libreoffice-vcl-font-substitution.md](libreoffice-vcl-font-substitution.md) |

## Chart Rendering

| Project | Lang | Focus | Detail |
|---------|------|-------|--------|
| [plotters](https://github.com/plotters-rs/plotters) | Rust | Data visualization (SVG/PNG) | [plotters.md](plotters.md) |
| [charts-rs](https://github.com/vicanso/charts-rs) | Rust | Chart rendering (more chart types) | [charts-rs.md](charts-rs.md) |
| [LibreOffice OOXML](https://github.com/LibreOffice/core/blob/9a20522b66f65fbb3060f4ab2d3d898da683f3d8/oox/source/drawingml/chart/objectformatter.cxx#L766-L816) | C++ | Automatic pie colors across theme accent cycles | [office-pie-colors.md](office-pie-colors.md) |

## Visual Audit Tools

| Project | Focus | Detail |
|---------|-------|--------|
| [ImageMagick](https://github.com/ImageMagick/ImageMagick) | Raw diff components and thin-rule preservation | [imagemagick-diff-census.md](imagemagick-diff-census.md) |
| [LibreOffice Writer](https://github.com/LibreOffice/core/blob/ee3885777aa7032db5a9b65deec9457448a91162/writerfilter/source/dmapper/DomainMapperTableHandler.cxx#L248-L251) | Implicit cell margins in DOCX references | [writer-cell-margins.md](writer-cell-margins.md) |
| [LibreOffice Writer](https://github.com/LibreOffice/core/blob/ee3885777aa7032db5a9b65deec9457448a91162/sw/source/core/text/porrst.cxx#L438-L482) | Reduced line spacing in blank DOCX paragraphs | [writer-blank-line-spacing.md](writer-blank-line-spacing.md) |

## OOXML Specification

| Resource | Type |
|----------|------|
| [ECMA-376](https://ecma-international.org/publications-and-standards/standards/ecma-376/) | Official spec (free download) |
| [officeopenxml.com](http://officeopenxml.com/) | Readable OOXML reference |
| [Word table paragraph spacing](docx-table-paragraph-spacing.md) | Style hierarchy and line units in ordinary and conditional table styles |
| [Word minimum row heights](docx-minimum-row-height.md) | First-fragment reservation and pagination of long rows |
| [Word picture anchors and paragraph marks](docx-picture-marks.md) | Line height for body paragraphs containing only pictures with no wrapping |
| [DrawingML bracePair](https://github.com/sverrejb/docxide-pdf/blob/1bb140b662a69f8786015c1b532d37d6084d0934/tools/data/presetShapeDefinitions.xml) | Independent fill/stroke contours and adjustment ([detail](drawingml-brace-pair.md)) |
| [DrawingML fillRef](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.drawing.fillreference) | No-fill indices and style-matrix indexing ([detail](drawingml-fill-reference.md)) |
| [DrawingML gradient stops](https://ooxml.info/docs/20/20.1/20.1.8/20.1.8.36/) | Stop position, alpha and whole-fill opacity ([detail](drawingml-gradient-opacity.md)) |
| [DrawingML pattern fills](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.drawing.patternfill?view=openxml-3.0.1) | Foreground and background colours, opacity and line spacing ([detail](drawingml-pattern-fills.md)) |
| [MS-OE376 2.1.174](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oe376/575e93b1-372b-4dd9-866d-01239859206a) | Line styles of the diagonals of Word table cells, with probes of Word ([detail](word-cell-diagonals.md)) |
| [PowerPoint BulletFormat docs](https://learn.microsoft.com/en-us/office/vba/api/powerpoint.bulletformat) | PowerPoint bullet semantics reference ([detail](powerpoint-bulletformat.md)) |
| [MS-OE376 2.1.1319](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oe376/4823e093-d57b-4b05-91a6-4858174d8b64) | DrawingML size inheritance and blank lines in PowerPoint ([detail](powerpoint-blank-paragraphs.md)) |
| [DrawingML spacing points](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.drawing.spacingpoints?view=openxml-3.0.1) | PowerPoint baselines and fixed line heights across mixed-size hard breaks ([detail](powerpoint-point-spacing.md)) |

## Native Excel Layout

| Reference | Focus | Detail |
|-----------|-------|--------|
| [Native Excel probes (#1728)](https://github.com/developer0hye/office2pdf/issues/1728) | Plain left header/footer anchors and scaled footer inset | [excel-plain-header-footer.md](excel-plain-header-footer.md) |
| [Excel for Mac export (#2993)](https://github.com/developer0hye/office2pdf/issues/2993) | First printed number, worksheet selection and workbook totals | [excel-first-page-number.md](excel-first-page-number.md) |

## Development Tools

| Resource | Focus |
|----------|-------|
| [Cargo and rustdoc](https://github.com/rust-lang/cargo) | [Workspace API documentation and target names](workspace-rustdoc.md) |

## Agent Harness

| Resource | Type |
|----------|------|
| [Meta-Harness (arXiv:2603.28052)](https://arxiv.org/abs/2603.28052) | Harness search from raw prior traces ([detail](meta-harness.md)) |
| [OpenAI Codex](https://github.com/openai/codex) | Headless CLI, JSONL events and structured reports ([detail](codex.md)) |
| [GitHub CLI](https://github.com/cli/cli) | Complete PR enumeration for progress detection ([detail](github-cli-pagination.md)) |
