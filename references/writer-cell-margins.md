# Implicit cell margins in Writer references

The [Open XML documentation for `w:tblCellMar`](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.tablecellmargindefault?view=openxml-3.0.1)
describes how a table inherits margins from a style. A row exception or
`w:tcMar` can override those margins.

- [Word for Mac probes](../assets/bugfixes/issue-1687/README.md) measured
  a 0.48pt inset for a borderless table with no style or stated margins.
  A default Normal Table style changes that measurement.
- In Writer 24.2.7.2, `DomainMapperTableHandler.cxx`
  [defines a distance of 1.90 mm](https://github.com/LibreOffice/core/blob/ee3885777aa7032db5a9b65deec9457448a91162/writerfilter/source/dmapper/DomainMapperTableHandler.cxx#L70)
  and [uses it on both sides](https://github.com/LibreOffice/core/blob/ee3885777aa7032db5a9b65deec9457448a91162/writerfilter/source/dmapper/DomainMapperTableHandler.cxx#L248-L251).
  It [offsets top-level tables in legacy modes](https://github.com/LibreOffice/core/blob/ee3885777aa7032db5a9b65deec9457448a91162/writerfilter/source/dmapper/DomainMapperTableHandler.cxx#L599-L609).
- On the [test document](../tests/fixtures/docx/issue-3187-implicit-cell-margins.docx),
  the three labels start at 25.50pt in Writer and 20.58pt in office2pdf.
  Omitting compatibility mode 15 kept those positions. Modes 12 and 14 moved
  Writer's labels to 20.10pt. In mode 15 both engines agreed with explicit
  side margins of 0, 10, 108 and 160 twips. Both probe series passed their
  unmodified re-zip controls. This document has no native Word export.

`scripts/check_gt_integrity.py` checks for Creator `Writer` and Producer
`LibreOffice` with `pdfinfo`. For mode 15 or an absent mode, it reports
direct body tables with cells, no table style reference or default table
style, no declared table or cell margins and no nested table. The check
uses the standard `word/document.xml`, `word/styles.xml` and `word/settings.xml`
part names and the transitional WordprocessingML namespace.

The advisory identifies candidates for review. All geometry comparisons
and cluster dispositions still apply. See [#3187](https://github.com/developer0hye/office2pdf/issues/3187).
