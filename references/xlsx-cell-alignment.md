# XLSX vertical alignment

The [cell schema](https://c-rex.net/samples/ooxml/e1/Part4/OOXML_P4_DOCX_c_topic_ID0E1XM4.html)
defaults `c/@s` to zero. [Office's cell notes](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/2fd4e47f-0965-4c60-95bd-cff980b6c325)
identify `cellXfs` as the table. The [format notes](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/68362a4b-5589-4504-b566-e8154dce1de3)
distinguish the alignment switch on a named style from a cell format's
response to later edits of that style.

- [Excelize GetStyle](https://github.com/qax-os/excelize/blob/1bc3756378a6e2b6f2ad085781772242010e9d73/styles.go#L1670-L1695)
  reads alignment from the selected cell format.
  [prepareCellStyle](https://github.com/qax-os/excelize/blob/1bc3756378a6e2b6f2ad085781772242010e9d73/cell.go#L1667-L1684)
  tries nonzero cell, row and column indices in order.
- [Apache POI XSSFCell](https://github.com/apache/poi/blob/b36e5ca5a48c0da083183ebb931dfce62879a7c6/poi-ooxml/src/main/java/org/apache/poi/xssf/usermodel/XSSFCell.java#L587-L628)
  preserves explicit zero, checks the column before the row and finally
  selects format zero.

For #3199 office2pdf preserves explicit zero. Unindexed cells follow the
active row, column and first cell format in the same order as
[cell fonts](xlsx-cell-fonts.md). A selected band with bottom or only
horizontal alignment ends the search. Calc 24.2.7.2 confirmed this order
on the crossing controls. In a separate probe with conflicting defaults,
Calc used Normal for an omitted index and the first cell format for explicit
zero. Native Excel verification of that distinction is pending in #3204.

The pinned reader resolves indexed cells before office2pdf sees them.
Issues #3202 and #3203 track a cleared `applyAlignment` flag and a missing
alignment child respectively.

Typst 0.15.1's [measure example](https://github.com/typst/typst/blob/v0.15.1/crates/typst-library/src/layout/measure.rs#L19-L47)
places the measurement in a contextual function. We emit one such function
for centred paragraphs that may need the odd-line correction (#1494).
Each call passes the available text width and measures its own wrapped body.

[Typst's line breaker](https://github.com/typst/typst/blob/v0.15.1/crates/typst-layout/src/inline/linebreak.rs#L693-L782)
uses [Unicode line breaking](https://www.unicode.org/reports/tr14/#LB23)
and optional hyphenation. Rules LB23, LB25 and LB28 keep adjacent ASCII
letters and digits together. With hyphenation off, a plain label made of
those characters and at most one space cannot reach the third line where
the correction first applies.
