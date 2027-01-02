# XLSX cell fonts

The [cell schema](https://c-rex.net/samples/ooxml/e1/Part4/OOXML_P4_DOCX_c_topic_ID0E1XM4.html)
defaults `c/@s` to zero. The [Office implementation notes](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/2fd4e47f-0965-4c60-95bd-cff980b6c325)
identify `cellXfs` as the indexed table.

- [Excelize GetStyle](https://github.com/qax-os/excelize/blob/1bc3756378a6e2b6f2ad085781772242010e9d73/styles.go#L1670-L1692)
  selects a cell format and follows its `fontId` into the font collection.
  [prepareCellStyle](https://github.com/qax-os/excelize/blob/1bc3756378a6e2b6f2ad085781772242010e9d73/cell.go#L1667-L1684)
  tries nonzero cell, row and column styles in that order.
- [Apache POI XSSFCell](https://github.com/apache/poi/blob/b36e5ca5a48c0da083183ebb931dfce62879a7c6/poi-ooxml/src/main/java/org/apache/poi/xssf/usermodel/XSSFCell.java#L587-L628)
  preserves an explicitly written zero, tries a column before a row and
  falls back to format zero.

For #3196, office2pdf preserves explicit zero and uses the same formatted
row before column order as its indentation reader. Calc 24.2.7.2 reproduced
this precedence in the crossing and `customFormat` controls. In a separate
probe where the named Normal style and the first cell format disagreed,
Calc followed Normal for unindexed text. We follow the cell format in that
case. This distinction still needs a native Excel comparison.

The #1094 Excel grid measurements continue to use the first workbook font.
The [umya accessor proposal](https://github.com/developer0hye/umya-spreadsheet/pull/23)
would expose the resolved style table. The pinned release requires reading
the first cell format from the stylesheet directly.
