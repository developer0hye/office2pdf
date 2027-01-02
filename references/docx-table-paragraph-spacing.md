# Word table paragraph spacing

The [WordprocessingML style hierarchy](https://c-rex.net/samples/ooxml/e1/Part4/OOXML_P4_DOCX_Style_topic_ID0ECYKT.html)
places table styles above document defaults and below paragraph styles and
direct formatting. A [conditional region's paragraph properties](https://c-rex.net/samples/ooxml/e1/part4/OOXML_P4_DOCX_pPr_topic_ID0EZGXT.html)
can set line spacing for a first row while the rest of the table keeps the
base style's setting.

Microsoft documents the [units of `w:line`](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.spacingbetweenlines.line?view=openxml-3.0.1).
Automatic spacing uses 240ths of a line. Exact and minimum spacing use twips.
The [docxide-pdf parser](https://github.com/sverrejb/docxide-pdf/blob/1bb140b662a69f8786015c1b532d37d6084d0934/src/docx/styles.rs#L670-L681)
uses the same conversions and [looks up line spacing through the table style chain](https://github.com/sverrejb/docxide-pdf/blob/1bb140b662a69f8786015c1b532d37d6084d0934/src/docx/tables.rs#L296).

In [case 15](https://github.com/sverrejb/docxide-pdf/tree/1bb140b662a69f8786015c1b532d37d6084d0934/tests/fixtures/cases/case15),
`TableGrid` sets `line="240"` and `after="0"` over the document's 276 and 200.
Word's first three natural rows advance by about 14 pt per line. Applying
the document multiple instead adds roughly 2 pt per row (#2147).

In office2pdf, `docx_context_table_style.rs` resolves the region before
paragraph conversion. `docx_styles.rs` records which settings the paragraph
style chain states, since a value equal to a document default can still
override a table style. `docx.rs` applies the cascade separately for line
spacing and space after the paragraph.
