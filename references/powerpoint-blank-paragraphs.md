# Blank lines in PowerPoint text boxes

## Native measurements and specification

- [#3008](https://github.com/developer0hye/office2pdf/issues/3008) records a
  38.16pt gap between 16pt Arial baselines in PowerPoint for Mac 16.118.1,
  both across an empty run and across `<a:p/>`.
- [MS-OE376 2.1.1319(c,e)](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oe376/4823e093-d57b-4b05-91a6-4858174d8b64)
  gives `sz` a final fallback of 1800 hundredths of a point after inheritance.
  [DrawingML end properties](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.drawing.endparagraphrunproperties?view=openxml-3.0.1)
  leave the treatment of an omitted mark to the application.
- [#1917](https://github.com/developer0hye/office2pdf/issues/1917) covers the
  separate advances of a formatted break and the final mark. [#1375](https://github.com/developer0hye/office2pdf/issues/1375)
  measures saved font scaling on visible text. Applying that scale to the
  blank line keeps the line height and percentage spacing consistent.

## Other implementations and local probes

- [Bloomcast](https://github.com/duongbinh2k1/bloomcast/blob/1efbbb449ba46ea1d9da1533affb2000bb22685c/crates/typst/src/slides/text.rs#L185-L204)
  resolves first-run properties and [inserts a zero-width space](https://github.com/duongbinh2k1/bloomcast/blob/1efbbb449ba46ea1d9da1533affb2000bb22685c/crates/typst/src/slides/text.rs#L260-L270).
  [ooxml-pages](https://github.com/Kai-Jungsthoefel/ooxml-pages/blob/18c0f10ac27a29efe5c067ea3f7eddb7d1c31db2/src/pptx/text.ts#L495-L504)
  uses the scaled end properties when the paragraph has no text.
  [office-pdf](https://github.com/jophoz/office-pdf/blob/1814c4aa56762e4a4d2546ff18a14181e46453ca/docs/MEASUREMENTS.md#L1406-L1410)
  reports 43.2pt for a 36pt mark.
- Impress 24.2.7.2 with Liberation Sans gives a 38.38pt gap in the
  #3008 fixture. Varying one property at a time supports taking the last
  empty run's size unless the mark specifies its own. A bare paragraph
  without inherited size follows the previous line in the same box.
  An unsized empty run instead falls back to 18pt. These precedence
  choices have not been independently verified in PowerPoint.
- The [probe spec](../scripts/probes/issue-3008-blank-paragraphs.json)
  varies only the middle column. With a 10pt empty run Impress measures
  31.21pt between labels. Adding a 24pt end mark increases it to 47.99pt.
  Two bare paragraphs and one paragraph with a break both give 57.57pt.
- In a separate probe with no inherited size, a 24pt break followed by
  an unsized break gives 91.19pt. The first empty line uses 24pt and the
  next two use 18pt each, in addition to the ordinary 16pt line.
- `pptx_slides.rs` passes the resolved mark to the existing blank block in
  `typst_gen.rs`. No placeholder character is needed in ordinary paragraphs.
