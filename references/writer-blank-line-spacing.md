# Reduced spacing on blank lines in Writer references

With `w:lineRule="auto"`, [`w:line` uses 240ths of a line](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.spacingbetweenlines.line?view=openxml-3.0.1).
Writer 24.2.7.2 has a [separate path for empty paragraphs](https://github.com/LibreOffice/core/blob/ee3885777aa7032db5a9b65deec9457448a91162/sw/source/core/text/porrst.cxx#L438-L482)
that depends on alignment and reads the [font height](https://github.com/LibreOffice/core/blob/ee3885777aa7032db5a9b65deec9457448a91162/sw/source/core/text/porrst.cxx#L406-L417).
Its [first-line formatter](https://github.com/LibreOffice/core/blob/ee3885777aa7032db5a9b65deec9457448a91162/sw/source/core/text/itrform2.cxx#L2212-L2242)
raises positive proportional values below 50% to 50% when first-line shrinking applies.

The [blank example](../tests/fixtures/docx/issue-3190-writer-short-blank.docx)
has a 48pt paragraph mark between two 16pt lines. The [picture example](../tests/fixtures/docx/issue-3184-floating-picture-mark.docx)
adds one unwrapped floating picture. These are MuPDF baselines of the last
label, in points from page top, after varying the middle line on Linux.

| `w:line` | Writer left | Writer centered | Writer left with picture | office2pdf, all three |
| ---: | ---: | ---: | ---: | ---: |
| 60 | 102.001 | 74.401 | 60.601 | 60.599 |
| 120 | 102.001 | 74.401 | 60.601 | 74.398 |
| 180 | 102.001 | 88.201 | 77.851 | 88.196 |

The unmodified re-zip controls matched. Inherited spacing from a base style
also kept the left-aligned blank at 102.001pt at all three settings. A
justified blank followed the centered results. No native Word export of
these variants is available. See [#3190](https://github.com/developer0hye/office2pdf/issues/3190).

For a Writer export, `scripts/check_gt_integrity.py` checks direct body
paragraphs in transitional DOCX. It follows paragraph styles and document
defaults and requires an explicit positive `auto` multiple below one line.
It flags leading (left or start) blanks and paragraphs containing only one
unwrapped floating picture. Other blank alignments are flagged below half
a line. Numbering, frames, explicit `w:bidi`, unresolved style chains,
nonempty text, breaks and fields are outside the check.

Use the paragraph numbers to compare the next baseline with a Word export.
All geometry checks and cluster dispositions still apply.
