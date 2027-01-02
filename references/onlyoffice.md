# ONLYOFFICE Document Server

- **URL:** https://github.com/ONLYOFFICE/DocumentServer
- **Focus:** DOCX-compatible document editing and page layout
- **Section API:** https://api.onlyoffice.com/docs/office-api/usage-api/document-api/ApiSection/Methods/SetType/

## Why relevant

- The official `ApiSection.SetType` example treats `continuous` as a section
  start mode that keeps the next section on the current page. It contrasts this
  with `nextPage`, `oddPage`, and `evenPage` starts.
- This supports keeping section-start semantics separate from unconditional
  page breaks in a document conversion pipeline.

## When to consult

- Comparing DOCX section-start and page-flow behavior.

## When the next section requests a different sheet

[ONLYOFFICE checks the sheet before sharing a page](https://github.com/ONLYOFFICE/sdkjs/blob/9d2138866d929be32f1d107e8b5bfae36156e097/word/Editor/Document.js#L4188-L4205).
Its [size comparison](https://github.com/ONLYOFFICE/sdkjs/blob/9d2138866d929be32f1d107e8b5bfae36156e097/word/Editor/sections/sect-pr.js#L245-L254)
includes width, height and orientation. [Writer's DOCX importer](https://github.com/LibreOffice/core/blob/fb774c058e76b6e315555880985ecbae865e1a4e/sw/source/writerfilter/dmapper/PropertyMap.cxx#L1679-L1696)
starts a new page when orientation changes.

In the [sheet-size probe](../scripts/probes/issue-3226-continuous-sheet-width.json),
Writer 24.2 kept the two landscape sections on the same 432 pt sheet.
The right-aligned text ended at 408 pt even when the second section
requested 576 pt. While the sheet is shared, limit the section to the
physical width before subtracting its own margins. Keep negative
[block insets](typst.md) when the section extends into the old margins.
An explicit page break activates the new sheet. The narrower frame
(#3227) and orientation change (#3228) need separate checks against Word.
