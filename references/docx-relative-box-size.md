# Relative sizes of anchored Word text boxes

MS-ODRAWXML places [relative width](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/743d307b-29f1-4821-8232-edbeab1f6b72)
and [relative height](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/91bbc028-4082-42a6-9af7-170c0a2ec6a2)
on the floating drawing. The [Open XML SDK schema](https://github.com/dotnet/Open-XML-SDK/blob/431ab05cf160248cc3885a4a766026d4f8243792/data/schemas/schemas_microsoft_com_office_word_2010_wordprocessingDrawing.json#L37-L162)
requires a reference on each axis and uses `ST_PositivePercentage`.
[Word 2010 accepts positive values](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/25473cfd-41bc-44b9-9cf9-c863922c6bb8)
(notes 125 and 126). Preserve the stored extent on a zero axis.

The [horizontal](https://learn.microsoft.com/en-us/office/vba/api/word.wdrelativehorizontalsize)
and [vertical](https://learn.microsoft.com/en-us/office/vba/api/word.wdrelativeverticalsize)
references distinguish the page, the span between margins and individual
margins. Inside and outside depend on page parity (#3218).

Writer [reads each reference](https://github.com/LibreOffice/core/blob/fb774c058e76b6e315555880985ecbae865e1a4e/sw/source/writerfilter/dmapper/GraphicImport.cxx#L1407-L1484)
and [rounds the percentage](https://github.com/LibreOffice/core/blob/fb774c058e76b6e315555880985ecbae865e1a4e/sw/source/writerfilter/dmapper/GraphicImport.cxx#L1650-L1682).
Keep fractional percentages here. [Writer layout](https://github.com/LibreOffice/core/blob/fb774c058e76b6e315555880985ecbae865e1a4e/sw/source/core/layout/anchoreddrawobject.cxx#L670-L737)
skips relative height on growing text. The page bounds can include
[space for the shadow](https://github.com/LibreOffice/core/blob/fb774c058e76b6e315555880985ecbae865e1a4e/sw/source/core/layout/paintfrm.cxx#L6761-L6808).
Use physical page size here. Word for Windows and Mac both placed
a 100% box at the page edges within 0.15 pt on a separate document.

The [width probe](../scripts/probes/issue-3215-relative-text-box.json)
varies the percentage of a 336 pt text area on a 432 pt page.
The [page](../scripts/probes/issue-3216-page-text-box.json),
[footer](../scripts/probes/issue-3217-footer-text-box.json),
[outside margin](../scripts/probes/issue-3218-outside-text-box.json)
and [inherited header](../scripts/probes/issue-3219-linked-header-box.json)
probes isolate differences with Writer 24.2 that still need Word exports.

## Paper overrides

[docx4j](https://github.com/plutext/docx4j/blob/0eec2587ab38db5265ce66c12423849c1bea2c60/docx4j-core/src/main/java/org/docx4j/model/structure/PageDimensions.java#L231-L320)
sets both `w:pgSz` dimensions for the requested paper and orientation.
[Writer](https://github.com/LibreOffice/core/blob/fb774c058e76b6e315555880985ecbae865e1a4e/sw/source/core/objectpositioning/anchoredobjectposition.cxx#L818-L855)
distinguishes the page frame from its printable area when aligning an object.
Resolve the sheet before computing either span. On a 216 × 432 pt page
with 36 and 60 pt side margins, rotating to landscape changes half the
printable width from 60 to 168 pt. Compare `--landscape` on the
[portrait source](../scripts/probes/issue-3221-paper-text-box.json)
with the landscape variant. The [continuous-section probe](../scripts/probes/issue-3221-continuous-paper.json)
checks the same choice for a right-aligned paragraph on a shared page.
