# Excel first page number

The [Excel for Mac export reported in #2993](https://github.com/developer0hye/office2pdf/issues/2993)
prints two three-page sheets with enabled starts of 10 and 50 as pages
10 through 15 of 6. Resolve the start from the first sheet that contributes
a page. Add it to the zero-based physical page index for `&P`. Keep the
physical count for `&N`, including across streaming chunks.

SpreadsheetML `CT_PageSetup` defaults `firstPageNumber` to 1 and
`useFirstPageNumber` to false. The [Excel implementation notes](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oe376/e51627aa-ff12-4b38-ba32-a0eb8249a2aa)
describe an unsigned attribute with signed starts up to 32767 in magnitude.
We interpret the signed endpoints as authoritative and decode the 32-bit
pattern. The published decimal value for −32767 is inconsistent with that
encoding. The default when the first sheet is automatic and a later sheet
has a start follows the shared-sequence rule by inference.

[Calc imports both settings](https://github.com/LibreOffice/core/blob/ce8edbebd7248b45fc5cee157a9e20b728befca9/sc/source/filter/oox/pagesettings.cxx#L171-L185)
and [limits the result](https://github.com/LibreOffice/core/blob/ce8edbebd7248b45fc5cee157a9e20b728befca9/sc/source/filter/oox/pagesettings.cxx#L983)
before [selecting a start per sheet](https://github.com/LibreOffice/core/blob/ce8edbebd7248b45fc5cee157a9e20b728befca9/sc/source/ui/view/printfun.cxx#L960-L962).
On the two-page inventory fixture, Calc 24.2.7.2 printed 10 and 11.
Removing or disabling the flag gave 1 and 2. A separate two-sheet
probe gave 10–12 and 50–52. The unmodified re-zip controls matched.
Use the Calc reference for the single-sheet fixture and the reported
Excel sequence for the cross-sheet test.
