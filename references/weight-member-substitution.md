# Weight members in missing font families

Issue #3193 concerns a DOCX that names `Arial Bold` without setting `w:b`.

- [RunFonts](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.runfonts?view=openxml-3.0.1)
  selects a face for each script slot. [Bold](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.bold?view=openxml-3.0.1)
  is a separate style toggle. Deciding how to substitute a missing face
  belongs in the renderer. Keep the requested name intact during parsing.
- [docxide-pdf, Apache-2.0](https://github.com/sverrejb/docxide-pdf/blob/1bb140b662a69f8786015c1b532d37d6084d0934/src/fonts/mod.rs#L322-L331)
  recognises a full face name as a way to reach its family. Its [lookup order](https://github.com/sverrejb/docxide-pdf/blob/1bb140b662a69f8786015c1b532d37d6084d0934/src/fonts/mod.rs#L701-L718)
  tries the document's alternate first. Its comment reports regular weight
  on plain runs. Check the fonts in the actual reference before assuming this.
- [Typst 0.15.1, Apache-2.0](https://github.com/typst/typst/blob/v0.15.1/crates/typst-library/src/text/font/book.rs#L139-L162)
  chooses a family member by [variant distance](https://github.com/typst/typst/blob/v0.15.1/crates/typst-library/src/text/font/book.rs#L198-L226).
  The nearest weight can be regular. Seeing a family in the book alone
  does not establish that its light or bold member exists.

In an existing Word export, 21 uniquely matched runs naming `Arial Bold`
without a direct `w:b` used Arial-BoldMT. Seventeen had neither a paragraph
style nor a character style specified. The default styles had no bold toggle.
On the authored control, Writer 24.2.7.2 on Linux used Noto Sans Regular
for that name and Liberation Sans Bold for `Arial` with `w:b`.

Compare both forms with the same font set. Check the actual font, weight,
line position and missing-font diagnostic. A full-name substitution such
as `Calibri Light` retains its own mapping.
