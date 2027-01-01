# Word paragraph pagination

[Word for Mac 16.118 observations](https://github.com/developer0hye/office2pdf/issues/3146)
put a heading on the next page when only one of five following lines fits.
Two lines suffice, or one with widow control off. A splittable six-line
paragraph can leave four lines behind and keep its last two with its neighbour.

## Rules and implementation

- [KeepNext](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.keepnext?view=openxml-3.0.1)
  chains paragraphs. [KeepLines](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.keeplines?view=openxml-3.0.1)
  keeps a paragraph together if it fits on a fresh page.
  [Word ignores keepLines in cells](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/6229412b-f0c6-4019-aabd-260ee2f4145f).
- [WidowControl](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.widowcontrol?view=openxml-3.0.1)
  defaults to on after style inheritance. Both keeps default to off.
  The raw scan in `docx_context_pagination.rs` resolves each flag separately.
- [Bloomcast](https://github.com/duongbinh2k1/bloomcast/blob/1efbbb449ba46ea1d9da1533affb2000bb22685c/crates/typst/src/typst_gen/mod.rs#L401-L442)
  maps keeps to sticky and unbreakable blocks and disables both widow and
  orphan costs together. An unbreakable block can overflow a whole page.
- [Typst 0.15.1 distribution](https://github.com/typst/typst/blob/v0.15.1/crates/typst-layout/src/flow/distribute.rs#L325-L416)
  retries a sticky group unless it already starts at the region top.
  In `generate_paragraph`, an inner sticky block scopes that retry to the
  paragraph itself. The outer block can attach to the next paragraph or row.
- [Jubarte](https://github.com/jandira-tech/jubarte/blob/9262ab594fa2a6e47f9aea603f61dd2c9ff52af4/crates/jubarte-render/src/convert/layout_driver.rs#L139-L222)
  looks ahead to the minimum following content. For ordinary text pairs,
  `open_keep_pair` measures the following paragraph at its layout width and
  reserves its opening lines on the preceding paragraph's last line.
  [Typst's line grouping](https://github.com/typst/typst/blob/v0.15.1/crates/typst-layout/src/flow/collect.rs#L188-L227)
  keeps all three lines of a three-line paragraph with widow control on.

## Reproduction

The synthetic `issue-3146-paragraph-pagination.docx` uses Liberation Serif,
exact 15pt lines and explicit widow control in Normal. LibreOffice Writer
24.2.7.2 on Linux matched the reported heading break with this setting.
Removing the widow setting allowed a lone line in Writer. The PDF tests
also cover the OOXML default independently of that exporter.
