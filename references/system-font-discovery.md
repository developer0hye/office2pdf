# System font discovery

[Typst Kit 0.15.1](https://github.com/typst/typst/blob/v0.15.1/crates/typst-kit/src/fonts.rs#L15-L95)
keeps its font book and slots together. Its
[system iterator](https://github.com/typst/typst/blob/v0.15.1/crates/typst-kit/src/fonts.rs#L138-L169)
discovers local faces. [PDFBox](https://github.com/apache/pdfbox/blob/trunk/pdfbox/src/main/java/org/apache/pdfbox/pdmodel/font/FontMapperImpl.java#L132-L153)
initializes a shared default filesystem provider and allows a separate provider.

In #3185 a repeating DOCX table heading required glyph advances before
compilation. With no extra paths, measurement and compilation each called
`discover_fonts(&[], true, true)`. Both now use the existing `SYSTEM_FONTS`
slot. Native callers that need ownership clone its `Arc`. The compiler
can still borrow the same book. Nonempty path lists retain their original
priority and cache keys. Embedded-only fonts use a separate catalog.

The picture mark in #3184 needs line metrics after substitution has
indexed the named body font. `discover_font_book` shares the same
metadata via `Arc` when the search includes system and bundled fonts
and no extra paths. Directory-specific and partial searches still
build their own indexes. Discovery reads the files for face metadata.
`FontSlot::get` constructs on-disk `Font` instances on first use.
Bundled faces are loaded when the catalog is built.
