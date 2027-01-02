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
