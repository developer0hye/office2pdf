# Combined PDF/UA text decorations

Typst 0.15.1 handles the visible rules separately from their PDF attributes.

- [Layout rules](https://github.com/typst/typst/blob/v0.15.1/crates/typst-layout/src/rules.rs#L576-L620) apply underline and strike to the same text.
- [PDF text attributes](https://github.com/typst/typst/blob/v0.15.1/crates/typst-pdf/src/tags/tree/text.rs#L245-L284) resolve one decoration and report an accessibility error when two kinds apply.
- [Within selectors](https://github.com/typst/typst/blob/v0.15.1/crates/typst-library/src/introspection/introspector.rs#L274-L333) find children by document location across groups and page breaks.
- Both the [tag tree](https://github.com/typst/typst/blob/v0.15.1/crates/typst-pdf/src/tags/tree/build.rs#L241-L255) and [PDF content writer](https://github.com/typst/typst/blob/v0.15.1/crates/typst-pdf/src/convert.rs#L372-L382) check the `tagged` flag at both endpoints.
- [krilla 0.8.2](https://github.com/LaurenzV/krilla/blob/3ffdf0588cf98050aad6edba51ca70162e1fb5b5/crates/krilla/src/interchange/tagging/mod.rs#L1032-L1046) emits `TextDecorationType` starting with PDF 1.5.

For #3197, office2pdf selects the strike for tagging because struck text may
represent a deletion. PDF/UA-1 alone records the strike as `LineThrough`.
Combining PDF/UA-1 with PDF/A-1 uses PDF 1.4 and omits the decoration attribute.
In both cases the two painted rules and searchable text stay in place.
