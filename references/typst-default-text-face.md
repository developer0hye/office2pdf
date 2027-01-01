# Typst default text face

Issue #3165 concerns native builds without Typst's bundled fonts.

- Typst 0.15.1 gives text the [default family Libertinus Serif](https://github.com/typst/typst/blob/v0.15.1/crates/typst-library/src/text/mod.rs#L173-L182).
  Its [fallback list](https://github.com/typst/typst/blob/v0.15.1/crates/typst-library/src/text/mod.rs#L1082-L1098)
  tries that family and four emoji families before general font discovery.
  An emoji font can supply decimal digits used in keycap sequences.
- [FontBook](https://github.com/typst/typst/blob/v0.15.1/crates/typst-library/src/text/font/book.rs#L47-L126)
  looks up lowercased names. Its general fallback search checks coverage
  of the first significant character, so a match on a digit alone does
  not establish coverage of a whole label.
- [Library.styles](https://github.com/typst/typst/blob/v0.15.1/crates/typst-library/src/lib.rs#L166-L177)
  supplies defaults beneath document styles. If Libertinus Serif is absent,
  office2pdf chooses a family covering ASCII letters and digits from the
  effective font book, trying Office serif substitutes first. Explicit run
  families still take priority. When no such family exists, the library
  retains its defaults.
- Typst's [shaper](https://github.com/typst/typst/blob/v0.15.1/crates/typst-layout/src/inline/shaping.rs#L917-L952)
  uses the first unrestricted face as a similarity hint for missing glyphs.
  A [coverage filter](https://github.com/typst/typst/blob/v0.15.1/crates/typst-layout/src/inline/shaping.rs#L1032-L1053)
  limits the substitute to Latin and printable ASCII, keeping unrelated
  symbols and scripts on the existing fallback path.
