# Bidirectional text in centred XLSX cells

For issue #3206, two parts of Typst 0.15.1 explain why decreasing
x coordinates can occur within a single line.

- [Preparation](https://github.com/typst/typst/blob/v0.15.1/crates/typst-layout/src/inline/prepare.rs#L73-L88)
  computes the paragraph's bidirectional layout.
- [Line layout](https://github.com/typst/typst/blob/v0.15.1/crates/typst-layout/src/inline/line.rs#L247-L281)
  handles the visual order. When [assembling the frame](https://github.com/typst/typst/blob/v0.15.1/crates/typst-layout/src/inline/line.rs#L623-L634),
  Typst sorts the items back into logical order and retains their offsets.
  A number can follow a word in the frame and appear on its left.

The [Unicode Bidirectional Algorithm](https://www.unicode.org/reports/tr9/#Reordering_Resolved_Levels)
reorders runs within a line. Typst's dependency
[unicode-bidi 0.3.18](https://github.com/servo/unicode-bidi/blob/580b9c6c68fdb689916017e61d5052be3ed349b5/src/lib.rs#L376-L411)
rules out its pure left-to-right path for strong right-to-left characters,
Arabic numbers, embedding and override initiators, and isolate initiators.

`centered_sheet_lines_label` uses the same character classes across all
runs before enabling the whole-point placement pass. Mixed-direction
lines keep Typst's relative horizontal offsets, even for raised digits
on a different baseline. An entire line can still shift horizontally,
and an odd stack can still move vertically. Excel's precise rounding
for bidirectional lines remains unmeasured.

The document-wide kerning exemption is separate. The font visitor helps
choose the first pass. Generated text still decides whether to repeat
it with the opposite setting, since a covered cell can be omitted and
an explicit right-to-left paragraph can contain only punctuation.
