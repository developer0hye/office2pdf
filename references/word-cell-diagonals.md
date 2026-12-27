# Diagonal rules of Word table cells

`w:tl2br` and `w:tr2bl`, used in `docx_cell_diagonals.rs`, `typst_gen_word_cell_diagonals.rs`
and `word_cell_diagonals.rs` (issue #2167).

- [MS-OE376 2.1.174](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oe376/575e93b1-372b-4dd9-866d-01239859206a):
  Word draws a diagonal as one solid line, except for dotted, dashed, dashSmallGap, dotDash,
  dotDotDash and double.

The rest was measured in PDF exports of Word 16.118 for Mac with one-factor documents.

- **Width**: down to the next step of 0.24pt, at least one step (`w:sz` 0 to 3), with no upper
  limit. `thick` is twice as wide. Broken lines are always one step wide.
- **Double**: the export holds a band of three widths and a line of one width over it in the same
  color, so it reads as one solid band, against the note above. We draw the band.
- **`nil`** draws nothing. **`none`** draws nothing with neither a size nor a color, which is what
  Word writes; with either it is a solid line. docx-rs reports a missing size as 4 and a missing
  color as 000000, so `none` with exactly these values also draws nothing here.
- **Styles**: a cell states each direction for itself, also with `nil`. In a table style, a
  diagonal of the whole table outranks those of the regions; between regions the usual order holds.
- **Corners**: from the lower end of the widest rule above the row and the inner edge of the rule at
  the left to the boundaries at the right and below. An upper cell margin moves the upper corners
  down by the widest one of the row, less the margin of the cell where the row has a lower margin.
- **Order**: over the text and over nested tables, the falling line first. Table direction does not
  mirror them.
- **Pages**: each part of a split row has its own full diagonals. A merged cell has them only on its
  first page, unless its own text continues; then the last cell under it states those of the next page.
