# Word minimum row heights

Word treats omitted `w:trHeight/@w:hRule` as `atLeast`
([MS-OI29500, trHeight](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/5919e0bd-e6ce-477e-8d66-0e5282f5c506)).
An explicit `auto` discards the height. `exact` sets a fixed track.

The [Word export with a 350pt minimum](https://github.com/sverrejb/docxide-pdf/tree/fe7b8beafa7612cc89ad62a7d27b2c6141c4d6ed/tests/fixtures/cases/first-header-minimum-overflow)
has less than 350pt left on page one after the header and body paragraph.
Word waits until page two and then spreads the row over three pages.
[Without the minimum](https://github.com/sverrejb/docxide-pdf/tree/fe7b8beafa7612cc89ad62a7d27b2c6141c4d6ed/tests/fixtures/cases/first-header-no-minimum-overflow)
the row starts on page one. Writer starts both on page one in the local
24.2.7.2 comparison.

docxide-pdf computes a
[minimum including insets](https://github.com/sverrejb/docxide-pdf/blob/1bb140b662a69f8786015c1b532d37d6084d0934/src/pdf/table_layout.rs#L1276-L1295)
and [compares it with the remaining room](https://github.com/sverrejb/docxide-pdf/blob/1bb140b662a69f8786015c1b532d37d6084d0934/src/pdf/table.rs#L2071-L2082).

In #3185 rows without `w:cantSplit` can continue in top-level tables
flowing in a single-column DOCX body. Rows in nested tables and tables
placed in a frame stay whole.
The first cell keeps the existing zero-width box beside the text.
Typst's [auto row sizing](https://github.com/typst/typst/blob/v0.15.1/crates/typst-layout/src/grid/layouter.rs#L1147-L1184)
can defer the row when the box cannot start. Breakable padding lets later
text continue. A recurring header and horizontal rules reduce the room
available to the row on a fresh page. Typst [subtracts the repeating
header](https://github.com/typst/typst/blob/v0.15.1/crates/typst-layout/src/grid/rowspans.rs#L543-L591)
when preparing later regions. We use the existing Word story table height
calculation for these rows. When the minimum exceeds that space we use a
[breakable block](https://github.com/typst/typst/blob/v0.15.1/crates/typst-layout/src/flow/block.rs#L373-L418)
to distribute the reservation. We limit that block to the 31,680 twips
Word accepts for `w:val` so a malformed minimum cannot reserve arbitrary
numbers of pages. The actual content can still extend past the block.
The paired Word examples only exercise minima that fit a full body.
