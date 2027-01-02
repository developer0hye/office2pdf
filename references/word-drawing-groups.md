# Word drawing groups

The [WordprocessingGroup element](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/526d1fff-c66c-4a50-b580-41a53622f375)
encloses multiple drawing objects. Two readers show how to retain them.

- [docx4j, CTWordprocessingGroup](https://github.com/plutext/docx4j/blob/0eec2587ab38db5265ce66c12423849c1bea2c60/docx4j-openxml-objects/src/main/java/org/docx4j/com/microsoft/schemas/office/word/x2010/wordprocessingGroup/CTWordprocessingGroup.java#L30-L76)
  keeps a list of mixed children after the group's own properties.
- [LibreOffice, WpgContext](https://github.com/LibreOffice/core/blob/fb774c058e76b6e315555880985ecbae865e1a4e/oox/source/shape/WpgContext.cxx#L35-L79)
  gives a shape, a picture and a nested group their own child contexts.

For #3173, place the header or footer frame from `wp:anchor` once. Apply the
body group's coordinate transforms to its members in order. Reading through
the group as a single shape lets a child's gradient cover the whole anchor.

The [header probe](../scripts/probes/issue-3173-header-group.json) changes the
backing under two badges and a transparent gradient. Writer on Linux provides
a comparison for child paint. Word placement of labels in these stories still
needs a native export.

For #3175, keep `wp:inline` around the ordered children. Its extent and
effect margins reserve one position between adjacent runs. The picture
scan identifies each outer drawing, while the contents of a group and
the tables in a story have separate scans. A drawing inside a table must
not advance the group scan of the next ordinary paragraph.

The [inline probe](../scripts/probes/issue-3175-inline-header-group.json)
changes just the backing color under two smaller panels. Writer shows
all three layers. The [inset probe](../scripts/probes/issue-3209-inset-group.json)
changes only the backing height. Writer rescales the other panels to fill
the declared group. Keep the coordinate transform measured for
[body groups in Word](https://github.com/developer0hye/office2pdf/pull/3117)
pending a native header and footer comparison in #3209.
