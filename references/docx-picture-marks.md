# Picture anchors and paragraph marks

The [paragraph mark's run properties](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.paragraphmarkrunproperties?view=openxml-3.0.1)
in `w:pPr/w:rPr` apply to the mark that ends the paragraph.
[`wp:wrapNone`](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.drawing.wordprocessing.wrapnone?view=openxml-3.0.1)
allows text to pass in front of or behind an anchored drawing.

In the [#3184 fixture](../tests/fixtures/docx/issue-3184-floating-picture-mark.docx),
Writer 24.2.7.2 places the caption at 102.001pt with a 48pt mark, both
with and without the picture. A 12pt mark moves it to 60.601pt.
Changing only the drawing run from 3pt to 75pt leaves the caption
at 102.001pt. Two pictures in the paragraph still leave just one line.
The [line-spacing rule](libreoffice-writer-line-height.md) applies to it.

An independent Microsoft Word cover has a 230pt mark and the following
line at 723.20pt. Its baseline in office2pdf moves from 390.105pt to
722.981pt with the mark preserved. The synthetic variants use Writer
as their reference.

`convert_paragraph_blocks` in `crates/office2pdf/src/parser/docx.rs` keeps
the mark in body flow. `generate_body_picture` places these pictures
independently of the line. Inline pictures already participate in line
layout, and top-and-bottom wrapping reserves the picture's height.
