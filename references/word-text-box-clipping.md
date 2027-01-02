# Fixed-height Word text boxes

The [Open XML SDK](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.office2010.word.drawingshape.textbodyproperties?view=openxml-3.0.1)
lists the fit modes inside `wps:bodyPr`. [LibreOffice WpsContext](https://github.com/LibreOffice/core/blob/fb774c058e76b6e315555880985ecbae865e1a4e/oox/source/shape/WpsContext.cxx#L844-L869)
switches automatic height off for `a:noAutofit` and on for `a:spAutoFit`.
Only the explicit fixed mode selects clipping here.

[Word for Mac measurements](https://github.com/developer0hye/office2pdf/issues/2964)
show overflowing lines starting at the top for all three anchors, with
the last line cut at the bottom inset. Include the inner half of a body
box's outline in its padding ([#2314](https://github.com/developer0hye/office2pdf/issues/2314)).

[Typst block layout](https://github.com/typst/typst/blob/v0.15.1/crates/typst-layout/src/flow/block.rs#L66-L101)
applies the clip after layout and before painting the frame. Place a tall
flow inside an unbreakable block to preserve the last lines' spacing and
the inline drawing's baseline. Leave room for overhangs and accents. A label
identifies the finished frame where the renderer can discard text whose
ink lies wholly below the cut.

The [first shape of a linked story](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/9ef316cc-3b39-4765-89ac-f8524fab383b)
holds all its text. Preserve that text when another box refers to the same
story ID until the converter can flow it across boxes (#2970).

The [inset probe](../scripts/probes/issue-2964-fixed-text-box.json)
varies the bottom inset of a four-line box. In the [grid probe](../scripts/probes/issue-3211-text-box-grid.json)
Writer 24.2 on Linux keeps its line pitch inside the box as the section
grid changes. Keep the Word rule measured in [#2972](https://github.com/developer0hye/office2pdf/issues/2972)
when interpreting the extra line in Writer (#3211).
