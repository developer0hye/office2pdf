# DrawingML pattern fills

[PatternFill](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.drawing.patternfill?view=openxml-3.0.1)
describes the preset and two colour containers. The preset supplies no numeric
line pitch or stroke width. Each colour may carry its own
[alpha](https://ooxml.info/docs/20/20.1/20.1.2/20.1.2.3/20.1.2.3.1/).
[python-pptx](https://github.com/scanny/python-pptx/blob/278b47b1dedd5b46ee84c286e77cdfb0bf4594be/src/pptx/dml/fill.py#L296-L324)
also keeps foreground and background separate.

## Observations

- LibreOffice Writer 24.2.7.2 on Linux draws the opaque `wdUpDiag` and
  `wdDnDiag` panels in the [probe](../scripts/probes/issue-3174-patterns.json)
  with 0.1 pt strokes about 5 pt apart, or about 7.07 pt along each axis.
  The square grid (`cross`) has a 5 pt pitch. Separate `dkVert` and `ltVert`
  samples give 1.3 and 2.5 pt pitch. These are reference approximations.
  Native Word and PowerPoint spacing remains unverified.
- [LibreOffice's importer](https://github.com/LibreOffice/core/blob/9a20522b66f65fbb3060f4ab2d3d898da683f3d8/oox/source/drawingml/fillproperties.cxx#L762-L789)
  applies foreground transparency to the hatch fill and tests whether the
  background is fully clear. Over a blue rectangle, changing only the
  background alpha from 10% to 100% left the Writer render unchanged.

## Conversion

Read each colour with the shared DrawingML transforms. Keep a missing
foreground black and a missing background white, following the existing
PPTX fallback. Paint the background once across the shape. Repeating it
inside every tile leaves visible gaps at fractional device coordinates.
The foreground tiles retain their own alpha over that field.
