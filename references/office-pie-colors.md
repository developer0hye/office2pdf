# Classic Office pie colors

[LibreOffice’s chart formatter](https://github.com/LibreOffice/core/blob/9a20522b66f65fbb3060f4ab2d3d898da683f3d8/oox/source/drawingml/chart/objectformatter.cxx#L766-L816)
spreads accent cycles between a 70% shade and a 70% tint. Native Office
exports establish the point count and rounding for classic 2D pies (#2510).

- PowerPoint for Mac 16.115.3 gave the same multicolor pattern for an
  omitted style and styles 2, 10, 18, 26, 34 and 42. Separate chart style
  and color style parts are outside these probes.
- Varying the number of cached values from 1 to 36 gave 274 wedge colors
  across 20 point counts. Word and Excel 16.115.3 matched PowerPoint at
  5, 6, 7, 12 and 13 points. Each unmodified re-zip matched its base.
- For zero-based point `i` and value count `n`, take
  `floor(140 * (floor(i / 6) + 1) / (floor(n / 6) + 2)) - 70`.
  Count missing and zero-valued slots. Changing category count alone
  left the colors unchanged.
- Apply negative percentages as a linear-light shade and positive ones
  as a linear-light tint toward white. At six points the first cycle
  retains 76% of the accent. A seventh point mixes in 23% white.
- A point without shape properties inherits its series fill. A point
  with its own `c:spPr` uses the declared fill or, for an empty shape
  or outline alone, automatic paint even over a hidden series.
  Hidden slots still count. With `<c:varyColors val="0"/>` the automatic
  fill stays at accent 1.
