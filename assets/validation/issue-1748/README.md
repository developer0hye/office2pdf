# Excel bottom-legend row seat (#1748)

`native-legend-rows.json` holds 100 legend rows of native Excel for Mac 16.118.1
exports, one authored column chart each: six faces at ten sizes from 6 to 18pt
and ten more faces at 6, 9, 13 and 18pt. The frames differ in height and in
their place on an unscaled page. `verify_seat_rule.py` checks the rule below
against every row.

## Rule

With `ascent` and `descent` per em, `L` their sum and `s` the size, measured up
from the bottom edge of the chart frame:

    key centre     = 9 + 0.495 x L x s        (filled keys and line samples)
    key height     = 0.45 x L x s
    label top      = key centre + L x s / 2 + 0.73
    label baseline = label top - round(ascent x s)

All 100 keys fit within 0.003pt. The ascent drops from 7.55pt to 6.47pt between
a 7pt and a 6pt Segoe UI legend, so its rounded value drops from 8pt to 6pt.
That is why the 6pt row stands higher than the 7pt row, on the baseline of the
9pt row.

The label rise is one constant for a value that differs by face. It does not
change with the size: in these rows each face stays inside a 0.24pt band, the
raster Excel 16.118.1 draws text on. The bands run from 0.38 to 0.57pt (Arial)
up to 0.89 to 1.08pt (Segoe UI). None of the ascent, descent, average advance or
typographic metrics explains the order of the faces, so 0.73 is the middle, and
no row is more than 0.35pt off. Ten later rows (Arial, Segoe UI and Calibri in
bold, and Arial taken from the theme) are at most 0.48pt off.

The #1603 gift workbook with its legend at 6, 7, 9, 12, 14 and 18pt follows the
same rule at its 0.82 print scale.

## Limits

- Excel 16.112 put these baselines on whole sheet points, up to 0.5pt from
  where 16.118.1 has them. The rule follows 16.118.1.
- The line box is `hhea` for 15 faces, Aptos with its larger `usWin` box
  included. For Century Gothic Excel takes the smaller `usWin` box, so the
  converter, which reads `hhea`, seats an 18pt key of that face 0.31pt high.
- Only column charts with a bottom legend of a declared size were measured.
