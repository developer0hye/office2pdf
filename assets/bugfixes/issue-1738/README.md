# Issue 1738 evidence

The pages show the tracker sheet of the public Gift Budget and Tracker1.xlsx
attachment from #982 (tracked as
`tests/fixtures/xlsx/issue_1603_gift_budget.xlsx`), printed at full size: only
`xl/worksheets/sheet2.xml`'s `pageSetUpPr/@fitToPage` was changed from `true` to
`false`. That package's SHA-256 is
`af4160ca276c3add9e3100f80c8df7156afbdf6ec7a0090161e015a7ccf5d5cb`. `gt.jpg` is
page 2 of the native Excel for Mac export made of it for #1600, at 150 DPI;
`before.jpg` and `after.jpg` are the same page without and with the fix.

The header cells I6, J6 and M6 are wrapped, centred and take two lines. Their
lines start here, in points from the left edge of the page:

| Line | Excel | Before | After |
| --- | ---: | ---: | ---: |
| `Amount` (I6) | 588.000 | 587.622 | 588.000 |
| `budgeted` (I6) | 584.000 | 583.216 | 584.000 |
| `Amount` (J6) | 668.000 | 667.622 | 668.000 |
| `spent` (J6) | 675.000 | 674.360 | 675.000 |
| `In store/` (M6) | 907.000 | 906.834 | 907.000 |
| `Online` (M6) | 912.000 | 911.642 | 912.000 |

`compare.jpg` is a crop of I6:J6 at 300 DPI, Excel on the left and office2pdf
before the fix on the right.
