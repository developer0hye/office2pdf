# Fixed line heights in PowerPoint

## Measurements and units

- [DrawingML `spcPts`](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.drawing.spacingpoints?view=openxml-3.0.1)
  specifies hundredths of a point. `extract_pptx_line_spacing_pts` in
  `parser/pptx_text.rs` preserves the height as `LineSpacing::Exact`.
  The unit alone does not determine the baseline.
- [#2988](https://github.com/developer0hye/office2pdf/issues/2988) reports
  PowerPoint for Mac 16.118.1 probes at 18, 30 and 36pt. For a line of height
  H above the natural 1.2em, the baseline is 0.75 H below the line top.
  Otherwise it is the larger of 0.75 H and H minus the natural descent.
  With 36pt Arial, heights of 16, 24, 36, 43, 48 and 80pt give offsets of
  12, 18, 27.9, 35.1, 36 and 60pt.
- In `render/typst_gen_text.rs`, layout uses a rounded seat while
  `powerpoint_baseline_snap` needs the unrounded value to round a position
  within the text box. Only percentage spacing rounds to a whole percent.

## Independent comparisons

- [Bloomcast](https://github.com/duongbinh2k1/bloomcast/blob/1efbbb449ba46ea1d9da1533affb2000bb22685c/crates/typst/src/slides/text.rs#L294-L315)
  keeps the descent for point spacing. This misses both extremes in #2988.
  [office-pdf](https://github.com/jophoz/office-pdf/blob/1814c4aa56762e4a4d2546ff18a14181e46453ca/docs/MEASUREMENTS.md#L1396-L1400)
  found the same lower bound on reduced percentage lines, a separate rule.
  [ooxml-pages](https://github.com/Kai-Jungsthoefel/ooxml-pages/blob/18c0f10ac27a29efe5c067ea3f7eddb7d1c31db2/src/pptx/text.ts#L509-L512)
  sets CSS line height from the point value or a proportional factor.
- The [one-factor probe](../scripts/probes/issue-2988-exact-line-spacing.json)
  changes the height for three 36pt labels in Liberation Sans, Carlito and
  DejaVu Sans. LibreOffice Impress 24.2.7.2 on Linux gives all three a
  16.81pt offset at 24pt and 72.79pt at 80pt. The PowerPoint rule predicts
  18pt and 60pt. This fixture has no native PowerPoint export.

## Hard breaks between runs of different sizes

- A [DrawingML break](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.drawing.break?view=openxml-3.0.1)
  starts a new line within the paragraph. Its [line spacing](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.drawing.linespacing?view=openxml-3.0.1)
  still applies. [#1252](https://github.com/developer0hye/office2pdf/issues/1252)
  measured per-line rounding without explicit spacing.
- In the [mixed-size probe](../scripts/probes/issue-3168-mixed-breaks.json)
  at 18pt spacing, Impress places the 18/12pt pair at 14.38 and 33.57pt
  below the top of the box. Reversing sizes gives 15.57 and 32.38pt.
  Separate paragraphs with the same spacing and no gap give identical
  positions in Impress. No native export is available for this probe.
- In `powerpoint_hard_break_stack_settings`, keep the height in points.
  Each measured line uses its own maximum size and the paragraph's font
  metrics for the #2988 baseline. Both pairs then land at 14 and 32pt.
  Scaling the box by the smaller size loses 6pt of height (#3168).
