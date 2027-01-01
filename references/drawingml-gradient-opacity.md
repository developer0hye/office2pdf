# DrawingML gradient opacity

## Source and measurements

- Each [gradient stop](https://ooxml.info/docs/20/20.1/20.1.8/20.1.8.36/)
  pairs a position with a colour. The colour's
  [alpha](https://ooxml.info/docs/20/20.1/20.1.2/20.1.2.3/20.1.2.3.1/)
  sets opacity independently of RGB. Position and alpha both use
  [positive fixed percentages](https://ooxml.info/docs/20/20.1/20.1.10/20.1.10.45/).
  For example, `20000` and `20%` mean 0.2.
- [PowerPoint 16.118 on Mac](https://github.com/developer0hye/office2pdf/issues/3069)
  shows an even fade on top of the two-colour RGB curve measured in
  [#3064](https://github.com/developer0hye/office2pdf/issues/3064).
  This differs from the [office-pdf measurements](https://github.com/jophoz/office-pdf/blob/1814c4aa56762e4a4d2546ff18a14181e46453ca/docs/MEASUREMENTS.md#L1519-L1551).
  Compare with an opaque control of the same colours to separate the effects.
- LibreOffice 24.2 on Linux confirms single-colour fades across contrasting
  backgrounds. Its orange-to-purple midpoint differs even on the opaque control.

## Implementation and checks

- [Apache POI](https://github.com/apache/poi/blob/b36e5ca5a48c0da083183ebb931dfce62879a7c6/poi/src/main/java/org/apache/poi/sl/draw/DrawPaint.java#L607-L611)
  transforms each stop's colour and
  [multiplies opacity factors](https://github.com/apache/poi/blob/b36e5ca5a48c0da083183ebb931dfce62879a7c6/poi/src/main/java/org/apache/poi/sl/draw/DrawPaint.java#L441-L447).
  Preserve the stop's own opacity until the fill reference mask is known.
  Apply the mask once and round to a byte at output.
- [ibis-office](https://github.com/ibisjp/ibis-office/blob/b500bf0f3edf6ca5e1cce17b603d0b1b34077f3b/crates/ibis-office-render/src/gradient.rs#L35-L68)
  interpolates alpha linearly even when RGB follows a curve. Its
  [uniform alpha test](https://github.com/ibisjp/ibis-office/blob/b500bf0f3edf6ca5e1cce17b603d0b1b34077f3b/crates/ibis-office-app/src/tests/pptx/k0265_master_bg_alpha.rs#L488-L520)
  compares the centre and corners to detect double painting.
- [The probe](../scripts/probes/issue-3069-stop-opacity.json) varies the
  final stop of the violet stripe. The other two stripes test a clear start
  and a uniform half-opacity fill over two different colours.
