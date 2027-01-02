# Table-style line spacing

Public synthetic case15 from [docxide-pdf](https://github.com/sverrejb/docxide-pdf/tree/1bb140b662a69f8786015c1b532d37d6084d0934/tests/fixtures/cases/case15), Apache-2.0. No internal document or font files are submitted.

## Original report

`compare.jpg` retains the native Word reference on the left and main `8acc920a2088a9e1c38f3385c23f537ba49f7449` on the right. Both panels show page 1 of 1 at 150 DPI.

- Source SHA256: `b5b9db400d391d466e54164c0a044cd46ab040fd4459cce66accc6c5632dbad1`
- Reference SHA256: `cf483f616c2e17713274d2202373dc420e3cc8c78dcb485f399a498d66ac09da`. The PDF Creator field identifies Microsoft Word without a version. Source-aware integrity passed.
- Output SHA256: `699990feae006dc0392386cc2ffac56f5fc28013b43c9fbe8432132c248897d4`
- Baseline converter SHA256: `41159e2a1cf26f2a90800089c6fb87e64c417db31269ac939aed3e18048f8d2b`

Reproduce with the pinned public input/reference and a CLI built from the baseline using `cargo build --locked --profile ci -p office2pdf-cli`. Run the baseline executable as `/path/to/baseline/office2pdf input.docx -o output.pdf`, `python3 scripts/check_gt_integrity.py reference.pdf --source input.docx --json`, `python3 scripts/compare_layout.py reference.pdf output.pdf --json --audit --fine-shift 0.5`, and `python3 scripts/compare_text_layer.py reference.pdf output.pdf --json`.

The original report measured 23.2934 pt of baseline drift and a 2.4219 pt pitch error. Both fixed 36 pt rows kept their heights. Extraction reordered vertically aligned labels (#2149).

## Line spacing fix

The three individual images use the same Word PDF, main `325249a14aedc25902303602aa34c49b99fe4586` and the corrected build on Linux. The `ci` profile uses Carlito in place of Calibri here. All images retain 1275 × 1650 pixels per panel, rendered at 150 DPI with pdftoppm and saved as metadata-stripped progressive JPEG at quality 86.

| PDF | SHA256 |
| --- | --- |
| Before | `5af66d8464cce754f556914f444b610b9c19d79326f37a3474167973fa4c8e99` |
| After | `26f59e65d42c155df8d293eb200cfec30d7e368e247b0caf16b723a374f0938b` |

`TableGrid` requests 240 units per line over a 276-unit document default. The first table now advances by 13.928 pt instead of 15.942 pt. The last baseline changes from 26.063 pt below Word to 0.121 pt above it. All 25 lines match within 0.346 pt vertically and all 493 normalized characters match in order.

**Model vision findings.** I inspected the full pages, both 150 DPI differences, 24 before and 20 after crops and the final JPEGs. The blue captions and the red and blue rules now line up vertically. The merged cells keep their open interior edges. Both fixed rows retain their 36 pt heights and distinct top, center and bottom alignments. No text is clipped. The grids remain about one cell margin to the right (#2148). Minor face and stroke differences remain under #1874.

`layout-audit.json` records 46 horizontal shifts over 5 pt among the 51 matched text instances. The strict render report links 180 table clusters to #2148 and 34 caption clusters to #1874. Reproduce the render comparison with `python3 scripts/compare_render.py reference.pdf output.pdf --page 1 --dpi 150 --fine-shift 0.5 --artifacts-dir images --cluster-report clusters.json`. Review the new crops before assigning dispositions.
