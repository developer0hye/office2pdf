# zune-image

Source: https://github.com/etemesi254/zune-image

Used through `image` and Typst for embedded JPEG decoding.

The workspace locks crates.io [zune-jpeg 0.5.19](https://github.com/etemesi254/zune-image/tree/d07c56c64fc5ba3799d2f2f1a53ffa9050eaba95/crates/zune-jpeg)
and `zune-core` 0.5.6. Downstream builds resolve their own compatible
versions. A former workspace-only `dev` patch hid those differences (#2220).

- `zune-core` 0.5.2 made the no-op log macros break 0.5.15's trailing `warn!`
  (#816, upstream #423); 0.5.3 fixed that.
- Upstream commit `2e540da3cbf060d7dc34694657a0b74ddbf10cd6` corrects
  non-interleaved progressive DC Huffman-table selection from division to
  modulo. The division arrived on `dev` in `96b4dbfd` and reached us through
  the snapshot (#2114). The 0.5.19 release includes the correction.
- [Upstream #419](https://github.com/etemesi254/zune-image/issues/419) exposed
  green stripes in baseline JPEGs with separate component scans. Version
  0.5.19 includes [the scan height fix](https://github.com/etemesi254/zune-image/commit/0346b875169ed528e206441c97899d99002e17ca).
  The authored [4:2:0 grid](../tests/fixtures/docx/baseline_separate_scans.md)
  reproduces the failure on 0.5.15 (#2241).

Regression coverage: https://github.com/etemesi254/zune-image/pull/489

Three authored grids exercise DC selectors 1–3 and progressive AC refinement.
Sampled RGB expectations come from independent libjpeg-turbo exports, allowing
two channel levels for integer-IDCT rounding. The same images are embedded in
`tests/fixtures/docx/progressive_dc_tables.docx`; no corpus image is redistributed.
