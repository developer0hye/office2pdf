# DrawingML preset definitions

Unmodified `tools/data/presetShapeDefinitions.xml` from
[sverrejb/docxide-pdf](https://github.com/sverrejb/docxide-pdf/blob/1bb140b662a69f8786015c1b532d37d6084d0934/tools/data/presetShapeDefinitions.xml)
(revision `1bb140b662a69f8786015c1b532d37d6084d0934`), identified there as ECMA-376 Annex D.
The upstream Apache-2.0 license is retained in `LICENSE`.

`pptx_preset_geometry.rs` evaluates these definitions with the guide and path evaluator
of custom geometries. Slides, and the diagrams that Word documents carry as drawings, use
them for every preset that `prst_to_shape_kind` does not draw itself, for the place of the
text in a preset, and for pictures cut to one. The paths keep their own fill (`none`,
`lighten`, `darken`, ...) and `stroke`.

Eight of the built-in `+-` formulas have a fourth operand, which is zero; the evaluator
accepts it. The vendored XML stays unchanged.
