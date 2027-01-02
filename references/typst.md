# typst

- **URL:** https://github.com/typst/typst
- **Language:** Rust
- **License:** Apache 2.0

## What it does

Markup-based typesetting system. Compiles `.typ` source to PDF/PNG/SVG/HTML. Embeddable as a Rust library.

## Why relevant

- **Our backend** — office2pdf generates Typst markup and compiles it.
- `crates/typst-library/` defines all available Typst elements and their parameters — the definitive reference for what markup we should generate.
- Understanding the layout engine, `World` trait, and compilation pipeline is essential for performance tuning.

## Key areas to study

- `crates/typst-library/src/layout/` — Page, grid, columns
- `crates/typst-library/src/model/` — Table, paragraph, heading
- `crates/typst-library/src/text/` — Text, fonts, decoration
- `crates/typst-library/src/math/` — Math equation support
- `crates/typst/src/lib.rs` — Compilation pipeline (`compile` and `compile_impl`)

## When to consult

- Improving Typst codegen quality or discovering new Typst features
- Debugging layout issues in generated PDFs
- Optimizing compilation performance

## Automatic Word cell borders

- Typst 0.15.1 [grid line layout](https://github.com/typst/typst/blob/v0.15.1/crates/typst-layout/src/grid/layouter.rs) retains zero-width vertical lines over resolved rows, merges, split rows and page fragments. Replace private lines after layout to avoid guessed paragraph-height border extents.
- Private identifiers use linear RGB: [color equality](https://github.com/typst/typst/blob/v0.15.1/crates/typst-library/src/visualize/color.rs) quantizes RGB/luma to 8 bits, which would merge neighbouring row segments despite different border paints. Linear RGB compares binary-exact components.
- [PDF table tagging](https://github.com/typst/typst/blob/v0.15.1/crates/typst-pdf/src/tags/context/table.rs) reads `CellGrid` fills for `/BackgroundColor` and `CellGrid::vlines` for `/Border*` tags; the line approach preserves cell fills on stock registry Typst while zero-width marker vlines remain in `CellGrid::vlines` (a rejected fill prototype needed [typst#8955](https://github.com/typst/typst/issues/8955)).

## Flow page-break rules (`typst-layout` 0.15.1, `flow/distribute.rs`)

- [`MOVE_RULE`](https://github.com/typst/typst/blob/v0.15.1/crates/typst-layout/src/rules.rs#L716-L718) selects a single layouter. [`layout_move`](https://github.com/typst/typst/blob/v0.15.1/crates/typst-layout/src/transforms.rs#L15-L27) translates a single frame even when the offset is zero.
- [Block layout](https://github.com/typst/typst/blob/v0.15.1/crates/typst-layout/src/flow/block.rs#L123-L230) passes multiple regions to a breakable body and applies insets to each resulting frame. Signed horizontal insets adjust both edges of a continuous section without suppressing page breaks (#3183).
- `#v` is relative spacing: `rel()` only subtracts it from the region and never checks fit, so spacing cut off at a region's end carries nothing over.
- A breakable block moves whole to the next region when the region is already full, or when its first frame is empty and its spill holds a non-empty frame; spacing alone makes neither.
- An unbreakable block (`single()`) that does not fit finishes the region and moves whole; where `may_progress()` is false, as in a fresh page or a fixed box, it overflows in place. An empty paragraph's blocks are unbreakable for that reason (#2253).
- A tag, such as `#metadata(none) <label>`, waits in `work.tags` until the next frame or placed item lands, so a section label written before a block that moves to the next region lands there with it, at the body top (#2254).
- Weak spacing with no frame before it in the region is dropped, so a block's `above` vanishes where the block opens a page. A strong `v` as the block's first content, from a `context` that reads such a label before the block, puts it back only there, and the layout settles in two passes (#2255).
