# Workspace API documentation

The library and CLI are separate packages with targets named `office2pdf`.
Both generated `doc/office2pdf/index.html` during a workspace build. The
CLI page could replace the library's conversion API.

- [Cargo's duplicate artifact tracker](https://github.com/rust-lang/cargo/issues/6313)
  covers rustdoc output shared by crates with the same name.
- [Cargo target selection](https://doc.rust-lang.org/cargo/commands/cargo-doc.html#target-selection)
  lets the CLI opt out of default documentation with `doc = false`.
  An explicit `--bin office2pdf` still selects it. Use a separate
  `--target-dir` to keep both indexes.
- [Rustdoc's link lints](https://doc.rust-lang.org/rustdoc/lints.html)
  distinguish unresolved links from links to private items. Link the
  page-count field to the enum variant and describe internal measurement
  details in prose so the public documentation is self-contained.
