# docx4j

- **URL:** https://github.com/plutext/docx4j
- **Language:** Java
- **License:** Apache 2.0

## What it does

JAXB-based Java library for Word, PowerPoint, and Excel OOXML files. Supports DOCX-to-PDF via XSL-FO (Apache FOP).

## Why relevant

- The Word object model covers styles, numbering, sections, headers, footers, tables and images.
- The [docx4j-export-fo](https://github.com/plutext/docx4j/tree/0eec2587ab38db5265ce66c12423849c1bea2c60/docx4j-export-fo) module maps the parsed document to a layout format for PDF rendering.
- Style resolution, numbering inheritance, and section property handling are directly applicable.

## Key files to study

- `org.docx4j.model.structure` — Document structure model
- `org.docx4j.convert.out.fo` — DOCX → XSL-FO conversion (analogous to our Typst codegen)
- `org.docx4j.wml` — Word Markup Language type definitions

## When to consult

- Debugging style resolution or numbering inheritance issues in DOCX parser
- Understanding complex table, section, or header/footer OOXML structures

## Block controls in Word text boxes (#3178)

The Open XML SDK lists block content controls under
[TextBoxContent](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.textboxcontent?view=openxml-3.0.1).
[SdtContentBlock](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.sdtcontentblock?view=openxml-3.0.1)
can itself contain paragraphs, tables and further block controls.

In docx4j, [CTTxbxContent](https://github.com/plutext/docx4j/blob/0eec2587ab38db5265ce66c12423849c1bea2c60/docx4j-openxml-objects/src/main/java/org/docx4j/wml/CTTxbxContent.java#L70-L82)
and [SdtContentBlock](https://github.com/plutext/docx4j/blob/0eec2587ab38db5265ce66c12423849c1bea2c60/docx4j-openxml-objects/src/main/java/org/docx4j/wml/SdtContentBlock.java#L74-L104)
keep these elements in order. [TraversalUtil](https://github.com/plutext/docx4j/blob/0eec2587ab38db5265ce66c12423849c1bea2c60/docx4j-core/src/main/java/org/docx4j/TraversalUtil.java#L370-L374)
visits the control's stored content. In office2pdf, the body and grouped text boxes
share this traversal rule so later paragraphs consume their own pagination settings.
