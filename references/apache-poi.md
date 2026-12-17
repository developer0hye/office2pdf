# Apache POI

- **URL:** https://github.com/apache/poi
- **Stars:** ~4k
- **Language:** Java
- **License:** Apache-2.0

## What it does

Java OOXML implementation for Word, Excel, and PowerPoint.

## Why relevant

- `XSLFTableRow#getHeight()` and `setHeight()` map directly to `CTTableRow.h`.
- Useful as a control sample: it exposes PPTX row height as raw OOXML data, not a rendered layout result.
- Confirms that object-model libraries generally do not resolve PowerPoint's final table reflow for us.
- `IndexedColors` uses zero-based palette slots and documents that a modified
  XLSX palette supplies the complete table instead of adding to defaults.
- [XSLFTheme.getCTColor](https://github.com/apache/poi/blob/b36e5ca5a48c0da083183ebb931dfce62879a7c6/poi-ooxml/src/main/java/org/apache/poi/xslf/usermodel/XSLFTheme.java#L82-L86)
  looks up slots through `themeElements/clrScheme`. The Open XML SDK also
  separates [theme elements](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.drawing.themeelements)
  from [alternative palettes](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.drawing.extracolorschemelist).
  PowerPoint 16.115.3 rendered the #2508 slide identically with zero, two
  and 108 alternatives.

## Key files to study

- `poi-ooxml/src/main/java/org/apache/poi/xslf/usermodel/XSLFTableRow.java`
- `poi-ooxml/src/main/java/org/apache/poi/xslf/usermodel/XSLFTableCell.java`
- `poi/src/main/java/org/apache/poi/ss/usermodel/IndexedColors.java`

## When to consult

- Verifying how another mature OOXML library exposes PPTX table row/cell properties
- Cross-checking whether a behavior comes from raw XML vs. actual renderer layout
