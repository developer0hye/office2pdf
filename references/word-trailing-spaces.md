# Trailing spaces in Word

[docxide-pdf](https://github.com/sverrejb/docxide-pdf/blob/1bb140b662a69f8786015c1b532d37d6084d0934/src/pdf/layout.rs#L2051-L2066)
defers the width of spaces at a run boundary. Its
[tab handling](https://github.com/sverrejb/docxide-pdf/blob/1bb140b662a69f8786015c1b532d37d6084d0934/src/pdf/layout.rs#L2635-L2648)
also carries those spaces forward to the next stop.

[Typst 0.15.1](https://github.com/typst/typst/blob/v0.15.1/crates/typst-layout/src/inline/linebreak.rs#L78-L118)
trims whitespace for an ordinary soft wrap. At a mandatory break it trims
break characters. Our code-mode strings for consecutive spaces can then
add width at a paragraph end or hard break (#2447, #2953).

Word for Mac 16.118.1 leaves final spaces out of the alignment of the
centred and right-aligned lines in [#2953](https://github.com/developer0hye/office2pdf/issues/2953).
In the Word PDF for [#2447](https://github.com/developer0hye/office2pdf/issues/2447)
the final word fits even with three spaces in a separate bold italic run.

The compatibility switches
[wrapTrailSpaces](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.wraptrailspaces)
and [ulTrailSpace](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.underlinetrailingspaces)
govern wrapping and underlining. Without either, omit the terminal ASCII
space suffix from layout, keeping the original runs available to callers.
Preserve a line made entirely of spaces so its mark still supplies height.
