# libjpeg-turbo

The DOCX picture path in [docx_image_assets.rs](../crates/office2pdf/src/parser/docx_image_assets.rs)
retains JPEG compression for supported images. The renderer can embed the
codestream in a PDF, so metadata in the source file can travel with it.

- [Marker processing](https://github.com/libjpeg-turbo/libjpeg-turbo/blob/42ce7a753fa39c9e754654a048f5c0f3ffe36790/src/jdmarker.c#L615-L647)
  distinguishes the fixed JFIF header from its thumbnail. Keep the density,
  set the thumbnail dimensions to zero and omit its pixels.
- The [Adobe APP14 transform](https://github.com/libjpeg-turbo/libjpeg-turbo/blob/42ce7a753fa39c9e754654a048f5c0f3ffe36790/src/jdmarker.c#L690-L702)
  helps the decoder interpret the color components.
- [Scan data](https://github.com/libjpeg-turbo/libjpeg-turbo/blob/42ce7a753fa39c9e754654a048f5c0f3ffe36790/src/jdhuff.c#L315-L345)
  can contain a stuffed FF byte. Keep stuffed bytes and restart markers, then
  resume segment filtering at the next marker. A [start of scan](https://github.com/libjpeg-turbo/libjpeg-turbo/blob/42ce7a753fa39c9e754654a048f5c0f3ffe36790/src/jdmarker.c#L1036-L1045)
  can occur many times before the end of the first image.

The regression test inserts application data into an authored progressive
JPEG from [the DOCX fixture](../tests/fixtures/docx/progressive_dc_tables.docx)
and checks the complete retained stream against the original.
