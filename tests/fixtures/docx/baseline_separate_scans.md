# Baseline JPEG with separate scans

This authored DOCX places a single 307.2 pt square at (72, 72) pt on a
Letter page. It contains no text. The image is a 640 × 640 RGB grid with
64 px tiles. For each pixel, set all channels to
`[48, 120, 184, 232][(x // 64 + 3 * (y // 64)) % 4]`.

Save the RGB grid as a binary PPM and encode it with libjpeg-turbo 3.2.0.

```sh
printf '0;\n1;\n2;\n' > scans
cjpeg -quality 95 -sample 2x2 -scans scans pattern.ppm > baseline-separate-scans.jpg
djpeg -verbose baseline-separate-scans.jpg > reference.ppm
```

The baseline frame has separate Y, Cb and Cr scans. Each chroma plane
has half as many rows as luma. Seven independent RGB samples from
`reference.ppm` pin the colors in `crates/office2pdf/tests/progressive_jpeg.rs`
(#2241). The Word reference shows four gray tones throughout the grid.
