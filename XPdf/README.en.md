# XPdf

**English** | [简体中文](README.md)

> **Word template → PDF**: fill a docx template with [XWord](../XWord/), then let XPdf lay it out as PDF.
> No Office calls, no iText/PDFSharp — PDF objects, image decoding and font subsetting are all implemented here.

![Sample](docs/images/report.png)

Targets: `net452` (.NET Framework 4.5.2) and `netstandard2.0`.

## What this library is for

- **Good at**: turning existing Word templates into searchable Chinese PDFs in batches; or drawing simple reports (headings/paragraphs/tables/pictures/headers/footers) in code.
- **Not for**: pixel-perfect Word layout reproduction, converting xlsx/pptx, or PDF encryption/signing/PDF-A.
- Two paths: `DocxToPdf` (docx → pdf) and `PdfDocument` (programmatic layout) — they can be mixed.

## Install

```bash
dotnet add package XPdf
```

## Quick start

```csharp
using XAll.XPdf;
using XAll.XWord;

// 1. Word template + data
var docx = WordTemplate.Render(File.ReadAllBytes("template.docx"), new
{
    Title = "2026 Service Report",
    Items = new[] { new { Name = "East", Qty = 120 } }
});

// 2. docx → pdf (CJK needs an embedded TrueType font; subsetting is on by default)
var font = TrueTypePdfFont.FromFile(@"C:\Windows\Fonts\simhei.ttf");
var pdf = DocxToPdf.Convert(docx, font);
File.WriteAllBytes("report.pdf", pdf);
```

## Supported docx content

| Content | Notes |
|---|---|
| Paragraphs | Font size, alignment (left/center/right), space after, word wrap, page breaks |
| Heading styles | `Heading1/2/3` map to 20/16/13pt |
| Text styling | Bold, italic, underline, color |
| Tables | Bold header row + data rows, word wrap, page splitting |
| Pictures | Inline pictures (`w:drawing`) sized from `wp:extent`; PNG / JPEG |
| CJK | TrueType embedding (Identity-H + ToUnicode) with glyph subsetting |
| Headers/footers | Text and page numbers |
| Page breaks | `w:br w:type="page"` |

## Typesetting directly with PdfDocument

```csharp
var doc = new PdfDocument();
doc.Compress = true;
doc.Font = TrueTypePdfFont.FromFile(@"C:\Windows\Fonts\simhei.ttf");

doc.HeaderLeft = "XALL · Quarterly report";
doc.FooterRight = "Page {page} of {pages}";

doc.Heading("1. Key metrics", 1);
doc.Paragraph("Revenue: 161,149K", 12, new PdfTextStyle(true, false, 0x1F3864));
doc.Paragraph("Up 18.6% year over year", 10.5, new PdfTextStyle(false, true, 0x595959));
doc.Table(headers, rows, widths);
doc.Image(pngBytes, 300, 180, PdfImageFit.Contain);
doc.Save("direct.pdf");
```

| Feature | Notes |
|---|---|
| `PdfTextStyle` | `Bold` / `Italic` / `Underline` / `Color` (0xRRGGBB) |
| Headers/footers | `HeaderLeft/Center/Right`, `FooterLeft/Center/Right`, with `{page}` / `{pages}` placeholders |
| Pictures | JPEG passed through; PNG decoded and Flate-compressed; `Stretch` / `Contain` / `Cover` |
| Compression | `Compress = true`: content streams and font streams use FlateDecode |
| Fonts | Standard Helvetica (bold/italic variants) or TrueType (subset, on by default) |

## Known limitations

- Streaming approximation only: text boxes, floating objects, columns, TOC, footnotes and SmartArt are not reproduced.
- Bullets/numbering are not rendered (output as plain paragraphs); merged table cells and cell shading are not reproduced.
- TrueType bold/italic are synthesized (stroke thickening, matrix skew), not real glyph variants.
- Headers/footers support a single line of text only — no pictures or tables.

## Sample

```powershell
dotnet build XPdf.sln -v q
& "samples\XPdf.Samples\bin\Debug\net452\XPdf.Samples.exe"
```

Output: `samples/output/template.docx`, `report.docx`, `report.pdf` (Word template path) and
`direct.pdf` (direct typesetting, with a PNG chart). The sample prints the features covered by both paths.

![Direct typesetting](docs/images/direct.png)

Full scenario, both paths and the output list: [`samples/README.md`](samples/README.md) (Chinese).

> Measured: embedding all of simhei costs about 9.7 MB; with subsetting the same report is about 100 KB.

## Tests

```powershell
dotnet build XPdf.sln
& "tests\XPdf.Tests\bin\Debug\net452\XPdf.Tests.exe"
```

12 checks: PDF header/xref, wrapping and pagination, tables, JPEG, CJK TTF, docx→pdf, PNG, compression,
bold/italic/color/underline, headers/footers, proportional image scaling, font subsetting.

## License

MIT
