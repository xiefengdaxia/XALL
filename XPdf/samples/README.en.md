# XPdf sample: two PDF pipelines

One sample demonstrates both usages: **Word template → docx → PDF**, and **typesetting directly with `PdfDocument`**.

![docx → pdf](../docs/images/report.png)

## Path 1: Word template → PDF

```
template.docx  --XWord fill-->  report.docx  --XPdf-->  report.pdf
```

The template is `output/template.docx` (built at runtime) and contains:

- title, reporting period, author;
- an inline `{{if IsVIP}}` condition;
- a regional revenue table (row loop + total);
- a `{{Photo}}` site photo (PNG);
- footer text and a page number.

The converted PDF supports paragraphs/headings/tables, bold and italic, colors, embedded images,
headers/footers, page numbers, Flate compression and TrueType glyph subsetting.

> Measured: embedding all of simhei is about 9.7 MB; with subsetting the same report is about 100 KB.

## Path 2: direct typesetting

![Direct typesetting](../docs/images/direct.png)

```csharp
var doc = new PdfDocument();
doc.Compress = true;
doc.Font = TrueTypePdfFont.FromFile(@"C:\Windows\Fonts\simhei.ttf");
doc.HeaderLeft = "XALL · 2026 Annual Business Review";
doc.FooterRight = "Page {page} of {pages}";

doc.Heading("1. Key metrics", 1);
doc.Paragraph("Revenue: 161,149K", 12, new PdfTextStyle(true, false, 0x1F3864));
doc.Table(headers, rows, widths);
doc.Image(pngBytes, 300, 180, PdfImageFit.Contain);
doc.Save("direct.pdf");
```

Covered: `PdfTextStyle` (bold/italic/color/underline), three-part headers and footers, `{page}/{pages}`,
PNG/JPEG, `Stretch/Contain/Cover`, content and font stream compression, TrueType subsetting.

## Run

```powershell
dotnet build XPdf.Samples.csproj
& "bin\Debug\net452\XPdf.Samples.exe"
```

Output:

```
output/
  template.docx   # Word template
  report.docx     # docx filled by XWord
  report.pdf      # docx → pdf
  direct.pdf      # typeset directly with PdfDocument
  photo.png       # site photo generated at runtime
  chart.png       # trend chart generated at runtime
```
