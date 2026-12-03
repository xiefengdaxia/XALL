# XALL

**English** | [简体中文](README.md)

Four .NET document libraries, developed and tested from scratch, sharing one style and one set of constraints.

| Solution | What it does | Dependency | Targets | Tests |
|---|---|---|---|---|
| [XSlide](XSlide/) | PPTX template engine: text / tables / pictures / hyperlinks / embedded OLE attachments / slide repeat / table pagination | DocumentFormat.OpenXml | net452 / netstandard2.0 | 18 |
| [XWord](XWord/) | DOCX template engine: text / conditions / lists / tables / per-row pictures / colored text / hyperlinks / headers & footers | DocumentFormat.OpenXml | net452 / netstandard2.0 | 24 |
| [XExcel](XExcel/) | XLSX template engine: cells / row loops / conditions / typed numbers and dates / formula ranges / merged cells / multiple sheets | DocumentFormat.OpenXml | net452 / netstandard2.0 | 22 |
| [XPdf](XPdf/) | **Word template → PDF**: fill a docx with XWord, lay it out as PDF with XPdf (CJK subsetting, PNG/JPEG, compression) | OpenXml | net452 / netstandard2.0 | 12 |

Shared conventions:

- **MIT** licensed, with **no Office / COM / Interop dependency at runtime**;
- the template *is* the final layout: we only perform XML-level surgery on the Open XML package or emit PDF objects, never re-flow the design;
- `net452` is a hard baseline (.NET Framework 4.5.2 can reference it directly), with `netstandard2.0` alongside;
- every library ships `samples/` (runs and produces real files, covering all features) and `tests/` (plain console test runners, no xUnit dependency);
- source is pinned to `LangVersion` 7.3.

## What each library is for

**XSlide** — turns a finished deck into a template: `{{tag}}` text, table row loops, whole-slide repeat,
table pagination, picture placeholders, shape hyperlinks, real OLE attachments.
Built for weekly/monthly reports and business reviews generated in batches.
[README](XSlide/README.en.md) · [Sample](XSlide/samples/README.en.md)

**XWord** — docx template engine: text split across runs, nested keys, format strings, table row loops,
per-row pictures, inline `{{if}}` and block-level `@if`, scalar lists, colored text, hyperlinks,
headers/footers, Stream APIs. Built for contracts, acceptance forms, reports and notices.
[README](XWord/README.en.md) · [Sample](XWord/samples/README.en.md)

**XExcel** — xlsx template engine: cell fill, row loops, numbers/dates written as real cell types (SUM-able),
cell-level conditions and row-level `@if`, `$=` formula ranges, merged cells that follow copied rows,
multiple worksheets. Built for ledgers, statements and roll-ups.
[README](XExcel/README.en.md) · [Sample](XExcel/samples/README.en.md)

**XPdf** — two paths: Word template → docx → PDF, or typeset directly with `PdfDocument`.
Supports CJK TrueType subsetting, PNG/JPEG, bold/italic/color, headers and footers, Flate compression.
Built for generating searchable Chinese PDF reports in batches.
[README](XPdf/README.en.md) · [Sample](XPdf/samples/README.en.md)

## Screenshots

| XSlide (business review deck) | XWord (acceptance report) | XExcel (sales ledger) | XPdf (PDF report) |
|---|---|---|---|
| ![](docs/images/xslide.png) | ![](docs/images/xword.png) | ![](docs/images/xexcel.png) | ![](docs/images/xpdf.png) |
| ![](XSlide/docs/images/attachment.png) | ![](XWord/docs/images/photos.png) | ![](XExcel/docs/images/dashboard.png) | ![](XPdf/docs/images/direct.png) |
| Attachment slide (3 OLE objects) | Per-row pictures and signature | Operations dashboard | Direct typesetting |

Screenshots are produced by `scripts/make-screenshots.ps1` (Office COM + PyMuPDF, an author-side one-off script).

## Build and test

**Solution-wide (recommended)**:

```powershell
cd D:\develop\XALL
dotnet build XALL.sln -v q
```

Per library:

```powershell
cd XSlide;  dotnet build XSlide.sln -v q;  & "tests\XSlide.Tests\bin\Debug\net452\XSlide.Tests.exe"
cd XWord;   dotnet build XWord.sln -v q;   & "tests\XWord.Tests\bin\Debug\net452\XWord.Tests.exe"
cd XExcel;  dotnet build XExcel.sln -v q;  & "tests\XExcel.Tests\bin\Debug\net452\XExcel.Tests.exe"
cd XPdf;    dotnet build XPdf.sln -v q;    & "tests\XPdf.Tests\bin\Debug\net452\XPdf.Tests.exe"
```

## Samples

```powershell
& "XSlide\samples\XSlide.Samples\bin\Debug\net452\XSlide.Samples.exe"
& "XWord\samples\XWord.Samples\bin\Debug\net452\XWord.Samples.exe"
& "XExcel\samples\XExcel.Samples\bin\Debug\net452\XExcel.Samples.exe"
& "XPdf\samples\XPdf.Samples\bin\Debug\net452\XPdf.Samples.exe"
```

All four samples are realistic business scenarios and exercise every feature of their library:

- **XSlide**: a 10-slide "2026 Annual Business Review" — cover, KPIs, a table spilling over two slides, product page, three repeated month slides, three OLE attachments with real file-type icons, hyperlinks;
- **XWord**: a 3-page "Project Service Acceptance Report" — cover info table, headers/footers, styled detail table, per-row site photos, conditional blocks, colored text and hyperlinks;
- **XExcel**: a "Sales & Expense Ledger" — merged title, header styling, typed numbers/dates, row-level and cell-level conditions, `SUM` formula ranges, three worksheets;
- **XPdf**: the same Word template converted to PDF, plus a PDF typeset directly with `PdfDocument` (colored headings, tables, PNG chart, headers/footers, compression, font subsetting).

Output lands in each library's `samples/output/` and opens directly in Office or any PDF viewer.

## Known gaps

See [`docs/mini-software-gap.md`](docs/mini-software-gap.md) for the gap analysis against mini-software
(MiniExcel / MiniWord / MiniPdf), and [`HANDOFF.md`](HANDOFF.md) for handover notes.

## License

MIT — see the `LICENSE` file under each solution.
