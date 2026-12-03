# XSlide

**English** | [简体中文](README.md)

> PowerPoint (pptx) template engine for .NET — **no Office / COM / Interop dependency**, runs on Windows, Linux and macOS.
> Targets: `net452` (.NET Framework 4.5.2) and `netstandard2.0`.

The approach follows MiniWord: the template *is* the final layout. We only perform XML surgery inside the
Open XML package, never re-flow the design — so styling is preserved 100% and rendering takes milliseconds.

## What this library is for

- **Good at**: freezing an approved deck layout (weekly/monthly reports, business reviews, client proposals) into a template and generating decks from data — on a server or Linux box, without Office installed.
- **Not for**: generating charts/SmartArt/animations from scratch, or acting as a PPT editor.
- The template is the final layout: we replace text, repeat table rows or whole slides, swap pictures, add links and attachments; everything else stays exactly as designed.

## Screenshots

| Cover (text / date / picture) | Table (rows repeated from data) | Slide repeat (one slide per record) |
|---|---|---|
| ![](docs/images/cover.png) | ![](docs/images/table.png) | ![](docs/images/repeat.png) |

## Install

```bash
dotnet add package XSlide
```

Or add `src/XSlide` to your solution and reference it directly.

## Quick start

```csharp
using XAll.XSlide;

var data = new
{
    Title = "2026 Annual Business Report",
    User = new { Name = "Jane Doe" },
    Amount = 1234567.89m,
    Date = new DateTime(2026, 12, 2),
    Items = new[]
    {
        new { Name = "East", Qty = 120 },
        new { Name = "South", Qty = 98 }
    },
    Photo = new XSlidePicture(@"logo.png")
};

SlideTemplate.SaveAsByTemplate("out.pptx", "template.pptx", data);
```

You can also get the bytes back and stream them straight to HTTP:

```csharp
byte[] pptx = SlideTemplate.Render(File.ReadAllBytes("template.pptx"), data);
```

## Template syntax

| Syntax | Effect |
|---|---|
| `{{Title}}` | Text replacement; works even when PowerPoint has split the tag across several runs |
| `{{User.Name}}` | Nested path; supports `IDictionary`, POCO and anonymous objects |
| `{{Amount:N2}}` | Any `IFormattable` format string |
| `{{Date:yyyy/MM/dd}}` | Date format (default `yyyy-MM-dd HH:mm:ss`) |
| `{{Items.Name}}` (inside a table) | Row loop: clones the row once per `Items` entry, keeping row/cell formatting |
| `{{Photo}}` (a shape containing only this tag) | Replaces the shape with a picture (same position, same size) |
| `{{Link}}` (a shape containing only this tag) | Turns the shape text into a hyperlink with `a:hlinkClick` (`XSlideHyperlink`) |
| `{{Attach}}` (a shape containing only this tag) | Replaces it with an embedded OLE attachment (`XSlideAttachment`, double-click to open) |

### Repeating slides from data

Slide 2 of the template is the "one record per slide" layout, containing `{{item.Name}}` and `{{item.Qty}}`:

```csharp
var options = new SlideRenderOptions
{
    RepeatSlideIndex = 2,   // 1-based
    RepeatKey = "items"     // key of the list in the data object
};

SlideTemplate.SaveAsByTemplate("out.pptx", "template.pptx", new
{
    Title = "Monthly report",
    items = new[] { new { Name = "Jan", Qty = 10 }, new { Name = "Feb", Qty = 20 } }
}, options);
```

Rendering clones the slide N times, fills each copy, then removes the template slide itself
(set `RemoveTemplateSlide = false` to keep it). When list elements are dictionaries/POCOs, their fields are
also flattened onto the root, so `{{Name}}` works too.

## Table pagination

When a table has more rows than fit on one slide, `RowsPerSlide` splits them into chunks and clones the slide
for each chunk, inserting the copies in place:

```csharp
var options = new SlideRenderOptions
{
    RowsPerSlide = 8   // at most 8 data rows per slide
};

SlideTemplate.SaveAsByTemplate("out.pptx", "template.pptx", new
{
    Items = rows   // 30 rows → 4 slides (8/8/8/6)
}, options);
```

- Header rows: fixed rows **above** the template row are cloned with each slide, so every slide keeps the header;
- no trailing blank slide when the row count divides evenly; a single slide is kept when everything fits (≤ `RowsPerSlide`);
- an empty list still keeps one slide (header only) instead of deleting the slide;
- limitation: only the **first** list table on a slide drives pagination; other list tables on the same slide are filled with the full data set.

## Value types

| Type | Behaviour |
|---|---|
| `string` / primitives | `ToString()` |
| `DateTime` | `yyyy-MM-dd HH:mm:ss` by default |
| `XSlidePicture` | Shape replaced by a picture (PNG/JPEG/GIF/BMP auto-detected) |
| `IEnumerable` (inside a table) | Row loop |
| `null` | Empty string |

## Embedded attachments (OLE)

```csharp
var csv = File.ReadAllBytes("detail.csv");
var data = new
{
    Attach  = new XSlideAttachment(csv, "detail.csv"),
    Attach2 = new XSlideAttachment(legacyXlsBytes, "old.xls") { ProgId = "Excel.Sheet.8" }
};
```

- Default `ProgId = "Package"`: wraps any file (CFB + `\x01CompObj` + `\x01Ole10Native`), and PowerPoint opens it with the locally associated program on double-click;
- a custom ProgId (e.g. `Excel.Sheet.8` / `Word.Document.8`) requires the payload to be an **OLE compound document** (.xls / .doc / .msg) and embeds it verbatim; pairing a zip-based file (.xlsx / .docx) with a custom ProgId throws `NotSupportedException`;
- attachments larger than ~28 MB throw `NotSupportedException` (only one FAT sector is written);
- the icon is a built-in generic PNG by default; pass `IconBytes` to supply your own (the sample uses the Windows Shell to fetch real file-type icons);
- the temporary path in `\x01Ole10Native` is "4-byte length (including the terminating NUL) + ANSI string" — the length must match the actual value;
- after the data comes a Unicode tail (temp path / display name / original path, lengths in characters); Explorer relies on it to extract the file;
- getting either of those wrong makes extracted files carry trailing bytes or garbled names (a ZIP will simply report "archive is corrupt").

## Known limitations

- **No layout engine**: fills only what exists in the template; does not create charts, SmartArt or animations.
- Picture replacement requires the shape text to contain **exactly one** `{{...}}` tag.
- **Picture placeholders must be fixed-size shapes** (in "Size and Position", turn off "Resize shape to fit text", or just draw a rectangle).
  PowerPoint text boxes default to "Resize shape to fit text", so on save the height collapses to one line (~22pt)
  and the replaced picture comes out as a thin strip. XSlide restores the height from the picture's aspect ratio
  when it detects `a:spAutoFit`, but the robust fix is to fix the height in the template or pass
  `XSlidePicture.Width / Height` explicitly.
- In table row loops, at most two different list prefixes are recognised per row (same as MiniWord).
- The template must be a pptx saved normally by PowerPoint; the minimal templates in the test project are only for unit tests.
- Cloning a slide copies its picture relationships; chart parts are not cloned yet.

## Tests

```bash
dotnet build XSlide.sln
& "tests\XSlide.Tests\bin\Debug\net452\XSlide.Tests.exe"
```

Coverage: text across runs, nested keys, formatting, POCO, table row loops, empty lists, picture replacement,
slide cloning, hyperlinks (shapes and table cells), OLE attachments (Package / custom ProgId), table pagination,
file output.

## Sample: generating a real pptx

`samples/templates/template.pptx` is a real PowerPoint-authored template (7 slides: cover / KPI / table /
product / repeat / attachments / closing), and `samples/make-template.ps1` is the author-side script that
rebuilds it (needs PowerPoint installed; runtime does not).

```powershell
dotnet build XSlide.sln -v q
& "samples\XSlide.Samples\bin\Debug\net452\XSlide.Samples.exe"
```

Output: `samples/output/report.pptx`, 10 slides (cover + KPI + a table across 2 slides + product + 3 month
slides + attachments + closing). The attachment slide carries 3 real OLE objects (CSV / TXT / ZIP with
Windows file-type icons) and opens directly in PowerPoint.

![KPI slide](docs/images/kpi.png)

![Attachment slide](docs/images/attachment.png)

Full scenario, slide-by-slide structure and syntax checklist: [`samples/README.md`](samples/README.md) (Chinese).

> The templates used by unit tests are minimal packages assembled with the Open XML SDK (structure assertions only); they are not meant to be opened in PowerPoint.

## License

MIT
