# XWord

**English** | [简体中文](README.md)

> Word (docx) template engine for .NET — **no Office / COM / Interop dependency**.
> Targets: `net452` (.NET Framework 4.5.2) and `netstandard2.0`; same design as XSlide.

![Sample](docs/images/report.png)

## Install

```bash
dotnet add package XWord
```

## Quick start

```csharp
using XAll.XWord;

WordTemplate.SaveAsByTemplate("out.docx", "template.docx", new
{
    Title = "2026 Service Report",
    Date = new DateTime(2026, 12, 2),
    VIP = true,
    User = new { Name = "Jane Doe" },
    Items = new[]
    {
        new { Name = "East", Qty = 120, Amount = 1234567.89m, Photo = new XWordPicture("a.png") },
        new { Name = "South", Qty = 98,  Amount = 987654.32m, Photo = new XWordPicture("b.png") }
    }
});
```

Streams work both ways too (neither the input nor the output stream is closed):

```csharp
using (var input = File.OpenRead("template.docx"))
using (var output = File.Create("out.docx"))
{
    WordTemplate.Render(input, output, data);
}
```

## What this library is for

- **Good at**: Word layouts that are already signed off (contracts, acceptance forms, reports, notices) and need batch generation — on a server or Linux box, without Office installed.
- **Not for**: free-form typesetting from scratch, generating charts/SmartArt, or acting as a WYSIWYG Word editor.
- The template is the final layout: we replace `{{tag}}`, repeat table rows/paragraphs and swap pictures; all styling comes from the template.

## Template syntax

| Syntax | Effect |
|---|---|
| `{{Title}}` | Text replacement; a tag split across several `w:t` runs is stitched back together, formatting outside the tag is preserved |
| `{{User.Name}}` | Nested path; supports `IDictionary`, POCO and anonymous objects |
| `{{Amount:N2}}` / `{{Date:yyyy年MM月dd日}}` | Formatting (the first colon starts the format, so `{{T:HH:mm:ss}}` works) |
| `{{Items.Name}}` inside a table | Clones the row per `Items` entry, keeping row/cell styles; empty lists and `null` delete the template row |
| `{{Obj.Items.Name}}` | Nested path as the list key |
| `{{Items.Photo}}` inside a table | Picture per row, with unique `docPr` ids |
| `{{Items}}` alone in a paragraph (`string[]`) | Repeats the paragraph per element |
| `{{if VIP}}…{{elseif X>1}}…{{else}}…{{endif}}` | Inline condition (same paragraph, nestable); supports `== != > >= < <=` |
| `@if(expr)` … `@elseif` … `@else` … `@endif` | Block-level condition across paragraphs; a false block is removed entirely |
| `{{Link}}` alone in a paragraph | Replaced with a hyperlink (`XWordHyperLink`) |
| `{{Title}}` alone in a paragraph | Replaced with colored text (`XWordColorText`: font color + highlight) |

Text, tables, pictures and conditions inside headers and footers work the same way.

## Pictures

```csharp
new XWordPicture("photo.png") { WidthEmu = 914400, HeightEmu = 685800 }   // 1in × 0.75in
new XWordPicture(bytes) { IsFloating = true }                             // floating (text wrapping)
```

## Missing keys and unsupported values

```csharp
// Default: missing keys render as an empty string
WordTemplate.Render(template, data);

// Strict mode: throws TemplateKeyMissingException (with Key and paragraph location)
WordTemplate.Render(template, data, new RenderOptions { ThrowOnMissingKey = true });
```

Writing a `List`, `byte[]` or dictionary straight into the body throws `TemplateValueNotSupportedException`
instead of printing type names like `System.Collections.Generic.List...`.

## Sample

```powershell
dotnet build XWord.sln -v q
& "samples\XWord.Samples\bin\Debug\net452\XWord.Samples.exe"
```

Output: `samples/output/template.docx`, `samples/output/report.docx`.
The sample is a 3-page "Project Service Acceptance Report" exercising every feature above.

![Detail page](docs/images/detail.png)

![Photos and signature](docs/images/photos.png)

Full scenario, page structure and syntax checklist: [`samples/README.md`](samples/README.md) (Chinese).

## Known limitations

- `@if` blocks must occupy their own paragraph (or full line); use `{{if}}` for inline conditions.
- Colored text / hyperlinks only work when the paragraph contains **only** that one tag; a tag in the middle of a sentence is treated as plain text.
- Table borders and merged cells are preserved as-is, never recomputed; charts, SmartArt and field updates are not supported.
- Floating pictures are a simplified paragraph-anchored implementation and do not reproduce every Word wrapping parameter.

## Tests

```powershell
dotnet build XWord.sln
& "tests\XWord.Tests\bin\Debug\net452\XWord.Tests.exe"
```

24 checks: across runs, nested keys, formatting, POCO, table row loops, empty lists, tags inside tables,
pictures, headers/footers, schema validation, inline conditions, block conditions, row-scoped conditions,
scalar lists, nested lists, null collections, missing keys, unsupported-value errors, per-row pictures,
floating pictures, colored text/hyperlinks (body and table cells), Stream overloads.

## License

MIT
