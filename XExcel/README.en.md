# XExcel

**English** | [简体中文](README.md)

> Excel (xlsx) template engine for .NET — **no Office / COM / Interop dependency**.
> Targets: `net452` (.NET Framework 4.5.2) and `netstandard2.0`.

![Sample](docs/images/report.png)

## Install

```bash
dotnet add package XExcel
```

## Quick start

```csharp
using XAll.XExcel;

ExcelTemplate.SaveAsByTemplate("out.xlsx", "template.xlsx", new
{
    Title = "2026 Service Detail",
    Date = new DateTime(2026, 12, 2),
    Amount = 1234.5m,
    Items = new[]
    {
        new { Name = "East",  Qty = 120, Price = 8600m },
        new { Name = "South", Qty = 98,  Price = 3200m },
        new { Name = "North", Qty = 143, Price = 4800m }
    }
});
```

Streams work both ways too (neither the input nor the output stream is closed):

```csharp
using (var input = File.OpenRead("template.xlsx"))
using (var output = File.Create("out.xlsx"))
{
    ExcelTemplate.Render(input, output, data);
}
```

## What this library is for

- **Good at**: finalized spreadsheet layouts (ledgers, reconciliation sheets, roll-ups) that need batch generation, where numbers and dates must participate in SUM, sorting and filtering.
- **Not for**: drawing an Excel file from scratch in code, reading/writing arbitrary xlsx, or CSV conversion — those are not a template engine's job.
- The template is the final layout: we fill cells, repeat rows and maintain merged cells; all styling comes from the template.

## Template syntax

| Syntax | Effect |
|---|---|
| `{{Title}}` | Cell text replacement; handles shared and inline strings, keeps `StyleIndex` |
| `{{User.Name}}` | Nested path (dictionary / POCO / anonymous object) |
| `{{Amount}}` | Numbers/dates/booleans written as **real cell types**, so `SUM` and date arithmetic work |
| `{{Amount:N2}}` / `{{Date:yyyy-mm-dd}}` | Mapped to an Excel number format (a `numFmt` is written; existing font/border/fill are untouched) |
| `{{Items.Name}}` in a row | Clones the row per `Items` entry, keeping row height and styles, renumbering `RowIndex` |
| `{{Obj.Items.Name}}` | Nested path as the list key |
| `{{if X >= 100}}Priority{{else}}Standard{{endif}}` | Cell-level condition (nestable) |
| `@if(cond)` / `@elseif` / `@else` / `@endif` | Row-level condition: a false row is deleted and the numbering compacted |
| `$=SUM(B{{$enumrowstart}}:B{{$enumrowend}})` | Formula range, replaced with actual data row numbers at render time |
| Merged cells | Shift with copied/deleted rows |

All worksheets are processed; `{{...}}` leftovers in the shared-string table are cleaned up.

## Numbers and dates

The value type decides how a cell is written:

| Value | Cell |
|---|---|
| `decimal` / `double` / `int` … | Number (no `t`, just `<v>`), usable by `SUM`/sort/filter |
| `DateTime` / `DateTimeOffset` | Excel date serial + date `numFmt` |
| `bool` | Boolean cell (`t="b"`) |
| `string` | InlineString |
| `List` / `byte[]` / dictionary | Throws `TemplateValueNotSupportedException` |

Format strings are mapped to built-in or custom Excel `numFmt`s where possible (`N2` → `#,##0.00`,
`P1` → `0.0%`, `yyyy/MM/dd` → `yyyy/mm/dd`); unmappable formats fall back to text so we never emit a broken number.

## Missing keys and unsupported values

```csharp
ExcelTemplate.Render(template, data, new RenderOptions { ThrowOnMissingKey = true });
```

Missing keys render as an empty string by default; with the option on, `TemplateKeyMissingException` is thrown
and both `.Key` and `.Location` (the cell address) are populated.

## Sample

```powershell
dotnet build XExcel.sln -v q
& "samples\XExcel.Samples\bin\Debug\net452\XExcel.Samples.exe"
```

Output: `samples/output/template.xlsx`, `samples/output/report.xlsx`.
The sample is a "Q1 2026 Sales & Expense Ledger": three worksheets, merged title, header styling,
8 detail rows, typed numbers/dates, condition columns, `SUM` formula ranges and a KPI dashboard.

![Expense summary](docs/images/expense.png)

![Operations dashboard](docs/images/dashboard.png)

Full scenario, worksheet structure and syntax checklist: [`samples/README.md`](samples/README.md) (Chinese).

## Known limitations

- Only `.xlsx`; `.xls` and encrypted files are not supported.
- No nested row loops; a row with several lists expands only the first one (the rest stay empty).
- Charts, conditional formatting, data validation and picture anchors are not copied with rows; formulas are only rewritten for `$=` ranges, plain `A1` references are left alone.
- A row-level `@if` requires the row to contain exactly one marker (in some cell).

## Tests

```powershell
dotnet build XExcel.sln
& "tests\XExcel.Tests\bin\Debug\net452\XExcel.Tests.exe"
```

22 checks: cells, shared strings, nested keys, POCO, formatting, row loops, multiple lists, empty lists,
multiple sheets, merged cells, file output, schema validation, number/date/boolean types, formula ranges,
row-level conditions, cell-level conditions, null collections, missing keys, unsupported values, nested lists,
Stream overloads.

## License

MIT
