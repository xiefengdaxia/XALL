# XWord sample: Project Service Acceptance Report

A 3-page business acceptance report, generated from template to output entirely in code, without Office.

![Cover](../docs/images/report.png)

## Scenario

- Template: `output/template.docx` (built at runtime with the Open XML SDK)
- Output: `output/report.docx`
- Data: customer / project / contract, 5 service line items, cost summary, 4 site photos, acceptance conclusion, signature block

## Page structure

| Page | Content | Features demonstrated |
|---|---|---|
| 1 | Cover | Navy brand bar, document control strip, info table, inline `{{if}}`, date format |
| 2 | Overview + service details + cost summary | Three metric cells, table row loop, repeating header row, block-level `@if` |
| 3 | Site photos + references + signatures | Per-row pictures, colored text, hyperlinks, callout box, signature table |

![Detail page](../docs/images/detail.png)

![Photos and signature](../docs/images/photos.png)

## Syntax covered

- `{{Title}}` / `{{User.Name}}` / `{{Amount:N2}}` / `{{Date:yyyy年MM月dd日}}`
- `{{if IsVIP}}…{{else}}…{{endif}}` (inline, nestable)
- `@if(Total >= 100000)` … `@else` … `@endif` (block-level)
- `{{Items.Name}}` / `{{Items.Amount:N2}}` (table row loop, styles preserved)
- `{{Items.Photo}}` (per-row picture inside a table row)
- `{{Stamp}}` → `XWordColorText`, `{{ReportLink}}` → `XWordHyperLink`
- Header/footer with `PAGE` / `NUMPAGES` fields

## Run

```powershell
dotnet build XWord.Samples.csproj
& "bin\Debug\net452\XWord.Samples.exe"
```

Output:

```
output/
  template.docx   # template
  report.docx     # final document (opens in Word)
```

> `WordTemplate.Render` accepts a `byte[]`, a `Stream` or a file path; the sample also asserts that
> `Render(Stream)` and `SaveAsByTemplate` produce identical results.
