# XExcel sample: Q1 2026 Sales & Expense Ledger

A three-worksheet operating ledger, with titles, header styling, number formats, conditions and formulas
all drawn in a real business style.

![Sales ledger](../docs/images/report.png)

## Three worksheets

| Worksheet | Content | Features demonstrated |
|---|---|---|
| Sales ledger | 8 customer rows + total | Merged title, header shading, typed numbers/dates, cell conditions, `$=` formula range |
| Expense summary | Budget/actual/variance for 4 departments | Percentages, ranking, share, row-level `@if` |
| Operations dashboard | 4 KPI tiles + an 8-column regional table | Merged tiles, large fonts, multi-column layout, `SUM` total |

![Expense summary](../docs/images/expense.png)

![Operations dashboard](../docs/images/dashboard.png)

## Key points

- `{{Items.Qty}}`, `{{Items.Amount:N2}}` are written as **real numeric cells**, so Excel can `SUM`, sort and filter them directly;
- `{{Items.Date:yyyy-mm-dd}}` writes a date serial plus a date `numFmt`;
- `{{if Items.Qty >= 100}}Priority{{else}}Standard{{endif}}` is a cell-level condition;
- `@if(ShowVariance)` … `@else` … `@endif` is a whole-row condition: a false branch deletes the row and compacts the numbering;
- `$=SUM(B{{$enumrowstart}}:B{{$enumrowend}})` is replaced with the actual data row numbers after expansion;
- merged cells shift with copied/deleted rows;
- both worksheets are set to landscape with fit-to-width, so PDF export is not clipped.

## Run

```powershell
dotnet build XExcel.Samples.csproj
& "bin\Debug\net452\XExcel.Samples.exe"
```

Output:

```
output/
  template.xlsx   # template
  report.xlsx     # final workbook (opens in Excel)
```

The sample also prints row counts, merged ranges and formula counts per worksheet for a quick self-check.
