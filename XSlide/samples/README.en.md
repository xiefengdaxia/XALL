# XSlide sample: 2026 Annual Business Review

A real 7-slide template generates a 10-slide deck, exercising every XSlide feature.

![Cover](../docs/images/cover.png)

## Scenario

- Template: `templates/template.pptx` (7 slides, produced by `make-template.ps1` in PowerPoint)
- Output: `output/report.pptx` (10 slides)
- Data: regional revenue, KPIs, three months of details, three attachments

## Slides in the output

| Slide | Content | Features demonstrated |
|---|---|---|
| 1 | Cover | Nested keys, date format, picture placeholder, shape hyperlink |
| 2 | Key metrics | Number formats `N1 / P1 / N0`, card layout |
| 3–4 | Regional revenue | Table row loop + `RowsPerSlide = 4` pagination (7 rows → 2 slides) |
| 5 | Product highlights | Large picture placeholder, three data blocks, hyperlink |
| 6–8 | Monthly details | Whole-slide repeat (`RepeatSlideIndex = 5`, three months → 3 slides) |
| 9 | Attachments | 3 real OLE objects (CSV / TXT / ZIP) with Windows file-type icons |
| 10 | Closing | Brand page, hyperlink |

![KPI slide](../docs/images/kpi.png)

![Attachment slide](../docs/images/attachment.png)

## Run

```powershell
dotnet build XSlide.Samples.csproj
& "bin\Debug\net452\XSlide.Samples.exe"
```

Output:

```
output/
  report.pptx          # final deck (opens in PowerPoint)
  template.pptx        # copy of the template
  logo.png             # logo generated at runtime
  product.png          # product image generated at runtime
  区域明细.csv          # CSV attachment (UTF-8 with BOM)
  数据口径说明.txt      # TXT attachment (UTF-8 with BOM)
  现场照片.zip          # ZIP attachment (contains the PNGs above)
```

## How the template is made

`templates/template.pptx` is produced by `make-template.ps1` using a local PowerPoint
(an author-side one-off script — **no Office is needed at runtime**):

```powershell
& ".\make-template.ps1"
```

The script draws the cover decorations, brand bar, KPI cards, table, month page, rounded attachment tiles
and the closing slide. Change the layout, re-run the script, then run the sample again.

> Attachments are genuine OLE objects (CFB + `\x01CompObj` + `\x01Ole10Native`); double-clicking makes
> PowerPoint open them with the local program. Format details and pitfalls are in `HANDOFF.md` at the repo
> root (section "embedded attachment boundaries").
