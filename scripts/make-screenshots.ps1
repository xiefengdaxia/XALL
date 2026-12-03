# 生成 README 用的截图（作者侧脚本，需要本机 Office + Python/PyMuPDF）
#   1) 跑四个示例，产出真实文件；
#   2) pptx 用 PowerPoint 导出 PNG；
#   3) docx/xlsx 用 Word/Excel 导出 PDF，再交给 PyMuPDF 渲成 PNG；
#   4) pdf 直接交给 PyMuPDF。
# 产物：各库 docs/images/ 下的图片，以及 docs/images/ 里的总览图。
param(
    [string]$Root = (Split-Path $PSScriptRoot -Parent),
    [int]$Dpi = 120
)

$ErrorActionPreference = "Stop"

function Assert-Command($name) {
    if (-not (Get-Command $name -ErrorAction SilentlyContinue)) {
        throw "找不到命令：$name"
    }
}

function New-DirectoryFor($path) {
    $dir = Split-Path $path -Parent
    if (-not (Test-Path $dir)) { New-Item -ItemType Directory -Force $dir | Out-Null }
}

function Export-PowerPointSlides($pptx, $outDir, $width = 1280, $height = 720) {
    if (-not (Test-Path $pptx)) { throw "找不到 $pptx" }
    New-Item -ItemType Directory -Force $outDir | Out-Null

    $app = New-Object -ComObject PowerPoint.Application
    $app.Visible = -1
    try {
        $pres = $app.Presentations.Open($pptx, $true, $false, $false)
        $index = 0
        foreach ($slide in $pres.Slides) {
            $index++
            $slide.Export((Join-Path $outDir ("slide{0}.png" -f $index)), "PNG", $width, $height)
        }
        $pres.Close()
        return $index
    }
    finally {
        try { $app.Quit() } catch {}
        Start-Sleep -Seconds 1
        Get-Process POWERPNT -ErrorAction SilentlyContinue | Stop-Process -Force -ErrorAction SilentlyContinue
    }
}

function Export-WordPdf($docx, $pdf) {
    if (-not (Test-Path $docx)) { throw "找不到 $docx" }
    New-DirectoryFor $pdf

    $app = New-Object -ComObject Word.Application
    $app.Visible = $false
    try {
        $document = $app.Documents.Open($docx, $false, $true)
        $document.ExportAsFixedFormat($pdf, 17)
        $document.Close($false)
    }
    finally {
        $app.Quit()
        Start-Sleep -Seconds 1
        Get-Process WINWORD -ErrorAction SilentlyContinue | Stop-Process -Force -ErrorAction SilentlyContinue
    }
}

function Export-ExcelPdf($xlsx, $pdf) {
    if (-not (Test-Path $xlsx)) { throw "找不到 $xlsx" }
    New-DirectoryFor $pdf

    $app = New-Object -ComObject Excel.Application
    $app.Visible = $false
    $app.DisplayAlerts = $false
    try {
        $workbook = $app.Workbooks.Open($xlsx)
        $workbook.ExportAsFixedFormat(0, $pdf)
        $workbook.Close($false)
    }
    finally {
        $app.Quit()
        Start-Sleep -Seconds 1
        Get-Process EXCEL -ErrorAction SilentlyContinue | Stop-Process -Force -ErrorAction SilentlyContinue
    }
}

function Render-Pdf($pdf, $outDir, $prefix, $pages = 0) {
    if (-not (Test-Path $pdf)) { throw "找不到 $pdf" }
    New-Item -ItemType Directory -Force $outDir | Out-Null

    $script = @'
import sys, pymupdf
pdf, outdir, prefix, dpi, pages = sys.argv[1], sys.argv[2], sys.argv[3], int(sys.argv[4]), int(sys.argv[5])
doc = pymupdf.open(pdf)
count = doc.page_count if pages <= 0 else min(pages, doc.page_count)
for i in range(count):
    doc[i].get_pixmap(dpi=dpi).save(f"{outdir}/{prefix}{i+1}.png")
print(count)
'@

    $scriptPath = Join-Path $env:TEMP "xall-render-pdf.py"
    [IO.File]::WriteAllText($scriptPath, $script, (New-Object System.Text.UTF8Encoding($false)))

    $result = & python $scriptPath $pdf $outDir $prefix $Dpi $pages
    if ($LASTEXITCODE -ne 0) { throw "PyMuPDF 渲染失败：$pdf" }
    return [int]$result
}

# ------------------------------------------------------------------ 0. 构建 + 跑示例
Assert-Command "dotnet"
Assert-Command "python"

& dotnet build (Join-Path $Root "XALL.sln") -v q --nologo | Out-Null

$samples = @("XSlide", "XWord", "XExcel", "XPdf")
foreach ($name in $samples) {
    $exe = Join-Path $Root "$name\samples\$name.Samples\bin\Debug\net452\$name.Samples.exe"
    if (-not (Test-Path $exe)) { throw "找不到示例：$exe" }
    & $exe | Out-Null
    "已完成示例：$name"
}

# ------------------------------------------------------------------ 1. XSlide
$slideOut = Join-Path $Root "XSlide\samples\output"
$slideImages = Join-Path $Root "XSlide\docs\images"
$slidePreview = Join-Path $slideImages "preview"
if (Test-Path $slidePreview) { Remove-Item $slidePreview -Recurse -Force }
$count = Export-PowerPointSlides (Join-Path $slideOut "report.pptx") $slidePreview

# README 引用的三张单独截图：封面、表格、复制页
Copy-Item (Join-Path $slidePreview "slide1.png") (Join-Path $slideImages "cover.png") -Force
Copy-Item (Join-Path $slidePreview "slide3.png") (Join-Path $slideImages "table.png") -Force
Copy-Item (Join-Path $slidePreview "slide2.png") (Join-Path $slideImages "kpi.png") -Force
if (Test-Path (Join-Path $slidePreview "slide6.png")) {
    Copy-Item (Join-Path $slidePreview "slide6.png") (Join-Path $slideImages "repeat.png") -Force
    Copy-Item (Join-Path $slidePreview "slide6.png") (Join-Path $slideImages "months.png") -Force
}
if (Test-Path (Join-Path $slidePreview "slide9.png")) {
    Copy-Item (Join-Path $slidePreview "slide9.png") (Join-Path $slideImages "attachment.png") -Force
}
"XSlide：$count 页"

# ------------------------------------------------------------------ 2. XWord
$wordOut = Join-Path $Root "XWord\samples\output"
$wordPdf = Join-Path $wordOut "report.pdf"
Export-WordPdf (Join-Path $wordOut "report.docx") $wordPdf
$tmpWord = Join-Path $env:TEMP "xall-word-shots"
if (Test-Path $tmpWord) { Remove-Item $tmpWord -Recurse -Force }
Render-Pdf $wordPdf $tmpWord "page" 3 | Out-Null
Copy-Item (Join-Path $tmpWord "page1.png") (Join-Path $Root "XWord\docs\images\report.png") -Force
Copy-Item (Join-Path $tmpWord "page2.png") (Join-Path $Root "XWord\docs\images\detail.png") -Force
Copy-Item (Join-Path $tmpWord "page3.png") (Join-Path $Root "XWord\docs\images\photos.png") -Force
"XWord：docx → pdf → png"

# ------------------------------------------------------------------ 3. XExcel
$excelOut = Join-Path $Root "XExcel\samples\output"
$excelPdf = Join-Path $excelOut "report.pdf"
Export-ExcelPdf (Join-Path $excelOut "report.xlsx") $excelPdf
$tmpExcel = Join-Path $env:TEMP "xall-excel-shots"
if (Test-Path $tmpExcel) { Remove-Item $tmpExcel -Recurse -Force }
Render-Pdf $excelPdf $tmpExcel "sheet" 3 | Out-Null
Copy-Item (Join-Path $tmpExcel "sheet1.png") (Join-Path $Root "XExcel\docs\images\report.png") -Force
Copy-Item (Join-Path $tmpExcel "sheet2.png") (Join-Path $Root "XExcel\docs\images\expense.png") -Force
Copy-Item (Join-Path $tmpExcel "sheet3.png") (Join-Path $Root "XExcel\docs\images\dashboard.png") -Force
"XExcel：xlsx → pdf → png"

# ------------------------------------------------------------------ 4. XPdf
$pdfOut = Join-Path $Root "XPdf\samples\output"
$tmpPdf = Join-Path $env:TEMP "xall-pdf-shots"
if (Test-Path $tmpPdf) { Remove-Item $tmpPdf -Recurse -Force }
Render-Pdf (Join-Path $pdfOut "report.pdf") $tmpPdf "docx" 1 | Out-Null
Render-Pdf (Join-Path $pdfOut "direct.pdf") $tmpPdf "direct" 1 | Out-Null
Copy-Item (Join-Path $tmpPdf "docx1.png") (Join-Path $Root "XPdf\docs\images\report.png") -Force
Copy-Item (Join-Path $tmpPdf "direct1.png") (Join-Path $Root "XPdf\docs\images\direct.png") -Force
"XPdf：pdf → png"

# ------------------------------------------------------------------ 5. 总览
$overview = Join-Path $Root "docs\images"
New-Item -ItemType Directory -Force $overview | Out-Null
Copy-Item (Join-Path $slidePreview "slide1.png") (Join-Path $overview "xslide.png") -Force
Copy-Item (Join-Path $tmpWord "page1.png") (Join-Path $overview "xword.png") -Force
Copy-Item (Join-Path $tmpExcel "sheet1.png") (Join-Path $overview "xexcel.png") -Force
Copy-Item (Join-Path $tmpPdf "docx1.png") (Join-Path $overview "xpdf.png") -Force

"截图已生成：各库 docs\images\ 与 docs\images\overview"
