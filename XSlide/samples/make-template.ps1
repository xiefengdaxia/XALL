# 用本机 PowerPoint 生成示例模板（作者侧一次性脚本，运行时不依赖 Office）
# 产物：samples/templates/template.pptx
param(
    [string]$Out = (Join-Path $PSScriptRoot "templates\template.pptx")
)

$ErrorActionPreference = "Stop"
New-Item -ItemType Directory -Force (Split-Path $Out) | Out-Null

$app = New-Object -ComObject PowerPoint.Application
$app.Visible = -1
try {
    $pres = $app.Presentations.Add()
    $pres.PageSetup.SlideWidth = 960
    $pres.PageSetup.SlideHeight = 540

    function New-Text($slide, $text, $left, $top, $width, $height, $size, $bold, $rgb) {
        $shape = $slide.Shapes.AddTextbox(1, $left, $top, $width, $height)
        $shape.TextFrame.TextRange.Text = $text
        $shape.TextFrame.TextRange.Font.Size = $size
        $shape.TextFrame.TextRange.Font.Bold = if ($bold) { -1 } else { 0 }
        $shape.TextFrame.TextRange.Font.Color.RGB = $rgb
        $shape.TextFrame.TextRange.Font.Name = "Microsoft YaHei"
        return $shape
    }

    # 1. 封面
    $s1 = $pres.Slides.Add(1, 12)
    $bg = $s1.Shapes.AddShape(1, 0, 0, 960, 540)
    $bg.Fill.ForeColor.RGB = 0x64381F   # 1F3864 (BGR)
    $bg.Line.Visible = 0
    $bg.ZOrder(1)
    New-Text $s1 "XALL" 60 40 400 40 20 $false 0xDBAA8E
    New-Text $s1 "{{Title}}" 60 180 840 90 44 $true 0xFFFFFF
    New-Text $s1 "{{Subtitle}}" 60 290 780 50 20 $false 0xE5DCD6
    New-Text $s1 "生成日期：{{Date:yyyy年MM月dd日}}" 60 350 600 40 14 $false 0xEED7BD
    $photo1 = New-Text $s1 "{{Photo}}" 700 340 220 147 12 $false 0xFFFFFF
    $photo1.TextFrame.AutoSize = 0
    $photo1.TextFrame.WordWrap = 0
    $photo1.Width = 220
    $photo1.Height = 147

    # 2. 表格
    $s2 = $pres.Slides.Add(2, 12)
    New-Text $s2 "区域收入" 40 30 600 50 28 $true 0x64381F
    New-Text $s2 "以下数据由 XSlide 按模板行复制生成" 40 80 700 30 14 $false 0x595959

    $table = $s2.Shapes.AddTable(2, 3, 40, 130, 880, 100)
    $headers = @("区域", "收入（万元）", "同比")
    for ($c = 1; $c -le 3; $c++) {
        $cell = $table.Table.Cell(1, $c)
        $cell.Shape.TextFrame.TextRange.Text = $headers[$c - 1]
        $cell.Shape.TextFrame.TextRange.Font.Size = 14
        $cell.Shape.TextFrame.TextRange.Font.Bold = -1
    }
    $tags = @("{{Items.Region}}", "{{Items.Revenue:N1}}", "{{Items.Growth:P1}}")
    for ($c = 1; $c -le 3; $c++) {
        $cell = $table.Table.Cell(2, $c)
        $cell.Shape.TextFrame.TextRange.Text = $tags[$c - 1]
        $cell.Shape.TextFrame.TextRange.Font.Size = 14
    }

    # 3. 图片
    $s3 = $pres.Slides.Add(3, 12)
    New-Text $s3 "{{Company}}" 40 30 600 50 28 $true 0x64381F
    New-Text $s3 "图片标签会把形状替换成同尺寸图片；换图片不用改版式。" 40 80 800 30 14 $false 0x595959
    $photo2 = New-Text $s3 "{{Photo}}" 40 140 360 240 12 $false 0x808080
    $photo2.TextFrame.AutoSize = 0
    $photo2.TextFrame.WordWrap = 0
    $photo2.Width = 360
    $photo2.Height = 240

    # 4. 复制页模板
    $s4 = $pres.Slides.Add(4, 12)
    $bar = $s4.Shapes.AddShape(1, 0, 0, 960, 10)
    $bar.Fill.ForeColor.RGB = 0x97552F    # 2F5597
    $bar.Line.Visible = 0
    New-Text $s4 "{{item.Name}}" 50 60 700 70 36 $true 0x64381F
    New-Text $s4 "数量：{{item.Qty}}" 50 180 500 40 20 $false 0x404040
    New-Text $s4 "金额：￥{{item.Amount:N0}}" 50 230 500 40 20 $false 0x404040
    New-Text $s4 "本页由第 4 页模板复制生成" 50 440 600 30 12 $false 0x808080

    $pres.SaveAs($Out, 24)
    $pres.Close()
    "模板已生成：" + $Out
}
finally {
    try { $app.Quit() } catch {}
    Start-Sleep -Seconds 1
    Get-Process POWERPNT -ErrorAction SilentlyContinue | Stop-Process -Force -ErrorAction SilentlyContinue
}
