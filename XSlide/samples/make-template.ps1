# 用本机 PowerPoint 生成示例模板（作者侧一次性脚本，运行时不依赖 Office）
# 产物：samples/templates/template.pptx —— “2026 年度经营分析汇报”
# 覆盖能力：文本/格式化、图片、表格行循环+跨页、形状超链接、复制页、OLE 附件。
# 注意：文件必须是 UTF-8 带 BOM，否则 PowerShell 5.1 解析中文会乱码。
param(
    [string]$Out = (Join-Path $PSScriptRoot "templates\template.pptx")
)

$ErrorActionPreference = "Stop"
New-Item -ItemType Directory -Force (Split-Path $Out) | Out-Null

# 颜色（BGR）
$Navy = 0x64381F      # 1F3864
$Blue = 0x97552F      # 2F5597
$Gold = 0x4F9BC6      # C69B4F
$Light = 0xF5F1EE     # EEF1F5
$White = 0xFFFFFF
$Grey = 0x595959
$MidGrey = 0x8C8C8C  # 8C8C8C

$app = New-Object -ComObject PowerPoint.Application
$app.Visible = -1
try {
    $pres = $app.Presentations.Add()
    $pres.PageSetup.SlideWidth = 960
    $pres.PageSetup.SlideHeight = 540

    function New-Text($slide, $text, $left, $top, $width, $height, $size, $bold, $rgb, $align = 1, $name = "Microsoft YaHei") {
        $shape = $slide.Shapes.AddTextbox(1, $left, $top, $width, $height)
        $tf = $shape.TextFrame
        $tf.WordWrap = -1
        $tf.MarginLeft = 0; $tf.MarginRight = 0; $tf.MarginTop = 0; $tf.MarginBottom = 0
        $tf.TextRange.Text = $text
        $tf.TextRange.Font.Size = $size
        $tf.TextRange.Font.Bold = if ($bold) { -1 } else { 0 }
        $tf.TextRange.Font.Color.RGB = $rgb
        $tf.TextRange.Font.Name = $name
        $tf.TextRange.ParagraphFormat.Alignment = $align   # 1=左 2=中 3=右
        $tf.VerticalAnchor = 1                             # 1=上
        return $shape
    }

    function New-Rect($slide, $left, $top, $width, $height, $rgb, $radius = 0, $transparency = 0) {
        $shapeType = if ($radius -gt 0) { 5 } else { 1 }   # 5=圆角矩形
        $shape = $slide.Shapes.AddShape($shapeType, $left, $top, $width, $height)
        $shape.Fill.ForeColor.RGB = $rgb
        $shape.Fill.Transparency = [single]$transparency
        $shape.Line.Visible = 0
        if ($radius -gt 0) { try { $shape.Adjustments.Item(1) = [single]$radius } catch {} }
        return $shape
    }

    function New-Line($slide, $x1, $y1, $x2, $y2, $rgb, $weight = 1) {
        $line = $slide.Shapes.AddLine($x1, $y1, $x2, $y2)
        $line.Line.ForeColor.RGB = $rgb
        $line.Line.Weight = [single]$weight
        return $line
    }

    function New-Oval($slide, $left, $top, $width, $height, $rgb, $transparency = 0) {
        $shape = $slide.Shapes.AddShape(9, $left, $top, $width, $height)
        $shape.Fill.ForeColor.RGB = $rgb
        $shape.Fill.Transparency = [single]$transparency
        $shape.Line.Visible = 0
        return $shape
    }

    function Set-Cell($table, $r, $c, $text, $size, $bold, $rgb, $fill, $align = 2) {
        $cell = $table.Table.Cell($r, $c)
        $cell.Shape.TextFrame.TextRange.Text = $text
        $cell.Shape.TextFrame.TextRange.Font.Size = $size
        $cell.Shape.TextFrame.TextRange.Font.Bold = if ($bold) { -1 } else { 0 }
        $cell.Shape.TextFrame.TextRange.Font.Color.RGB = $rgb
        $cell.Shape.TextFrame.TextRange.Font.Name = "Microsoft YaHei"
        $cell.Shape.TextFrame.TextRange.ParagraphFormat.Alignment = $align
        $cell.Shape.TextFrame.VerticalAnchor = 3
        $cell.Shape.TextFrame.MarginLeft = 10
        $cell.Shape.TextFrame.MarginRight = 10
        $cell.Shape.Fill.ForeColor.RGB = $fill
        $cell.Borders(1).ForeColor.RGB = 0xE6E6E6
        $cell.Borders(2).ForeColor.RGB = 0xE6E6E6
        $cell.Borders(3).ForeColor.RGB = 0xE6E6E6
        $cell.Borders(4).ForeColor.RGB = 0xE6E6E6
    }

    # ------------------------------------------------------------------ 1. 封面
    $s1 = $pres.Slides.Add(1, 12)
    New-Rect $s1 0 0 960 540 $Navy | Out-Null
    New-Oval $s1 690 -90 360 360 $Navy 0.82 | Out-Null
    New-Oval $s1 760 60 220 220 $Blue 0.72 | Out-Null
    New-Rect $s1 0 452 960 4 $Gold | Out-Null
    New-Rect $s1 60 100 46 3 $Gold | Out-Null

    New-Text $s1 "XALL  ·  BUSINESS REVIEW" 60 62 500 24 12 $false $Gold | Out-Null
    New-Text $s1 "{{Title}}" 60 128 740 76 40 $true $White | Out-Null
    New-Text $s1 "{{Subtitle}}" 60 210 700 32 18 $false $Light | Out-Null

    New-Text $s1 "报告期间" 60 292 120 20 9 $false $MidGrey | Out-Null
    New-Text $s1 "{{Period}}" 60 316 300 26 12 $false $Light | Out-Null
    New-Text $s1 "汇报人" 380 292 120 20 9 $false $MidGrey | Out-Null
    New-Text $s1 "{{User.Name}} · {{User.Dept}}" 380 316 300 26 12 $false $Light | Out-Null
    New-Text $s1 "生成日期" 700 292 160 20 9 $false $MidGrey | Out-Null
    New-Text $s1 "{{Date:yyyy-MM-dd}}" 700 316 220 26 12 $false $Light | Out-Null

    $logo = New-Text $s1 "{{Logo}}" 760 40 150 100 10 $false $White
    $logo.TextFrame.AutoSize = 0
    $logo.TextFrame.WordWrap = 0
    $logo.Width = 150
    $logo.Height = 100

    New-Line $s1 60 384 900 384 0x8A7058 0.75 | Out-Null
    New-Text $s1 "{{Company}}" 60 398 260 20 9 $false $Light | Out-Null
    New-Text $s1 "内部资料 · 请勿外传" 700 398 200 20 9 $false $MidGrey 3 | Out-Null
    New-Text $s1 "{{SiteLink}}" 60 478 420 26 11 $false $Gold | Out-Null

    # ------------------------------------------------------------------ 2. 核心指标
    $s2 = $pres.Slides.Add(2, 12)
    New-Rect $s2 0 0 960 6 $Navy | Out-Null
    New-Rect $s2 48 44 40 3 $Gold | Out-Null
    New-Text $s2 "核心指标" 48 58 500 42 26 $true $Navy | Out-Null
    New-Text $s2 "{{Kpi.Comment}}" 48 102 800 24 11 $false $Grey | Out-Null
    New-Text $s2 "KEY METRICS" 780 62 132 20 9 $false $MidGrey 3 "Arial" | Out-Null

    $cards = @(
        @{ x = 48;  label = "营业收入（万元）"; tag = "{{Kpi.Revenue:N1}}"; note = "确认收入" },
        @{ x = 275; label = "同比增长";         tag = "{{Kpi.Growth:P1}}";  note = "同比 2025" },
        @{ x = 502; label = "订单数量";         tag = "{{Kpi.Orders:N0}}";  note = "含框架订单" },
        @{ x = 729; label = "客户满意度";       tag = "{{Kpi.Satisfaction:N1}}"; note = "满分 5.0" }
    )
    foreach ($card in $cards) {
        New-Rect $s2 $card.x 150 205 142 $Light 0.08 | Out-Null
        New-Rect $s2 $card.x 150 205 3 $Gold | Out-Null
        New-Text $s2 $card.label ($card.x + 18) 168 175 22 10 $false $Grey | Out-Null
        New-Text $s2 $card.tag ($card.x + 18) 198 175 46 24 $true $Navy | Out-Null
        New-Rect $s2 ($card.x + 18) 252 28 1 0xE0E0E0 | Out-Null
        New-Text $s2 $card.note ($card.x + 18) 258 175 20 9 $false $MidGrey | Out-Null
    }

    New-Rect $s2 48 306 840 150 $Light 0.04 | Out-Null
    New-Rect $s2 48 306 4 150 $Blue | Out-Null
    New-Text $s2 "重点结论" 72 322 200 24 13 $true $Navy | Out-Null
    New-Text $s2 "{{Kpi.Bullet1}}" 72 356 786 24 11 $false $Grey | Out-Null
    New-Text $s2 "{{Kpi.Bullet2}}" 72 386 786 24 11 $false $Grey | Out-Null
    New-Text $s2 "{{Kpi.Bullet3}}" 72 416 786 24 11 $false $Grey | Out-Null

    New-Text $s2 "{{Company}} · 经营分析部" 48 486 500 20 9 $false $MidGrey | Out-Null
    New-Text $s2 "02" 880 486 32 20 10 $true $Gold 3 "Arial" | Out-Null

    # ------------------------------------------------------------------ 3. 区域收入（表格跨页）
    $s3 = $pres.Slides.Add(3, 12)
    New-Rect $s3 0 0 960 6 $Navy | Out-Null
    New-Rect $s3 48 44 40 3 $Gold | Out-Null
    New-Text $s3 "区域收入明细" 48 58 500 42 26 $true $Navy | Out-Null
    New-Text $s3 "{{TableNote}}" 48 102 760 24 11 $false $Grey | Out-Null
    New-Text $s3 "REGIONAL REVENUE" 760 62 152 20 9 $false $MidGrey 3 "Arial" | Out-Null
    New-Line $s3 48 138 912 138 0xE0E0E0 1 | Out-Null

    $table = $s3.Shapes.AddTable(2, 4, 48, 150, 864, 80)
    $headers = @("区域", "收入（万元）", "同比", "达成率")
    for ($c = 1; $c -le 4; $c++) { Set-Cell $table 1 $c $headers[$c - 1] 12 $true $White $Navy }
    $tags = @("{{Items.Region}}", "{{Items.Revenue:N1}}", "{{Items.Growth:P1}}", "{{Items.Rate:P0}}")
    for ($c = 1; $c -le 4; $c++) { Set-Cell $table 2 $c $tags[$c - 1] 11 $false $Grey $White }
    $table.Table.Rows.Item(1).Height = [single]32
    $table.Table.Rows.Item(2).Height = [single]32

    New-Line $s3 48 462 912 462 0xE0E0E0 1 | Out-Null
    New-Text $s3 "注：数据来自财务系统，按区域汇总；同比为与 2025 年同期对比。" 48 472 700 20 9 $false $MidGrey | Out-Null
    New-Text $s3 "{{PageLabel}}" 720 472 192 20 9 $false $MidGrey 3 | Out-Null

    # ------------------------------------------------------------------ 4. 产品亮点（图片）
    $s4 = $pres.Slides.Add(4, 12)
    New-Rect $s4 0 0 960 6 $Navy | Out-Null
    New-Rect $s4 48 44 40 3 $Gold | Out-Null
    New-Text $s4 "产品亮点" 48 58 500 42 26 $true $Navy | Out-Null
    New-Text $s4 "PRODUCT HIGHLIGHT" 760 62 152 20 9 $false $MidGrey 3 "Arial" | Out-Null

    New-Rect $s4 48 126 430 322 $Light 0.03 | Out-Null
    $photo = New-Text $s4 "{{ProductPhoto}}" 60 138 406 298 10 $false $White
    $photo.TextFrame.AutoSize = 0
    $photo.TextFrame.WordWrap = 0
    $photo.Width = 406
    $photo.Height = 298
    New-Rect $s4 48 448 430 3 $Gold | Out-Null

    New-Text $s4 "{{ProductName}}" 510 126 400 32 18 $true $Blue | Out-Null
    New-Text $s4 "{{ProductDesc}}" 510 168 390 86 11 $false $Grey | Out-Null

    $stats = @(
        @{ x = 510; label = "客户采用率"; tag = "{{Product.Adoption:P1}}" },
        @{ x = 642; label = "平均交付周期"; tag = "{{Product.Days}} 天" },
        @{ x = 774; label = "复购率"; tag = "{{Product.Repurchase:P1}}" }
    )
    foreach ($stat in $stats) {
        New-Rect $s4 $stat.x 272 118 92 $Light 0.08 | Out-Null
        New-Text $s4 $stat.label ($stat.x + 12) 284 94 20 9 $false $MidGrey | Out-Null
        New-Text $s4 $stat.tag ($stat.x + 12) 308 94 34 15 $true $Navy | Out-Null
    }

    New-Line $s4 510 386 900 386 0xE0E0E0 1 | Out-Null
    New-Text $s4 "交付范围" 510 398 120 20 10 $true $Navy | Out-Null
    New-Text $s4 "模板设计 · 数据接入 · 服务端部署 · 用户培训" 510 420 400 22 10 $false $Grey | Out-Null
    New-Text $s4 "{{ProductLink}}" 510 454 320 26 11 $false $Blue | Out-Null

    # ------------------------------------------------------------------ 5. 月度明细（复制页模板）
    $s5 = $pres.Slides.Add(5, 12)
    New-Rect $s5 0 0 960 6 $Navy | Out-Null
    New-Rect $s5 48 44 40 3 $Gold | Out-Null
    New-Text $s5 "月度经营明细" 48 58 500 42 26 $true $Navy | Out-Null
    New-Text $s5 "MONTHLY REVIEW" 760 62 152 20 9 $false $MidGrey 3 "Arial" | Out-Null
    New-Text $s5 "{{item.Name}}" 48 122 300 58 34 $true $Blue | Out-Null
    New-Text $s5 "{{item.Summary}}" 48 184 760 26 12 $false $Grey | Out-Null
    New-Line $s5 48 226 912 226 0xE0E0E0 1 | Out-Null

    $cols = @(
        @{ x = 48;  label = "订单数量";       tag = "{{item.Qty:N0}}" },
        @{ x = 330; label = "成交金额（元）"; tag = "{{item.Amount:N0}}" },
        @{ x = 660; label = "目标达成率";     tag = "{{item.Rate:P0}}" }
    )
    foreach ($col in $cols) {
        New-Text $s5 $col.label $col.x 248 220 22 10 $false $MidGrey | Out-Null
        New-Text $s5 $col.tag $col.x 274 240 44 26 $true $Navy | Out-Null
    }
    New-Line $s5 48 344 912 344 0xE0E0E0 1 | Out-Null

    New-Rect $s5 48 366 4 92 $Gold | Out-Null
    New-Text $s5 "本月备注" 68 366 200 22 10 $true $Navy | Out-Null
    New-Text $s5 "{{item.Note}}" 68 392 800 60 11 $false $Grey | Out-Null

    New-Text $s5 "本页由第 5 页模板按月份复制生成 · {{PageLabel}}" 48 486 700 20 9 $false $MidGrey | Out-Null

    # ------------------------------------------------------------------ 6. 附件
    $s6 = $pres.Slides.Add(6, 12)
    New-Rect $s6 0 0 960 6 $Navy | Out-Null
    New-Rect $s6 48 44 40 3 $Gold | Out-Null
    New-Text $s6 "附件" 48 58 500 42 26 $true $Navy | Out-Null
    New-Text $s6 "ATTACHMENTS" 760 62 152 20 9 $false $MidGrey 3 "Arial" | Out-Null
    New-Text $s6 "详细数据与底稿见附件，双击图标即可用本机程序打开。" 48 102 760 24 11 $false $Grey | Out-Null

    New-Rect $s6 48 146 440 300 $Light 0.03 | Out-Null
    New-Rect $s6 48 146 4 300 $Blue | Out-Null
    New-Text $s6 "附件清单" 72 164 200 24 12 $true $Navy | Out-Null
    New-Text $s6 "· {{AttachName}}" 72 204 380 22 10 $false $Grey | Out-Null
    New-Text $s6 "· {{AttachName2}}" 72 232 380 22 10 $false $Grey | Out-Null
    New-Text $s6 "· {{AttachName3}}" 72 260 380 22 10 $false $Grey | Out-Null
    New-Line $s6 72 300 456 300 0xE0E0E0 1 | Out-Null
    New-Text $s6 "数据口径" 72 316 120 20 9 $false $MidGrey | Out-Null
    New-Text $s6 "{{AttachScope}}" 72 338 370 22 10 $false $Grey | Out-Null
    New-Text $s6 "更新时间" 72 372 120 20 9 $false $MidGrey | Out-Null
    New-Text $s6 "{{Date:yyyy-MM-dd HH:mm}}" 72 394 370 22 10 $false $Grey | Out-Null
    New-Text $s6 "编制" 72 420 120 20 9 $false $MidGrey | Out-Null
    New-Text $s6 "{{User.Name}}" 72 438 200 20 10 $false $Grey | Out-Null

    $tiles = @(
        @{ x = 510; tag = "{{Attach}}";  name = "{{AttachName}}" },
        @{ x = 668; tag = "{{Attach2}}"; name = "{{AttachName2}}" },
        @{ x = 826; tag = "{{Attach3}}"; name = "{{AttachName3}}" }
    )
    foreach ($tile in $tiles) {
        New-Rect $s6 $tile.x 156 128 128 $Light 0.12 | Out-Null
        $icon = New-Text $s6 $tile.tag ($tile.x + 10) 166 108 108 10 $false $Grey
        $icon.TextFrame.AutoSize = 0
        $icon.TextFrame.WordWrap = 0
        $icon.Width = 108
        $icon.Height = 108
        $icon.TextFrame.TextRange.ParagraphFormat.Alignment = 2
        $icon.TextFrame.VerticalAnchor = 3
        New-Text $s6 $tile.name $tile.x 292 128 36 9 $true $Navy 2 | Out-Null
        New-Text $s6 "双击打开" $tile.x 322 128 20 8 $false $MidGrey 2 | Out-Null
    }

    New-Line $s6 510 366 952 366 0xE0E0E0 1 | Out-Null
    New-Text $s6 "附件为 OLE 内嵌对象，文件内容真实保存在 PPT 内，不依赖外部路径。" 510 378 442 40 9 $false $MidGrey | Out-Null

    # ------------------------------------------------------------------ 7. 结尾
    $s7 = $pres.Slides.Add(7, 12)
    New-Rect $s7 0 0 960 540 $Navy | Out-Null
    New-Rect $s7 0 452 960 4 $Gold | Out-Null
    New-Rect $s7 60 120 46 3 $Gold | Out-Null
    New-Text $s7 "THANK YOU" 60 140 500 24 11 $false $Gold 1 "Arial" | Out-Null
    New-Text $s7 "谢谢" 60 176 400 76 46 $true $White | Out-Null
    New-Text $s7 "{{Company}}" 60 272 500 30 16 $false $Light | Out-Null
    New-Line $s7 60 322 420 322 0x8A7058 0.75 | Out-Null
    New-Text $s7 "联系邮箱：{{User.Email}}" 60 338 500 24 11 $false $Light | Out-Null
    New-Text $s7 "{{SiteLink}}" 60 370 460 26 11 $false $Gold | Out-Null
    New-Text $s7 "{{Footer}}" 60 478 760 20 9 $false $MidGrey | Out-Null

    $pres.SaveAs($Out, 24)
    $pres.Close()
    "模板已生成：" + $Out
}
finally {
    try { $app.Quit() } catch {}
    Start-Sleep -Seconds 1
    Get-Process POWERPNT -ErrorAction SilentlyContinue | Stop-Process -Force -ErrorAction SilentlyContinue
}
