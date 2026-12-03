# XPdf 示例：两条 PDF 生成链路

**[English](README.en.md)** | 简体中文

同一个示例里演示两种用法：**Word 模板 → docx → PDF**，以及**直接用 `PdfDocument` 排版**。

![docx → pdf](../docs/images/report.png)

## 链路 1：Word 模板 → PDF

```
template.docx  --XWord 填充-->  report.docx  --XPdf-->  report.pdf
```

模板是 `output/template.docx`（运行期生成），包含：

- 标题、报告期间、编制人；
- `{{if IsVIP}}` 段内条件；
- 区域收入表格（行循环 + 合计）；
- `{{Photo}}` 现场照片（PNG）；
- 页脚文字与页码。

转换后的 PDF 支持：段落/标题/表格、粗体斜体、颜色、内嵌图片、页眉页脚、页码、
Flate 压缩、TrueType 字形子集化。

> 实测：simhei 整份嵌入约 9.7MB，子集化后同一份报告约 100KB。

## 链路 2：直接排版

![直接排版](../docs/images/direct.png)

```csharp
var doc = new PdfDocument();
doc.Compress = true;
doc.Font = TrueTypePdfFont.FromFile(@"C:\Windows\Fonts\simhei.ttf");
doc.HeaderLeft = "XALL · 2026 年度经营分析";
doc.FooterRight = "第 {page} 页 / 共 {pages} 页";

doc.Heading("一、核心指标", 1);
doc.Paragraph("营业收入：16,114.9 万元", 12, new PdfTextStyle(true, false, 0x1F3864));
doc.Table(headers, rows, widths);
doc.Image(pngBytes, 300, 180, PdfImageFit.Contain);
doc.Save("direct.pdf");
```

覆盖：`PdfTextStyle`（粗体/斜体/颜色/下划线）、三段式页眉页脚、`{page}/{pages}`、
PNG/JPEG、`Stretch/Contain/Cover`、内容流与字体流压缩、TrueType 子集化。

## 运行

```powershell
dotnet build XPdf.Samples.csproj
& "bin\Debug\net452\XPdf.Samples.exe"
```

产物：

```
output/
  template.docx   # Word 模板
  report.docx     # XWord 填充后的 docx
  report.pdf      # docx → pdf
  direct.pdf      # PdfDocument 直接排版
  photo.png       # 运行期生成的现场照片
  chart.png       # 运行期生成的趋势图
```
