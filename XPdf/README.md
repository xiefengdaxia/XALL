# XPdf

**[English](README.en.md)** | 简体中文

> **Word 模板 → PDF**：先用 [XWord](../XWord/) 把数据填进 docx 模板，再交给 XPdf 排版成 PDF。
> 不调用 Office、不依赖 iText/PDFSharp，PDF 对象、图片解码与字体子集化全部自己实现。

![示例](docs/images/report.png)

目标框架：`net452`（.NET Framework 4.5.2）与 `netstandard2.0`。

## 这个库适合什么

- **适合**：已有 Word 模板、需要批量产出可搜索的中文 PDF；或者用代码画简单报表（标题/段落/表格/图片/页眉页脚）。
- **不适合**：逐像素还原 Word 版式、转换 xlsx/pptx、PDF 加密/签名/PDF-A。
- 两条链路：`DocxToPdf`（docx → pdf）和 `PdfDocument`（编程式排版），可以混用。

## 安装

```bash
dotnet add package XPdf
```

## 快速开始

```csharp
using XAll.XPdf;
using XAll.XWord;

// 1. Word 模板 + 数据
var docx = WordTemplate.Render(File.ReadAllBytes("template.docx"), new
{
    Title = "2026 年度服务报告",
    Items = new[] { new { Name = "华东", Qty = 120 } }
});

// 2. docx → pdf（中文要嵌入 TrueType；默认做字形子集化）
var font = TrueTypePdfFont.FromFile(@"C:\Windows\Fonts\simhei.ttf");
var pdf = DocxToPdf.Convert(docx, font);
File.WriteAllBytes("report.pdf", pdf);
```

## 支持的 docx 内容

| 内容 | 说明 |
|---|---|
| 段落 | 字号、对齐（左/中/右）、段后距、自动换行、分页 |
| 标题样式 | `Heading1/2/3` 映射为 20/16/13pt |
| 文本样式 | 粗体、斜体、下划线、颜色 |
| 表格 | 表头（粗体）+ 数据行，自动换行、跨页 |
| 图片 | 内联图片（`w:drawing`），按 `wp:extent` 尺寸嵌入；PNG / JPEG |
| 中文 | TrueType 嵌入（Identity-H + ToUnicode）+ 字形子集化 |
| 页眉页脚 | 文字与页码 |
| 分页符 | `w:br w:type="page"` |

## 直接用 PdfDocument 排版

```csharp
var doc = new PdfDocument();
doc.Compress = true;
doc.Font = TrueTypePdfFont.FromFile(@"C:\Windows\Fonts\simhei.ttf");

doc.HeaderLeft = "XALL · 季度报告";
doc.FooterRight = "第 {page} 页 / 共 {pages} 页";

doc.Heading("一、核心指标", 1);
doc.Paragraph("营业收入：16,114.9 万元", 12, new PdfTextStyle(true, false, 0x1F3864));
doc.Paragraph("同比增长 18.6%", 10.5, new PdfTextStyle(false, true, 0x595959));
doc.Table(headers, rows, widths);
doc.Image(pngBytes, 300, 180, PdfImageFit.Contain);
doc.Save("direct.pdf");
```

| 能力 | 说明 |
|---|---|
| `PdfTextStyle` | `Bold` / `Italic` / `Underline` / `Color`（0xRRGGBB） |
| 页眉页脚 | `HeaderLeft/Center/Right`、`FooterLeft/Center/Right`，`{page}` / `{pages}` 占位 |
| 图片 | JPEG 透传；PNG 解码后 Flate 压缩；`Stretch` / `Contain` / `Cover` |
| 压缩 | `Compress = true`：内容流 + 字体流都走 FlateDecode |
| 字体 | 标准 Helvetica（粗体/斜体变体）或 TrueType（子集化，默认开启） |

## 已知限制

- 只做「流式近似」：不还原文本框、浮动对象、分栏、目录、脚注、SmartArt。
- 项目符号/编号不渲染（按普通段落输出），表格合并单元格/底色不还原。
- TrueType 的粗体/斜体是合成效果（描边加粗、矩阵倾斜），不是真正的字形变体。
- 页眉页脚只支持一行文字，不支持图片/表格。

## 示例

```powershell
dotnet build XPdf.sln -v q
& "samples\XPdf.Samples\bin\Debug\net452\XPdf.Samples.exe"
```

产物：`samples/output/template.docx`、`report.docx`、`report.pdf`（Word 模板链路）、
`direct.pdf`（直接排版，含 PNG 图表）。示例会打印两种链路覆盖的能力。

![直接排版](docs/images/direct.png)

完整的场景说明、两条链路和产物清单见 [`samples/README.md`](samples/README.md)。

> 实测：simhei 整份嵌入约 9.7MB，开启子集化后同一份报告约 100KB。

## 测试

```powershell
dotnet build XPdf.sln
& "tests\XPdf.Tests\bin\Debug\net452\XPdf.Tests.exe"
```

12 项：PDF 头/xref、换行分页、表格、JPEG、中文 TTF、docx→pdf、PNG、压缩、
粗体/斜体/颜色/下划线、页眉页脚、图片等比缩放、字体子集化。

## License

MIT
