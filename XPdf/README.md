# XPdf

> **Word 模板 → PDF**：先用 [XWord](../XWord/) 把数据填进 docx 模板，再交给 XPdf 排版成 PDF。
> 不调用 Office、不依赖 iText/PDFSharp，PDF 对象与字体嵌入全部自己实现。

![示例](docs/images/report.png)

目标框架：`net452`（.NET Framework 4.5.2）与 `netstandard2.0`。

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

// 2. docx → pdf（中文要嵌入 TrueType）
var font = TrueTypePdfFont.FromFile(@"C:\Windows\Fonts\simhei.ttf");
var pdf = DocxToPdf.Convert(docx, font);
File.WriteAllBytes("report.pdf", pdf);
```

## 支持的 docx 内容

| 内容 | 说明 |
|---|---|
| 段落 | 字号（`w:sz`）、对齐（左/中/右）、段后距、自动换行、分页 |
| 标题样式 | `Heading1/2/3` 映射为 20/16/13pt |
| 表格 | 表头 + 数据行，自动换行、跨页 |
| 分页符 | `w:br w:type="page"` |
| 中文 | 嵌入 TrueType（Identity-H + ToUnicode） |

## 已知限制

- **图片、页眉页脚、项目符号、目录、脚注暂不渲染**。
- 粗体/斜体目前按普通字重输出（字体不嵌入变体）。
- 不做字体子集化，嵌入完整 TTF，中文 PDF 约 9MB；需要小体积请后续加子集化。
- 复杂版式（文本框、浮动对象、分栏）不还原。

底层 `PdfDocument` 仍保留（A4 画布、文本、表格、JPEG、页码），`DocxToPdf` 是在它之上的 docx 解析层。

## 示例

```powershell
dotnet build XPdf.sln -v q
& "samples\XPdf.Samples\bin\Debug\net452\XPdf.Samples.exe"
```

产物：`samples/output/template.docx`、`report.docx`、`report.pdf`。

## 测试

```powershell
dotnet build XPdf.sln
& "tests\XPdf.Tests\bin\Debug\net452\XPdf.Tests.exe"
```

6 项：PDF 头/xref、换行分页、表格、JPEG、中文 TTF、docx→pdf。

## License

MIT
