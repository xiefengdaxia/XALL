# XPdf

> 一个从零写的 .NET PDF 生成器，**零第三方依赖**。
> 目标框架：`net452`（.NET Framework 4.5.2）与 `netstandard2.0`。

不调用 Office、不依赖 iText/PDFSharp，自己写 PDF 对象、xref 和内容流；中文通过嵌入 TrueType 字体（Identity-H）实现。

## 安装

```bash
dotnet add package XPdf
```

## 快速开始

```csharp
using XAll.XPdf;

var doc = new PdfDocument();          // A4
doc.Heading("季度经营报告", 1);
doc.Paragraph("本季度营业收入同比增长 18.6%，其中华东区贡献最大。", 12);

doc.Table(
    new[] { "区域", "收入", "同比" },
    new[]
    {
        new[] { "华东", "1,234 万", "+18.6%" },
        new[] { "华南", "987 万", "+9.1%" }
    },
    new[] { 150.0, 150.0, 150.0 });

doc.Save("report.pdf");
```

默认字体是 Helvetica（只支持西文）。**中文需要嵌入 TrueType**：

```csharp
doc.Font = TrueTypePdfFont.FromFile(@"C:\Windows\Fonts\simhei.ttf");
```

## API

| 成员 | 说明 |
|---|---|
| `new PdfDocument()` / `new PdfDocument(w, h)` | A4 或自定义页面 |
| `MarginLeft / Right / Top / Bottom` | 页边距，默认 56.7pt（2cm） |
| `Font` | `StandardPdfFont`（默认）或 `TrueTypePdfFont` |
| `AddPage()` | 手动换页 |
| `Heading(text, level)` | 1/2/3 级标题 |
| `Paragraph(text, size)` | 自动换行、自动分页 |
| `WriteLine(text, size)` | 单行（不换行） |
| `Space(h)` | 空白 |
| `Table(headers, rows, widths)` | 表头 + 数据行，自动换行、分页 |
| `Image(jpeg, w, h)` | 嵌入 JPEG（DCTDecode） |
| `ToArray()` / `Save(path)` | 输出 |

## 实现要点

- PDF 1.4，对象表 + xref + trailer 全部手写（`PdfObjectWriter`）。
- 字体：
  - 标准 14 字体之一 Helvetica + WinAnsi（无需嵌入，体积小）；
  - TrueType：解析 `cmap`（format 4/12）、`head`、`hhea`、`hmtx`、`maxp`，生成
    Type0 / CIDFontType2 / FontDescriptor / FontFile2 / CIDToGIDMap / ToUnicode。
- 文本用 `BT ... Tj ET`，位置用 `Tm`，换行在 C# 侧完成。
- 表格用线段 + 文本网格，行高按单元格内容计算。

## 已知限制

- **不做字体子集化**：嵌入完整 TTF，中文字体会让 PDF 增大到字体文件大小（simhei 约 9MB）。需要小体积请后续加子集化。
- 图片只支持 JPEG（PNG 需要额外解码，暂未实现）。
- 不支持 PDF/A、加密、书签、超链接、旋转。
- 标准字体只支持 WinAnsi（西文）；中文请务必设置 `TrueTypePdfFont`。

## 测试

```bash
dotnet build XPdf.sln
& "tests\XPdf.Tests\bin\Debug\net452\XPdf.Tests.exe"
```

覆盖：PDF 头/对象/xref、自动换行与分页、表格、JPEG、中文 TTF 嵌入（`/Identity-H`、`/FontFile2`、`/ToUnicode`）。

## License

MIT
