# XWord

> .NET 的 Word（docx）模板引擎，**不依赖 Office / COM / Interop**。
> 目标框架：`net452`（.NET Framework 4.5.2）与 `netstandard2.0`，与 XSlide 同一套设计。

![示例](docs/images/report.png)

## 安装

```bash
dotnet add package XWord
```

## 快速开始

```csharp
using XAll.XWord;

WordTemplate.SaveAsByTemplate("out.docx", "template.docx", new
{
    Title = "2026 年度服务报告",
    Date = new DateTime(2026, 12, 2),
    User = new { Name = "张三" },
    Items = new[]
    {
        new { Name = "华东", Qty = 120, Amount = 1234567.89m },
        new { Name = "华南", Qty = 98,  Amount = 987654.32m }
    }
});
```

## 模板语法

| 写法 | 作用 |
|---|---|
| `{{Title}}` | 文本替换；标签被 Word 拆到多个 `w:t` 也能拼回来，标签外格式保留 |
| `{{User.Name}}` | 多级路径，支持 `IDictionary`、POCO、匿名对象 |
| `{{Amount:N2}}` / `{{Date:yyyy年MM月dd日}}` | 格式化 |
| 表格行内 `{{Items.Name}}` | 按 `Items` 列表复制整行，保留行/单元格样式；空列表删模板行 |
| 段落里只有 `{{Photo}}` | 换成图片（`XWordPicture`，Path 或 Bytes） |

页眉、页脚里的普通标签也会被替换。

## 示例

```powershell
dotnet build XWord.sln -v q
& "samples\XWord.Samples\bin\Debug\net452\XWord.Samples.exe"
```

产物：`samples/output/template.docx`、`samples/output/report.docx`（可直接用 Word 打开）。

## 已知限制

- 不支持条件块 / 嵌套循环（`@if`、`@foreach`）——见 `docs/mini-software-gap.md` 的优先级。
- 图片只支持「段落文字正好是一个标签」的替换，不支持浮动排版。
- 表格线、合并单元格按模板原样保留，不自动重算。
- 不支持图表、SmartArt、域更新。

## 测试

```powershell
dotnet build XWord.sln
& "tests\XWord.Tests\bin\Debug\net452\XWord.Tests.exe"
```

10 项：跨 run、嵌套键、格式、POCO、表格行循环、空列表、表格内标签、图片、页眉页脚、schema 校验。

## License

MIT
