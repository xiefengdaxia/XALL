# XWord

**[English](README.en.md)** | 简体中文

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
    VIP = true,
    User = new { Name = "张三" },
    Items = new[]
    {
        new { Name = "华东", Qty = 120, Amount = 1234567.89m, Photo = new XWordPicture("a.png") },
        new { Name = "华南", Qty = 98,  Amount = 987654.32m, Photo = new XWordPicture("b.png") }
    }
});
```

也可以从流进、从流出（输入/输出流都不会被关闭）：

```csharp
using (var input = File.OpenRead("template.docx"))
using (var output = File.Create("out.docx"))
{
    WordTemplate.Render(input, output, data);
}
```

## 这个库适合什么

- **适合**：Word 版式已经定稿（合同、验收单、报告、通知），需要按数据批量生成；要求服务端/Linux 跑、不装 Office。
- **不适合**：从零自由排版、生成图表/SmartArt、做 Word 的所见即所得编辑器。
- 模板就是最终稿：只替换 `{{tag}}`、复制表格行/段落、替换图片，样式全部沿用模板。

## 模板语法

| 写法 | 作用 |
|---|---|
| `{{Title}}` | 文本替换；标签被 Word 拆到多个 `w:t` 也能拼回来，标签外格式保留 |
| `{{User.Name}}` | 多级路径，支持 `IDictionary`、POCO、匿名对象 |
| `{{Amount:N2}}` / `{{Date:yyyy年MM月dd日}}` | 格式化（冒号取第一个，`{{T:HH:mm:ss}}` 可用） |
| 表格行内 `{{Items.Name}}` | 按 `Items` 列表复制整行，保留行/单元格样式；空列表、`null` 都删模板行 |
| `{{Obj.Items.Name}}` | 嵌套路径列表键 |
| `{{Items.Photo}}`（表格行内） | 逐行换成图片，每个 `docPr` id 唯一 |
| 段落里只有 `{{Items}}`（`string[]`） | 按元素重复段落 |
| `{{if VIP}}…{{elseif X>1}}…{{else}}…{{endif}}` | 段落内条件（同一段、可嵌套），支持 `== != > >= < <=` |
| `@if(表达式)` … `@elseif` … `@else` … `@endif` | 跨段落条件块；条件为假整块删除 |
| 段落里只有 `{{Link}}` | 换成超链接（`XWordHyperLink`） |
| 段落里只有 `{{Title}}` | 换成彩色文字（`XWordColorText`，字体色 + 高亮底色） |

页眉、页脚里的文本/表格/图片/条件同样生效。

## 图片

```csharp
new XWordPicture("photo.png") { WidthEmu = 914400, HeightEmu = 685800 }   // 1in × 0.75in
new XWordPicture(bytes) { IsFloating = true }                             // 浮动（文字环绕）
```

## 缺失键与非标量

```csharp
// 默认：找不到的键输出空串
WordTemplate.Render(template, data);

// 严格模式：抛 TemplateKeyMissingException（带 Key 和段落位置）
WordTemplate.Render(template, data, new RenderOptions { ThrowOnMissingKey = true });
```

把 `List`、`byte[]`、字典直接写进正文会抛 `TemplateValueNotSupportedException`，
不再输出 `System.Collections.Generic.List...` 之类的类型名。

## 示例

```powershell
dotnet build XWord.sln -v q
& "samples\XWord.Samples\bin\Debug\net452\XWord.Samples.exe"
```

产物：`samples/output/template.docx`、`samples/output/report.docx`。
示例是一份 3 页的《项目服务验收报告》，覆盖上表全部能力。

![明细页](docs/images/detail.png)

![照片与签章](docs/images/photos.png)

完整的场景说明、页面结构和语法清单见 [`samples/README.md`](samples/README.md)。

## 已知限制

- 条件块 `@if` 必须各占一个段落（或整行）；行内条件用 `{{if}}`。
- 彩色文字/超链接只支持「整段只有一个标签」；夹在句子中间的标签按普通文本处理。
- 表格线、合并单元格按模板原样保留，不自动重算；不支持图表、SmartArt、域更新。
- 浮动图片是按段落定位的简化实现，不还原 Word 的全部环绕参数。

## 测试

```powershell
dotnet build XWord.sln
& "tests\XWord.Tests\bin\Debug\net452\XWord.Tests.exe"
```

24 项：跨 run、嵌套键、格式、POCO、表格行循环、空列表、表格内标签、图片、页眉页脚、
schema 校验、段落内条件、跨段落条件、行作用域条件、标量列表、嵌套列表、null 集合、
缺失键、非标量报错、逐行图片、浮动图片、彩色文字/超链接（正文与表格单元格）、Stream 重载。

## License

MIT
