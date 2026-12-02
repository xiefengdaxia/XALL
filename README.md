# XALL

四个「自己开发、自己测试」的 .NET 文档库，统一风格、统一约束：

| 解决方案 | 作用 | 依赖 | 目标框架 | 测试 |
|---|---|---|---|---|
| [XSlide](XSlide/) | PPTX 模板引擎：文本 / 表格 / 图片 / 超链接 / 内嵌附件 / 复制页 / 表格跨页 | DocumentFormat.OpenXml | net452 / netstandard2.0 | 16 |
| [XWord](XWord/) | DOCX 模板引擎：文本 / 表格 / 图片 / 页眉页脚 | DocumentFormat.OpenXml | net452 / netstandard2.0 | 10 |
| [XExcel](XExcel/) | XLSX 模板引擎：单元格 / 行循环 / 合并单元格 / 多表 | DocumentFormat.OpenXml | net452 / netstandard2.0 | 13 |
| [XPdf](XPdf/) | **Word 模板 → PDF**：XWord 填充 docx，XPdf 排版成 PDF（可嵌中文 TTF） | OpenXml | net452 / netstandard2.0 | 6 |

共同约定：

- **MIT**，无 Office / COM / Interop 依赖；
- 模板即最终稿，只做 Open XML / PDF 层面的替换，不重排样式；
- `net452` 是硬性基线（.NET Framework 4.5.2 可直接引用），同时提供 `netstandard2.0`；
- 每个库自带 `samples/`（生成真实文件）和 `tests/`（控制台测试，无 xUnit 依赖）；
- 源码 `LangVersion` 固定 7.3。

## 截图

| XSlide | XWord | XExcel | XPdf |
|---|---|---|---|
| ![](XSlide/docs/images/table.png) | ![](XWord/docs/images/report.png) | ![](XExcel/docs/images/report.png) | ![](XPdf/docs/images/report.png) |

## 构建与测试

**总入口（推荐）**：

```powershell
cd D:\develop\XALL
dotnet build XALL.sln -v q
```

单个库：

```powershell
cd XSlide;  dotnet build XSlide.sln -v q;  & "tests\XSlide.Tests\bin\Debug\net452\XSlide.Tests.exe"
cd XWord;   dotnet build XWord.sln -v q;   & "tests\XWord.Tests\bin\Debug\net452\XWord.Tests.exe"
cd XExcel;  dotnet build XExcel.sln -v q;  & "tests\XExcel.Tests\bin\Debug\net452\XExcel.Tests.exe"
cd XPdf;    dotnet build XPdf.sln -v q;    & "tests\XPdf.Tests\bin\Debug\net452\XPdf.Tests.exe"
```

## 示例

```powershell
& "XSlide\samples\XSlide.Samples\bin\Debug\net452\XSlide.Samples.exe"
& "XWord\samples\XWord.Samples\bin\Debug\net452\XWord.Samples.exe"
& "XExcel\samples\XExcel.Samples\bin\Debug\net452\XExcel.Samples.exe"
& "XPdf\samples\XPdf.Samples\bin\Debug\net452\XPdf.Samples.exe"
```

产物在各库 `samples/output/` 下，可直接用 Office 打开。

## 已知缺口

对照 mini-software（MiniExcel / MiniWord / MiniPdf）的差距与优先级见
[`docs/mini-software-gap.md`](docs/mini-software-gap.md)，续接说明见 [`HANDOFF.md`](HANDOFF.md)。

## License

MIT，见各解决方案下的 `LICENSE`。
