# XALL

四个「自己开发、自己测试」的 .NET 文档库，统一风格、统一约束：

| 解决方案 | 作用 | 依赖 | 目标框架 |
|---|---|---|---|
| [XSlide](XSlide/) | PPTX 模板引擎：文本 / 表格 / 图片 / 复制页 | DocumentFormat.OpenXml | net452 / netstandard2.0 |
| [XWord](XWord/) | DOCX 模板引擎：文本 / 表格 / 图片 / 页眉页脚 | DocumentFormat.OpenXml | net452 / netstandard2.0 |
| [XExcel](XExcel/) | XLSX 模板引擎：单元格 / 行循环 / 多表 | DocumentFormat.OpenXml | net452 / netstandard2.0 |
| [XPdf](XPdf/) | 从零生成 PDF：标题 / 段落 / 表格 / JPEG / 中文 | 无 | net452 / netstandard2.0 |

共同约定：

- **MIT**，无 Office / COM / Interop 依赖；
- 模板即最终稿，只做 Open XML / PDF 层面的替换，不重排样式；
- `net452` 是硬性基线（.NET Framework 4.5.2 可直接引用），同时提供 `netstandard2.0`；
- 每个解决方案自带 `tests/` 控制台测试（无 xUnit 依赖），退出码 0 表示通过；
- 源码 `LangVersion` 固定 7.3，避免新语法在 4.5.2 上不可用。

## 构建与测试

**总入口（推荐）**：

```powershell
cd D:\develop\XALL
dotnet build XALL.sln -v q
```

`XALL.sln` 用解决方案文件夹把四个库的 `src / tests / samples` 收在一起，共 9 个项目。

单个库：

```powershell
# XSlide
cd D:\develop\XALL\XSlide
dotnet build XSlide.sln -v q
& "tests\XSlide.Tests\bin\Debug\net452\XSlide.Tests.exe"

# XWord
cd D:\develop\XALL\XWord
dotnet build XWord.sln -v q
& "tests\XWord.Tests\bin\Debug\net452\XWord.Tests.exe"

# XExcel
cd D:\develop\XALL\XExcel
dotnet build XExcel.sln -v q
& "tests\XExcel.Tests\bin\Debug\net452\XExcel.Tests.exe"

# XPdf
cd D:\develop\XALL\XPdf
dotnet build XPdf.sln -v q
& "tests\XPdf.Tests\bin\Debug\net452\XPdf.Tests.exe"
```

XSlide 另外带一个示例，会生成可直接用 PowerPoint 打开的 pptx：

```powershell
& "XSlide\samples\XSlide.Samples\bin\Debug\net452\XSlide.Samples.exe"
```

## 版本说明

- 库版本 0.1.0，语义化版本从 0.x 起步。
- `DocumentFormat.OpenXml` 使用 3.5.1（含 `net40` 资产，可被 net452 引用）。

## License

MIT，见各解决方案下的 `LICENSE`。
