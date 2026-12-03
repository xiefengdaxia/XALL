# XALL

**[English](README.en.md)** | 简体中文

四个「自己开发、自己测试」的 .NET 文档库，统一风格、统一约束：

| 解决方案 | 作用 | 依赖 | 目标框架 | 测试 |
|---|---|---|---|---|
| [XSlide](XSlide/) | PPTX 模板引擎：文本 / 表格 / 图片 / 超链接 / 内嵌附件（OLE）/ 复制页 / 表格跨页 | DocumentFormat.OpenXml | net452 / netstandard2.0 | 18 |
| [XWord](XWord/) | DOCX 模板引擎：文本 / 条件 / 列表 / 表格 / 逐行图片 / 彩色文字 / 超链接 / 页眉页脚 | DocumentFormat.OpenXml | net452 / netstandard2.0 | 24 |
| [XExcel](XExcel/) | XLSX 模板引擎：单元格 / 行循环 / 条件 / 数字日期类型 / 公式区间 / 合并单元格 / 多表 | DocumentFormat.OpenXml | net452 / netstandard2.0 | 22 |
| [XPdf](XPdf/) | **Word 模板 → PDF**：XWord 填充 docx，XPdf 排版成 PDF（中文子集化、PNG/JPEG、压缩） | OpenXml | net452 / netstandard2.0 | 12 |

共同约定：

- **MIT**，无 Office / COM / Interop 运行时依赖；
- 模板即最终稿，只做 Open XML / PDF 层面的替换，不重排样式；
- `net452` 是硬性基线（.NET Framework 4.5.2 可直接引用），同时提供 `netstandard2.0`；
- 每个库自带 `samples/`（生成真实文件，覆盖全部能力）和 `tests/`（控制台测试，无 xUnit 依赖）；
- 源码 `LangVersion` 固定 7.3。

## 四个库分别解决什么

**XSlide** — 把已经定稿的 PPT 版式变成模板：`{{tag}}` 文本、表格行循环、整页复制、表格跨页、
图片占位、形状超链接、真实 OLE 附件。适合周报/月报/经营汇报的批量产出。
[README](XSlide/README.md) · [示例](XSlide/samples/README.md)

**XWord** — docx 模板引擎：跨 run 文本、多级键、格式串、表格行循环、逐行图片、
段落内 `{{if}}` 与跨段 `@if`、标量列表、彩色文字、超链接、页眉页脚、Stream API。
适合合同、验收单、报告、通知。[README](XWord/README.md) · [示例](XWord/samples/README.md)

**XExcel** — xlsx 模板引擎：单元格填充、行循环、数字/日期按真实类型写入（可 SUM）、
单元格条件与整行 `@if`、`$=` 公式区间、合并单元格随行维护、多工作表。
适合台账、对账单、汇总表。[README](XExcel/README.md) · [示例](XExcel/samples/README.md)

**XPdf** — 两条链路：Word 模板 → docx → PDF；或直接用 `PdfDocument` 排版。
支持中文 TrueType 子集化、PNG/JPEG、粗体/斜体/颜色、页眉页脚、Flate 压缩。
适合批量生成可搜索的中文 PDF 报表。[README](XPdf/README.md) · [示例](XPdf/samples/README.md)

## 截图

| XSlide（经营分析汇报） | XWord（项目验收报告） | XExcel（销售台账） | XPdf（PDF 报告） |
|---|---|---|---|
| ![](docs/images/xslide.png) | ![](docs/images/xword.png) | ![](docs/images/xexcel.png) | ![](docs/images/xpdf.png) |
| ![](XSlide/docs/images/attachment.png) | ![](XWord/docs/images/photos.png) | ![](XExcel/docs/images/dashboard.png) | ![](XPdf/docs/images/direct.png) |
| 附件页（3 个 OLE 对象） | 逐行图片与签章 | 经营看板 | 直接排版 |

截图由 `scripts/make-screenshots.ps1` 自动生成（Office COM + PyMuPDF，作者侧一次性脚本）。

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

四个示例都是完整的业务场景，且覆盖各自库的全部能力：

- **XSlide**：10 页《2026 年度经营分析汇报》——封面、KPI、表格跨页、产品图、月份复制页、3 个带真实文件图标的 OLE 附件、超链接；
- **XWord**：3 页《项目服务验收报告》——封面信息表、页眉页脚、带样式的明细表、逐行现场照片、条件块、彩色文字与超链接；
- **XExcel**：《销售与费用台账》——合并标题、表头样式、数字/日期类型、行级与单元格条件、`SUM` 公式区间、两个工作表；
- **XPdf**：同一份 Word 模板转 PDF + 一份直接用 `PdfDocument` 排版的 PDF（彩色标题、表格、PNG 图表、页眉页脚、压缩、字体子集化）。

产物在各库 `samples/output/` 下，可直接用 Office / PDF 阅读器打开。

## 已知缺口

对照 mini-software（MiniExcel / MiniWord / MiniPdf）的差距与优先级见
[`docs/mini-software-gap.md`](docs/mini-software-gap.md)，续接说明见 [`HANDOFF.md`](HANDOFF.md)。

## License

MIT，见各解决方案下的 `LICENSE`。
