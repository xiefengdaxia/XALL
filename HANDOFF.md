# HANDOFF —— XALL 交接说明

> 给下一个接手的人/AI。最后更新：2026-12-03。

## 1. 仓库与入口

- 本地：`D:\develop\XALL`
- 远程：https://github.com/xiefengdaxia/XALL （`main`）
- 总入口：`XALL.sln`（4 个库的 src/tests/samples，解决方案文件夹分组）
- 构建：`cd D:\develop\XALL; dotnet build XALL.sln -v q`

| 库 | 作用 | 测试 |
|---|---|---|
| XSlide | pptx 模板引擎：文本/表格/图片/超链接/OLE 内嵌附件/复制页/表格跨页 | 18 |
| XWord | docx 模板引擎：文本/条件/列表/表格/逐行图片/彩色文字/超链接/页眉页脚 | 24 |
| XExcel | xlsx 模板引擎：单元格/行循环/条件/数字日期类型/公式区间/合并单元格/多表 | 22 |
| XPdf | **docx → pdf**（可嵌中文 TTF、PNG/JPEG、压缩、字体子集化） | 12 |

测试运行（net452 控制台，退出码 0 为通过）：

```powershell
& "D:\develop\XALL\XSlide\tests\XSlide.Tests\bin\Debug\net452\XSlide.Tests.exe"
& "D:\develop\XALL\XWord\tests\XWord.Tests\bin\Debug\net452\XWord.Tests.exe"
& "D:\develop\XALL\XExcel\tests\XExcel.Tests\bin\Debug\net452\XExcel.Tests.exe"
& "D:\develop\XALL\XPdf\tests\XPdf.Tests\bin\Debug\net452\XPdf.Tests.exe"
```

## 2. 关键技术约束

- 目标框架 `net452;netstandard2.0`，`LangVersion 7.3`（不要用 C# 8+ 语法）。
- `DocumentFormat.OpenXml 3.5.1`（带 net40 资产，**可直接给 net452 用**；不要退回 2.5）。
- net452 下需要 `<Reference Include="WindowsBase" />`；XPdf 还需要 `System.IO.Compression`。
- 无 Office / COM / Interop 运行时依赖；Office 只用于生成示例模板/截图（作者侧）。
- 模板占位约定：`{{tag}}`、`{{User.Name}}`、`{{Amount:N2}}`、`{{Date:yyyy/MM/dd}}`。
- 表格行循环：行内 `{{Items.Prop}}`；`SlideRenderOptions.RowsPerSlide` 控制跨页续排。
- 图片占位必须是**固定尺寸形状**；PowerPoint 文本框默认 `spAutoFit` 会把高度压成 22pt。
- XWord/XExcel 的 `TagFormat.Split` 取**第一个冒号**（`{{T:HH:mm:ss}}` 可用）。
- 表格/段落条件：XWord 同时支持 `{{if}}…{{endif}}`（段内）与 `@if…@endif`（跨段）；
  XExcel 支持单元格内 `{{if}}` 与整行 `@if`。

## 3. 最近完成（2026-12-03）

### 3.1 功能补齐（对应 `docs/mini-software-gap.md` §7.1 全部）

- XWord：段落内 `{{if}}/{{elseif}}/{{else}}/{{endif}}`、跨段落 `@if…@endif`（支持 `== != > >= < <=`、嵌套）。
- XWord：表格行内逐行图片（`docPr` 全篇唯一）、嵌套列表键 `{{Obj.Items.Name}}`、标量列表重复段落、
  浮动图片、彩色文字（`XWordColorText`）、超链接（`XWordHyperLink`）。
- XWord：null 集合与空集合一致删除模板行；`RenderOptions.ThrowOnMissingKey`；非标量值抛
  `TemplateValueNotSupportedException`；`Render(Stream)` / `SaveAsByTemplateAsync`。
- XExcel：数字/日期/布尔按真实单元格类型写入（可 `SUM`、可排序），格式串映射到 `numFmt`；
  单元格内 `{{if}}` 与整行 `@if`（删除行后压紧行号、收缩合并区域）；
  `$=SUM(B{{$enumrowstart}}:B{{$enumrowend}})` 公式区间；嵌套列表键；null 集合；
  `RenderOptions.ThrowOnMissingKey`；非标量值报错；`Render(Stream)` / 异步。
- XSlide：`XSlideAttachment.ProgId`（默认 Package；非 Package 时原样嵌入 OLE 复合文档，
  zip 文件配自定义 ProgId 会明确报错）；修复复制页插入顺序、`a:endParaRPr` 之后的 run 顺序。
- XPdf：PNG（灰度/RGB/调色板/Alpha）解码、内容流与字体流 FlateDecode、粗体/斜体/颜色/下划线、
  三段式页眉页脚 + `{page}/{pages}`、图片 `Contain/Cover`、TrueType 字形子集化
  （simhei 9.7MB → 约 100KB）、docx 内联图片与页眉页脚。

### 3.2 示例与截图（本次重点）

四个示例全部重写为**完整的业务场景**，并覆盖各自库的全部能力：

- `XSlide/samples`：《2026 年度经营分析汇报》，模板 7 页、成品 10 页（现代版式：封面装饰圆/品牌条、KPI 卡片、章节英文标签、圆角附件磁贴）。
  含封面、KPI、表格跨 2 页、产品图、月份复制页 3 页、**3 个真实 OLE 附件（CSV/TXT/ZIP，图标取 Windows 文件类型图标）**、3 个超链接。
  模板由 `samples/make-template.ps1` 用 PowerPoint 生成（已重新生成 `templates/template.pptx`）。
- `XWord/samples`：《项目服务验收报告》3 页（深蓝品牌条 + 文档控制条 + 三格指标 + 结论提示框 + 单列照片表）。含页眉页脚 + PAGE/NUMPAGES 域、封面信息表、
  带样式明细表、逐行现场照片（2 张/行）、段内条件与跨段条件、彩色“已验收”、超链接。
- `XExcel/samples`：《2026 年第一季度销售与费用台账》3 个工作表（新增「经营看板」：4 个 KPI 磁贴 + 8 列区域表 + 说明）。含合并标题、表头样式、
  数字/日期类型、行条件、单元格条件、`SUM` 公式区间、自动换页（fit-to-width）。
- `XPdf/samples`：两条链路——Word 模板 → docx → pdf；`PdfDocument` 直接排版
  （彩色标题、表格、PNG 图表、页眉页脚、压缩、字体子集化）。

新增 `scripts/make-screenshots.ps1`：跑四个示例 → Office COM 导出 → PyMuPDF 渲图 →
写入各库 `docs/images/` 与 `docs/images/overview`。README 截图已更新。

附件图标改为**真实文件类型图标**：示例用 `SHGetFileInfo + SHGetImageList(JUMBO)` 取 256px 图标，
裁剪透明边后通过 `IconBytes` 传入；CSV → Excel、TXT → 记事本、ZIP → 压缩包。

附件里的 CSV/TXT 改为**真正带 BOM 的 UTF-8**（`UTF8Encoding(true).GetBytes()` 不会输出 BOM，
必须拼 `GetPreamble()`）；否则中文 Windows 会按 GBK 打开，显示乱码。

每个库新增 `samples/README.md`（场景、页面/工作表结构、覆盖能力、产物清单）；
README 增加「这个库适合什么」、更多截图和示例入口。`make-screenshots.ps1` 还会额外产出
`kpi.png`、`attachment.png`、`detail.png`、`photos.png`、`expense.png`、`dashboard.png`。

### 3.3 验证

- 全解决方案 0 警告 0 错误；测试 18 / 24 / 22 / 12 全绿。
- PowerPoint COM 打开 `report.pptx`：10 页，3 个 `OLEFormat.ProgID == "Package"`；
  导出 PNG 逐页检查版式。
- Word/Excel COM 导出 PDF 检查版式：XWord 3 页、XExcel 2 页（横向、fit-to-width）。
- XPdf 输出用 PyMuPDF 渲染 + 取文本：中文可搜索（ToUnicode 正确），无重复行。

## 4. 已知问题 / 未完成

### 4.1 仍未做的能力（`docs/mini-software-gap.md` §7.2 中未实施项）

1. XExcel 单元格图片（`{{Logo}}` → `twoCellAnchor`，行展开时平移锚点）。
2. XExcel `@group` / `@merge` / 动态 Sheet（`$Items$`）。
3. XWord `{{foreach}}…{{endforeach}}` 列表套列表 + `Separator`。
4. XPdf 链接/书签（`/Annots`、`/Outlines`）与表格底色/斑马纹/合并单元格。
5. XWord/XExcel 的 `SaveAsByTemplateAsync` 只覆盖文件重载；`RenderAsync` 未加（渲染是 CPU 同步工作）。

### 4.2 内嵌附件的边界

- 已用 PowerPoint COM 生成“标准 Package 附件”作参照，逐字节对齐了 `\x01Ole10Native`。两个坑都已修复
  （2026-12-03，`OlePackage.cs`）：
  1. `00 00 03 00` 后的 4 字节**不是常量**，而是**临时路径 ANSI 字符串的长度（含结尾 0）**；
     写死会导致 Windows 解析错位，提取出的文件尾部多出若干字节（ZIP 因此报“文件损坏”）。
  2. 数据之后必须写 Unicode 尾部（临时路径/显示名/原始路径，长度=字符数）；
     缺这段会导致双击后文件名/内容错乱。
- 已做真实激活验证（`OLEFormat.Activate()`）：3 个附件提取出的字节数分别等于源文件
  （CSV 237 / TXT 473 / ZIP 17990），WinRAR 能正常打开 ZIP。
- 已复检：CFB 有效、`cbTotal`/`cbData` 正确、Unicode 尾部可解析到 EOF、嵌入字节与源文件一致。
- 附件 > 约 28MB 会抛 `NotSupportedException`（只写了 1 个 FAT 扇区）。
- 自定义 `ProgId` 只接受真正的 OLE 复合文档（`.xls/.doc/.msg`）；zip 格式必须用 `Package`。

### 4.3 XPdf（docx→pdf）边界

- 只做「流式近似」：不还原文本框、浮动对象、分栏、目录、脚注、SmartArt。
- 项目符号/编号按普通段落输出；表格合并单元格/底色不还原。
- TrueType 的粗体/斜体是合成效果（描边加粗、矩阵倾斜），不是真正的字形变体。
- 页眉页脚只支持一行文字，不支持图片/表格。

## 5. 建议的下一步

1. 人工验证附件双击（`XSlide/samples/output/report.pptx` 第 9 页的两个图标）。
2. 按 §4.1 的顺序补：XExcel 单元格图片 → `@group`/`@merge` → XWord `foreach` → XPdf 书签/链接。
3. 给 XWord/XExcel 加 `RenderAsync`（真异步只在文件 I/O，渲染仍同步）。
4. 把示例产物接入 CI（跑示例 + 打开校验 + 断言关键结构），避免只靠人工看截图。

## 6. 环境备注

- .NET SDK：8.0.400 / 10.0.103；`dotnet build` 可编 net452。
- Office 2016 已安装（PowerPoint/Word/Excel），只用于生成模板与截图。
- Python 3.13 + PyMuPDF 已装（`C:\Users\PC\AppData\Local\Microsoft\WindowsApps\python.exe`）。
- git 身份已配置（xiefeng / 1005928472@qq.com），HTTPS 凭据由 GCM 保存。
- 本机临时探针（可删）：`D:\Temp\opencode\olecheck`、`D:\Temp\opencode\ole`、`D:\Temp\opencode\cfbdump`。
