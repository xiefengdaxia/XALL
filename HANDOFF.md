# HANDOFF —— XALL 交接说明

> 给下一个接手的人/AI。最后更新：2026-12-02。

## 1. 仓库与入口

- 本地：`D:\develop\XALL`
- 远程：https://github.com/xiefengdaxia/XALL （`main`）
- 总入口：`XALL.sln`（4 个库的 src/tests/samples，解决方案文件夹分组）
- 构建：`cd D:\develop\XALL; dotnet build XALL.sln -v q`

| 库 | 作用 | 测试 |
|---|---|---|
| XSlide | pptx 模板引擎：文本/表格/图片/超链接/内嵌附件/复制页/表格跨页 | 16 |
| XWord | docx 模板引擎：文本/表格/图片/页眉页脚 | 10 |
| XExcel | xlsx 模板引擎：单元格/行循环/合并单元格/多表 | 13 |
| XPdf | **docx → pdf**（XWord 填充后转 PDF，可嵌中文 TTF） | 6 |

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
- net452 下需要 `<Reference Include="WindowsBase" />`。
- 无 Office / COM / Interop 运行时依赖；Office 只用于生成示例模板/截图（作者侧）。
- 模板占位约定：`{{tag}}`、`{{User.Name}}`、`{{Amount:N2}}`、`{{Date:yyyy/MM/dd}}`。
- 表格行循环：行内 `{{Items.Prop}}`；`SlideRenderOptions.RowsPerSlide` 控制跨页续排。
- 图片占位必须是**固定尺寸形状**；PowerPoint 文本框默认 `spAutoFit` 会把高度压成 22pt（引擎会按图片比例兜底，但模板最好固定尺寸）。

## 3. 最近完成（2026-12-02）

- XSlide：表格按行数跨页（克隆页、插回原位、重复表头、空列表保留表头）。
- XSlide：文本/形状/表格单元格超链接（`XSlideHyperlink`）。
- XSlide：真·内嵌附件（`XSlideAttachment`）：自写 CFB + OLE `Package`（`\x01CompObj` + `\x01Ole10Native`），slide XML 用 `mc:AlternateContent` 的 Choice/Fallback。
- XSlide：图片占位高度修复（`XSlidePicture.Width/Height`、`a:spAutoFit` 兜底）。
- XPdf：新增 `DocxToPdf.Convert(docx, font)`，示例改为「Word 模板 → PDF」。
- 四个库都加了 `samples/`，产出真实文件；README 增加截图（`docs/images/`）。
- 修复：`TagFormat.Split` 改用**第一个冒号**（`{{T:HH:mm:ss}}` 不再被截断）；表格行标签支持中文键（`{{项目.名称}}`）。

## 4. 已知问题 / 未完成

### 4.1 功能缺口（详见 `docs/mini-software-gap.md`）

报告给了「必须补 / 值得补 / 不必补」三档，必须补约 8 人天，当前**尚未实施**，优先级最高的三条：

1. XWord 条件块（`{{if}}...{{endif}}`、`@if...@endif`）+ 表格行内逐行图片。
2. XExcel 数字/日期写回类型（现在统一写文本，不能参与 SUM/日期计算）+ `Render(Stream)`。
3. XSlide/XWord/XExcel 的 `{{T:HH:mm:ss}}` 与中文键修复**已做**，需在后续版本回归。

### 4.2 内嵌附件的边界

- 已用 PowerPoint COM 验证：生成文件可打开，`Shape.OLEFormat.ProgID == "Package"`。
- **未验证**双击后本机程序是否成功打开（自动化不了双击），需要人工点一次。
- `\x01Ole10Native` 里的路径是占位值 `C:\Temp\<文件名>`，不影响打开，但元数据不美观。
- 图标是内置通用 PNG；`OLEFormat.IconLabel` 为空（PowerPoint 用对象名显示）。
- 附件 > 约 28MB 会抛 `NotSupportedException`（只写了 1 个 FAT 扇区）。

### 4.3 XPdf（docx→pdf）边界

- 只渲染：段落（字号/对齐/段后距）、Heading1-3、表格、分页符、中文 TTF。
- **不渲染**：图片、页眉页脚、项目符号/编号、目录、脚注、文本框/浮动对象。
- 粗体/斜体未嵌入变体，按普通字重输出。
- 不做字体子集化：中文 PDF 约 9MB（simhei 全量嵌入）。
- 版式是「流式近似」，不保证与 Word 逐像素一致。

### 4.4 示例与截图

- 示例产物在 `*/samples/output/`（已 gitignore）。
- 截图生成方式（作者侧，未脚本化）：
  - pptx：PowerPoint COM 打开 → `Export(PNG)`；
  - docx/xlsx：Word/Excel COM 导出 PDF → PyMuPDF (`fitz`) 渲染 PNG；
  - pdf：PyMuPDF 直接渲染。
- `XSlide/samples/make-template.ps1` 需要本机 PowerPoint；文件是 UTF-8 **带 BOM**，否则 PowerShell 5.1 解析中文会报错。

## 5. 建议的下一步

1. 按 `docs/mini-software-gap.md` 的「必须补」逐条做，先 XWord 条件块、XExcel 数字/日期。
2. 人工验证附件双击（生成 `XSlide/samples/output/report.pptx` 里加一页 `{{Attach}}`）。
3. 把截图生成写成 `scripts/make-screenshots.ps1`（Office COM + PyMuPDF），避免手工。
4. XSlide 附件支持自定义 `progId`（Excel.Sheet.12 / Word.Document.12），当前统一 Package。
5. 考虑给 XPdf 加字体子集化，把中文 PDF 从 9MB 降到几百 KB。

## 6. 环境备注

- .NET SDK：8.0.400 / 10.0.103；`dotnet build` 可编 net452。
- Office 2016 已安装（PowerPoint/Word/Excel），只用于生成模板与截图。
- Python 3.13 + PyMuPDF 已装（`C:\Users\PC\AppData\Local\Microsoft\WindowsApps\python.exe`）。
- git 身份已配置（xiefeng / 1005928472@qq.com），HTTPS 凭据由 GCM 保存。
- 本机临时探针（可删）：`D:\Temp\opencode\olecheck`、`D:\Temp\opencode\ole`、`D:\Temp\opencode\cfbdump`。
