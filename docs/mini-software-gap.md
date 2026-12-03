# mini-software 三项目 vs XALL：功能 / 语法差距分析

- 分析日期：2026-12-02
- 分析对象：`XExcel`、`XWord`、`XPdf`（本地源码 0.1.0，`net452` + `netstandard2.0`，C# 7.3）
- 对照对象：`mini-software/MiniExcel`、`MiniWord`、`MiniPdf`
- 材料：三个仓库的 README / `README_V1.md` / release notes / `.csproj` / 关键源码；本地三个库的全部 `src` 与 `tests`
- 拉取时点：MiniExcel `master`（tree `ffc3059`）、MiniWord `main`（tree `3d0ac9f`）、MiniPdf `main`（`csproj` 0.1.0），2026-12-02
- 约束：本次**只读**，未修改任何 `.cs/.csproj/README`，未提交 git；下文“缺”均指“公开文档或源码中没有对应实现”，不是“不可能实现”

> 结论基于源码阅读与官方 README，未做跨库 A/B 实测。凡“MiniExcel 是否也维护合并单元格”这类 README 未写明的问题，均标注为“待实测”，不当作结论。

---

## 0. 实施状态（2026-12-03 更新）

§7.1「必须补」已全部落地，并有回归用例：

| ID | 状态 | 落地位置 |
|---|---|---|
| M1 XWord 条件 | ✅ | `XWord/src/ConditionFiller.cs`、`ConditionEvaluator.cs`、`TextFiller.FillConditions` |
| M2 XExcel 数字/日期类型 | ✅ | `XExcel/src/CellText.WriteValue`、`NumberFormats.cs` |
| M3 XWord 表格行内图片 | ✅ | `XWord/src/TableFiller.FillRow` + `PictureFiller.FillRow` |
| M4 缺失键策略 | ✅ | 两个库的 `RenderOptions.ThrowOnMissingKey` + `TemplateKeyMissingException` |
| M5 Stream 重载 | ✅ | `WordTemplate` / `ExcelTemplate` 的 `Render(Stream…)` + `SaveAsByTemplateAsync` |
| M6 冒号解析 | ✅ | 两个 `TagFormat.Split` 取第一个冒号 |
| M7 中文表头键 | ✅ | `TableFiller` / `RowExpander` 改为任意非空键 + `.` |
| M8 null/空集合 | ✅ | 两库都统一为「删除模板行」 |
| M9 非标量防护 | ✅ | `TagFormat.IsCollection` + `TemplateValueNotSupportedException` |

§7.2 中已顺手完成：V-01（XExcel 条件行 + 单元格内条件）、V-03（`$=` 公式区间）、
V-08（彩色文字）、V-09（超链接）、V-10（浮动图片）、V-11（标量列表/嵌套路径）、
V-12（文件异步）、V-13（PNG）、V-14（Flate 压缩）、V-15（字体子集化）、
V-16（粗体/斜体/颜色/下划线）、V-18（页眉页脚）、V-20（图片等比缩放）。

仍未做：V-02（XExcel 单元格图片）、V-04/V-05（分组/纵向合并）、V-06（动态 Sheet）、
V-07（Word `foreach` 嵌套列表）、V-17（PDF 链接/书签）、V-19（PDF 表格样式）。

---

## 1. 摘要（先看这里）

1. **三者定位不同，不能按同一维度比**：MiniExcel 是通用 xlsx/CSV 读写 + 模板；MiniWord 是 docx 模板；**MiniPdf 是 Office→PDF 转换器**（xlsx/docx/pptx → PDF），不是 PDF 排版库。XPdf 与 MiniPdf 不是竞品。
2. **Word 模板语法落后一代**：MiniWord 已有条件（`@if`/`{{if}}`，含 foreach/表格内）、列表套列表、逐词颜色、超链接、浮动图片、表格内图片；XWord 只有“文本 + 表格行循环 + 整段图片 + 页眉页脚”。
3. **Excel 模板语法落后半代**：缺条件、`@group`、`@merge`、公式区间、动态 Sheet、单元格图片；强项是合并单元格随行维护与 `{{tag:format}}`。
4. **API 短板集中在“接不上 Web/大文件”**：XExcel/XWord 都只有 `byte[]` 入口和 `SaveAsByTemplate`，没有 Stream 重载、没有异步；XExcel 把数字/日期一律写成文本，公式和汇总会失效。
5. **还有六处会静默产出错误结果的自身缺陷**（与 mini-software 无关，但优先级高于大多数新功能）：`{{T:HH:mm:ss}}` 冒号解析错、XWord 中文表头键不触发行循环、同一行第二个列表被忽略/裸标签输出类型名、表格行内图片变成类型名、数字写成文本、null 集合留下空行（见 §6）。
6. **不要照着补成 MiniExcel**：通用 xlsx 读写、CSV、DataTable/Dapper、流式低内存是 MiniExcel 十年积累的核心竞争力，不属于 XExcel 的产品边界。

---

## 2. 对照基线与定位

| 项 | MiniExcel | MiniWord | MiniPdf | XExcel | XWord | XPdf |
|---|---|---|---|---|---|---|
| 定位 | xlsx/CSV 读写 + 模板填充 | docx 模板填充 | xlsx/docx/pptx → PDF | xlsx 模板填充 | docx 模板填充 | 编程式 PDF 生成 |
| 版本（对照时） | 2.0.1（master） | 0.9.1（main） | 0.1.0（main） | 0.1.0 | 0.1.0 | 0.1.0 |
| 许可 | Apache-2.0 | Apache-2.0 | Apache-2.0 | MIT | MIT | MIT |
| TFM | `netstandard2.0;net8;net9;net10;net11` | `net45;netstandard2.0` | `netstandard2.0;net462;net6;net8;net9` | `net452;netstandard2.0` | `net452;netstandard2.0` | `net452;netstandard2.0` |
| 第三方依赖 | 无 Office/OpenXML 依赖，自写 XML；netstandard2.0 另引 Bcl 兼容包 | DocumentFormat.OpenXml `[3.1.1,4.0)` | `System.Drawing.Common 8.0.0`（net462 用 System.Drawing） | DocumentFormat.OpenXml 3.5.1 | DocumentFormat.OpenXml 3.5.1 | **无** |
| 对外入口 | `MiniExcelV2.Importers/Exporters/Templaters`（v2）；v1 为 `MiniExcel.Query/SaveAs/SaveAsByTemplate` | `MiniWord.SaveAsByTemplate` | `MiniPdf.ConvertToPdf` | `ExcelTemplate.Render/SaveAsByTemplate` | `WordTemplate.Render/SaveAsByTemplate` | `PdfDocument.*` |

关键读到的文档章节：

- MiniExcel：README `#docs-import`、`#docs-export`、`#docs-template`（§1–13）、`#docs-csv`、`#docs-attributes`、`#docs-mapping`；`README_V1.md` 的 Async / CSV / AddPicture / MergeSameCells。
- MiniWord：README `#tags`（Text / Image / List / Table / List inside list / If / ColorText / HyperLink）与 `release-note/README.md`（0.3.0 表格、0.4.0 页眉页脚、0.6.0 超链接+颜色、0.7.0 嵌套列表+逐词颜色、0.8.0 单段落 if、0.9.0 async/浮动图片/多级属性）。
- MiniPdf：README 与 `documents/README.nuget.md` 的 Features / Conversion Options / Low-memory。

---

## 3. 模板语法差距

### 3.1 XExcel vs MiniExcel

| # | 能力 | MiniExcel 参考写法 | XExcel 现状（证据） | 判定 |
|---|---|---|---|---|
| X-01 | 单元格标签 | `{{Name}}` | 支持，`CellFiller.TagRegex`（`CellFiller.cs:12`） | 持平 |
| X-02 | 多级键 | `{{Company.Name}}`（v2 支持嵌套） | 支持，`ValueResolver.Resolve` 按 `.` 拆分（`ValueResolver.cs:34`） | 持平 |
| X-03 | 标签内格式化 | 文档未记录模板内 `key:format`；导出用 `[MiniExcelFormat]` 属性 | 支持 `{{Amount:N2}}`、`{{Date:yyyy/MM/dd}}`；但冒号取**最后一个**，`{{T:HH:mm:ss}}` 会解析错（`ValueResolver.cs:147`） | **我方优势 + 有缺陷** |
| X-04 | 集合行循环 | `{{employees.name}}`，以同列第一个 `IEnumerable` 为基准 | 支持，`RowExpander.TryFindList`（`RowExpander.cs:15`） | 持平 |
| X-05 | 一行多个列表 | 按列独立展开 | 只按第一个列表展开；其余 `{{B.Y}}` 静默为空，若写 `{{B}}` 则输出 `System.Collections.Generic.List...`（`RowExpander.cs:38` + `ValueResolver.cs:176`） | **缺（且会脏输出）** |
| X-06 | 条件渲染 | 单元格内 `@if(name == Jack)` / `@elseif` / `@else` / `@endif`（README §Template 7） | 无（全库无 `endif`） | **缺** |
| X-07 | 分组 | `@group` / `@header`（README §Template 6） | 无 | **缺** |
| X-08 | 相同值纵向合并 | `@merge` / `@endmerge` / `@mergelimit` + `MergeSameCells`（README §Template 8） | 无；只维护模板里已有的 `MergeCells`（`MergeHelper.cs`） | **缺** |
| X-09 | 公式区间 | `$=SUM(C{{$enumrowstart}}:C{{$enumrowend}})`，`$` 前缀渲染时去掉（README §Template 10） | 无；公式原样保留，行号变化后引用失效（README“已知限制”已承认） | **缺** |
| X-10 | 动态工作表 | 模板 Sheet 名写 `$property$`，按集合逐项生成；`SheetName` 决定页名（README §Template 12） | 无；只处理已有 Sheet（`SheetRenderer.RenderAll`） | **缺** |
| X-11 | 单元格图片 | 标签值是 `byte[]` 且识别为 PNG/JPEG/GIF/BMP/TIFF 时插入锚定图片（README §Template 13） | 无；`byte[]` 经 `Convert.ToString` 输出 `System.Byte[]` | **缺（且会脏输出）** |
| X-12 | 缺失键策略 | `IgnoreTemplateParameterMissing = false` 可抛异常（README §Template 11） | 永远输出空串，无开关 | **缺策略** |
| X-13 | 多工作表 | 全部处理 | 全部处理（`SheetRenderer.RenderAll`） | 持平 |
| X-14 | 行展开后的合并单元格 | README 未描述；是否随行平移需实测 | 有明确实现 + 测试（`MergeHelper.Rewrite`、`Tests.cs` 第 10/11 项） | 待实测，文档层面我方更明确 |
| X-15 | DataTable / DapperRow 作为列表源 | 支持 | 只认 `IEnumerable`；`DataTable` 不行（`RowExpander.AsList`） | 不必补（见 §7.3） |

### 3.2 XWord vs MiniWord

| # | 能力 | MiniWord 参考写法 | XWord 现状（证据） | 判定 |
|---|---|---|---|---|
| W-01 | 文本 / 多级键 / 跨 run | `{{Tag}}`、`{{Obj.A.B.C}}`（0.6.0 / 0.9.0） | 支持，且能把拆到多个 `<w:t>` 的标签拼回来（`TextFiller.Fill`） | 持平 |
| W-02 | 标签内格式化 | 无模板内格式化；DateTime 固定 `yyyy-MM-dd HH:mm:ss`（0.3.0） | 支持 `{{Amount:N2}}`；冒号同样取最后一个（`ValueResolver.cs:165`） | 我方优势 + 有缺陷 |
| W-03 | 表格行循环 | 表格单元格写 `{{Items.Prop}}`，值给 `IEnumerable<Dictionary>` | 支持，`TableFiller`；`CloneNode(true)` 保留行高/底纹/边框 | 持平 |
| W-04 | 中文 / Unicode 键做行循环 | 表格正则只要求“有 `.`”，中文键可用 | 正则限定 `[A-Za-z_][A-Za-z0-9_]*`（`TableFiller.cs:18`），`{{项目.名称}}` **不触发展开**，值静默丢成空 | **缺（中文场景致命）** |
| W-05 | 多级路径列表 | `Obj.objA.List.Prop1`（0.9.0） | 只把第一段当列表键（`TableFiller.cs:38`），`{{Obj.Items.Name}}` 不展开 | **缺** |
| W-06 | 标量列表 / 段落重复 | `string[]` / `IList<string>` → 生成多行（0.2.0） | 表格行正则要求 `.`，`{{Items}}` 不展开；段落没有“重复”语法 | **缺** |
| W-07 | 条件 | 多段落 `@if(...) ... @endif`；单段落/foreach 内 `{{if ... endif}}`（0.7/0.8） | 无 | **缺** |
| W-08 | 列表套列表 | `IEnumerable<MiniWordForeach>` + `{{foreach ... endforeach}}` + `Separator`（0.7） | 无 | **缺** |
| W-09 | 图片 | 段落图片 + **表格单元格内逐行图片**（README Table 示例） | 段落整段替换；**表格行内的图片标签先被 `PictureFiller` 用根作用域解析为 null，随后 `TextFiller` 把 `XWordPicture` 转成类型名写进单元格**（`WordTemplate.cs:77-78`） | **缺（常见报销单场景）** |
| W-10 | 浮动图片 | 0.9.0 扩展，可浮于文字 | 只有 Inline Drawing（`PictureFiller`） | **缺** |
| W-11 | 颜色 / 高亮 | `MiniWordColorText { Text, FontColor, HighlightColor }`，可逐词（0.6/0.7） | 无 | **缺** |
| W-12 | 超链接 | `MiniWordHyperLink { Url, Text }`（0.6） | 无 | **缺** |
| W-13 | 页眉 / 页脚 | 0.4.0 支持 | 支持，且文本/表格/图片都生效（`WordTemplate.FillPart`） | 持平 |
| W-14 | 值内换行 | 0.2.0 支持多换行 | `\n` 原样进 `<w:t>`，Word 不换行（README“限制”） | **缺** |
| W-15 | 未定义标签的容错 | 0.9.0 对未定义标签有显式处理（release note #75） | 永远空串，无开关/无条件语义 | 缺策略（并入 M4） |
| W-16 | 输入/输出形态 | path / `byte[]` / `Stream`；异步 + `CancellationToken`（0.9） | `byte[]` 进、`byte[]` 出、path 落盘；无 Stream/异步 | **缺 API** |

### 3.3 XPdf vs MiniPdf（不是同类，列事实）

MiniPdf 的公开 API 只有 `ConvertToPdf(...)`：输入 xlsx/docx/pptx，输出 PDF；没有“在代码里逐段排版”的 API。下表只说明“如果目标是 Office→PDF，XPdf 完全没有；如果目标是数据→PDF，MiniPdf 不提供”。

| 能力 | MiniPdf | XPdf |
|---|---|---|
| 输入 xlsx | 支持（可选 Sheet、`SheetIndexes`） | 不支持 |
| 输入 docx | 支持（`PageSize`、`Margins`） | 不支持 |
| 输入 pptx | 支持 | 不支持 |
| 输入 HTML/Markdown | 不支持 | 不支持 |
| 编程式排版（标题/段落/表格/图片） | 不提供 | 提供 |
| 页面尺寸/边距 | 选项控制 | `PdfDocument(w,h)` + 四个 margin |
| 横向 / 适页缩放 / 打印比例 | `Landscape`、`FitToPage`、`PrintScale`、`RowsPerPage` | 无 |
| 内容流压缩 | `Compress` | 无（明文内容流） |
| 低内存/分页落盘 | `LowMemory`（仅简单表格，很多特性会抛 `NotSupportedException`） | 全内存 |
| 字体 | `RegisterFont`（ttf/ttc）+ 系统字体 | `StandardPdfFont` / `TrueTypePdfFont`，无 fallback、无子集 |
| 图片 | Office 内图片 | 仅 JPEG（DCTDecode） |
| 链接/书签/加密/PDF-A | 未见文档 | 无 |
| PDF 1.4 | 是 | 是 |
| CLI / NativeAOT | 有 | 无 |
| TFM | `netstandard2.0;net462;net6;net8;net9` | `net452;netstandard2.0` |
| 依赖 | `System.Drawing.Common` | 无 |

---

## 4. API 能力差距（只列“有/无”与影响）

### 4.1 XExcel

| 能力 | MiniExcel | XExcel | 影响 |
|---|---|---|---|
| 读 xlsx → `IEnumerable<T>` / dynamic / `DataTable` | `Query<T>`、`Query`、`QueryAsDataTable`、`QueryRange`、`startCell` | 无 | 模板引擎不需要；不要补 |
| 读 Sheet 名 / 列名 / 注释 / 单元格元数据 | `GetSheetNames`、`GetColumnNames`、`RetrieveComments`、`QueryCellsWithMetadata` | 无 | 诊断/校验场景有用，非核心 |
| 从 POCO/字典/IDataReader 直接导出 xlsx | `SaveAs`、多 Sheet、`InsertSheet`、`AddPicture` | 无（只能走模板） | 不属于 XExcel 定位 |
| CSV 读写/互转/追加 | `CsvImporter/Exporter`、`MiniExcelConverter`、`Append` | 无 | 不补 |
| 流式/低内存 | 逐行流式、SST 磁盘缓存（5MB 阈值）、`FastMode`、`BufferSize` | DOM 全量（OpenXML SDK） | 架构级差距，不补 |
| 异步 | `QueryAsync`、`SaveAsAsync`、`SaveAsByTemplateAsync`、`IAsyncEnumerable`、`CancellationToken` | 无 | 仅文件 I/O 有意义；见 §7.2 |
| Stream 重载 | 全 API 支持 Stream | 只有 `byte[]` / 文件路径 | **必须补**（Web 下载/上传） |
| 样式/列宽/隐藏/冻结/AutoFilter/表格样式 | 属性 + `OpenXmlConfiguration` | 只能沿用模板样式，无运行时样式 API | 非核心 |
| Fluent 单元格映射 | `MappingRegistry`、`ToCell`、`WithFormula`、`WithFormat` | 无 | 不补 |
| Culture 配置 | `Configuration.Culture` | 写死 `CurrentCulture` | 可选（0.5d） |
| 数字/日期保持类型 | 导出时按类型写 `CellValue` | **永远写 InlineString**（`CellText.cs:55`） | **必须补** |
| 公式/图表/条件格式/数据验证/ListObject/超链接随行平移 | 部分（公式区间标记） | 无（README 已列出） | 按需，见 §7.2 |

### 4.2 XWord

| 能力 | MiniWord | XWord | 影响 |
|---|---|---|---|
| 输出到 Stream | 有 | 无 | 必须补 |
| 异步 + `CancellationToken` | 0.9.0 有 | 无 | 文件场景值得补 |
| 页眉/页脚 | 有 | 有 | 持平 |
| 图片（段落/表格行/浮动） | 三种 | 仅段落 Inline | 见 §3.2 |
| 超链接/颜色 | 有 | 无 | 见 §3.2 |
| 多级属性、嵌套列表 | 有 | 部分 | 见 §3.2 |
| 内容控件 `w:sdt` / 文本框内标签 / 脚注尾注 | 未见文档 | 不处理（README 已声明） | 暂不补 |
| 模板字节缓存/并发 | 无明确文档 | 无（每次 `File.ReadAllBytes`） | 可选 |

### 4.3 XPdf

| 能力 | MiniPdf | XPdf | 影响 |
|---|---|---|---|
| PNG/GIF/BMP 图片 | 由 Office 图片管线 | 仅 JPEG | 高频需求，值得补 |
| 内容流 Flate 压缩 | `Compress` | 无 | 体积/传输，值得补 |
| 字体子集化 | 字体嵌入由转换器管理 | 整份 TTF 嵌入（simhei ≈ 9MB） | 值得补（或先压缩字体流） |
| 粗体/斜体/下划线/颜色 | 文档样式 | 无（只有字号） | 报表最低要求，值得补 |
| 页眉/页脚（每页） | 文档自带 | 只有页脚页码 | 值得补 |
| 链接/书签/大纲 | 未见 | 无 | 按需 |
| 表格合并单元格/底色/斑马纹 | 由 xlsx 样式 | 无（只有线框 + 文本） | 按需 |
| 加密/PDF-A/Tagged PDF | 未见 | 无 | 合规驱动再做 |
| 异步 | 无（同步 API） | 纯内存同步 | 双方都没有，不必补 |

---

## 5. 我们**有**而它们没有（客观，不吹）

| # | 点 | 证据 | 说明 |
|---|---|---|---|
| A-01 | `net452` 开箱可用 | `XExcel.csproj` / `XWord.csproj` / `XPdf.csproj` 的 `TargetFrameworks` | MiniExcel v2 最低 `netstandard2.0`（.NET Framework 需 4.6.1+，不支持 net452）；MiniWord 支持 net45；MiniPdf 从 `netstandard2.0`/`net462` 起。老 .NET Framework 站点是真实差异 |
| A-02 | 标签内 `.NET` 格式串 `{{Amount:N2}}`、`{{Date:yyyy/MM/dd}}` | `TagFormat`（XExcel/XWord 各一份） | MiniExcel/MiniWord 文档均未记录模板内格式化；MiniWord 的 DateTime 固定格式。注意 §6 的冒号缺陷 |
| A-03 | xlsx 行展开时维护合并单元格 | `MergeHelper.Snapshot/Rewrite` + `XExcel.Tests` 第 10/11 项 | MiniExcel 文档只提供 `MergeSameCells` 后处理，未描述“行展开时平移/复制合并区域”；是否等价需实测，不宜宣称对方没有 |
| A-04 | 写入后清理 SST 中残留标签 | `SharedStringCleaner.Clean` | 避免下游读取时再看到 `{{...}}`；属实现差异，不算功能优势，列出仅为完整性 |
| A-05 | Word 跨 run 标签只替换命中区间，保留区间外 run 格式 | `TextFiller.Replace` + `KeepsFormattingAndSpaces` 用例 | MiniWord 也做了拆标签合并（0.3.0），因此只能算“不落下风”，不算独有 |
| A-06 | XPdf 真正零第三方依赖 + 编程式排版 | `XPdf.csproj` 无 `PackageReference`；`PdfDocument` 公共 API | MiniPdf 依赖 `System.Drawing.Common`，且只做转换；需要“数据→PDF”且不想引入图形库时，XPdf 有独立价值 |
| A-07 | XPdf 默认中文页码“第 N 页 / 共 M 页”、2cm 页边距、自定义页面构造 | `PdfDocument.cs:32-38`、`:178` | 小便利，不构成壁垒 |
| A-08 | XSlide（pptx 模板引擎） | `XSlide/src` | mini-software 没有 pptx 模板引擎；MiniPdf 只把 pptx 转 PDF。超出本次三库范围，仅记录 |
| A-09 | MIT 许可 | 三个 `csproj` | 比 Apache-2.0 更宽松；但**不能**据此把 Apache-2.0 源码抄进 MIT 项目，只能按功能重写 |

---

## 6. 我们自己的缺陷（不是“差距”，但优先级更高）

这几条是阅读源码时确认的行为，会**静默产出错误结果**，建议先于大多数新功能修。

| # | 缺陷 | 触发方式 | 现状证据 | 影响 | 修复量 |
|---|---|---|---|---|---|
| B-01 | 格式串里的冒号被当成“键/格式分隔符” | `{{T:HH:mm:ss}}`、`{{Date:yyyy-MM-ddTHH:mm:ss}}` | `TagFormat.Split` 用 `LastIndexOf(':')`（`XExcel/ValueResolver.cs:147`、`XWord/ValueResolver.cs:165`） | 键变成 `T:HH:mm`，取不到值 → 空串；时间格式基本不可用 | 0.5d |
| B-02 | XWord 表格行循环只认 ASCII 键 | `{{项目.名称}}`、`{{订单.金额}}` | `TableFiller.cs:18` 正则 `[A-Za-z_][A-Za-z0-9_]*` | 中文模板的行循环不展开，整列静默为空（中文项目高概率踩） | 0.5d |
| B-03 | 同一行第二个列表 / `byte[]` / 非标量输出类型名 | 一行里写 `{{A.X}}` 和 `{{B.Y}}`（B 列为空）；写 `{{B}}` 或 `{{Blob}}` 给 `byte[]` 时输出类型名 | `RowExpander` 只取第一个列表（`:38`）；`TagFormat.Format` → `Convert.ToString`（`:176`） | 成品出现 `System.Collections.Generic.List...` / `System.Byte[]`，比留空更糟 | 0.5d |
| B-04 | XWord 表格行内的图片变成类型名 | 表格模板行写 `{{Items.Photo}}`，值给 `XWordPicture` | `WordTemplate.FillPart` 先 `PictureFiller` 再 `TableFiller`（`:77-78`）：图片阶段用根作用域解析不到列表项，文本阶段把 `XWordPicture` 走 `Convert.ToString` | 报销单/商品明细的逐行图片变成 `XAll.XWord.XWordPicture` 文本 | 0.5d |
| B-05 | 数字/日期写成文本 | 任意数值标签 | `CellText.Write` 固定 `CellValues.InlineString`（`:55`） | Excel 不参与 `SUM`、显示绿色三角、不能排序/筛选数值 | 2.0d |
| B-06 | null 集合与空集合行为不一致 | `Items = null` vs `Items = new object[0]` | XExcel：`AsList(null)` 返回 null → 不展开（`RowExpander.cs:35-39`）；空集合则删除模板行。XWord：`raw == null` 直接 `continue`（`TableFiller.cs:40`）；空集合删除行 | null（数据库常见）留下一行空白；空集合不留，成品行数不可预测 | 0.5d |

> B-01/B-02/B-03/B-06 分别以 M6/M7/M9/M8 进入 §7.1；B-04/B-05 本身是功能缺口（M3/M2）。

---

## 7. 优先级与工作量

估算前提：1 人、熟悉 OpenXML、含单元测试与 `OpenXmlValidator` 用例、不含文档/示例；最小粒度 0.5 天。

### 7.1 必须补（合计 8.0 人天）

| ID | 项目 | 内容（落到具体 API/语法） | 主要改动点 | 工作量 |
|---|---|---|---|---|
| M1 | XWord 条件 | `{{if Amount > 1000}}...{{elseif VIP}}...{{else}}...{{endif}}`（段落内，支持 `== != > >= < <=`、bool/null）；`@if(...) / @elseif / @else / @endif`（跨段落）。表格行内按行作用域判断 | 新增 `ConditionFiller`；复用 `TextFiller.Layout` 处理跨 run；在 `WordTemplate.FillPart` 中先展开表格，再统一执行条件（表格内条件自然拿到行作用域） | 2.0d |
| M2 | XExcel 数字/日期类型 | `{{Amount}}` 值为 `decimal/double/int` 时写数值单元格（不写 `t`，只写 `<v>`）；`DateTime` 写 Excel 序列值并挂日期 `numFmt`；`{{Amount:N2}}` 映射到内置 `numFmtId` 或自定义 `numFmt` | `CellText.Write` 增加类型分支；`CellFiller` 传原值与格式；`Stylesheet` 增 `numFmt` 去重；保留 `StyleIndex` | 2.0d |
| M3 | XWord 表格行内图片 | `{{Items.Photo}}` 在复制出的每一行替换为 Inline Drawing，宽高可逐项指定 | `TableFiller.FillRow` 内按行作用域调用 `PictureFiller`；每个 `docPr` 唯一 id；part 关系按行创建 | 0.5d |
| M4 | 缺失键策略 | `RenderOptions { ThrowOnMissingKey = true }`（或 `TemplateOptions`），异常带 `Key` 与单元格/段落位置；默认仍为空串 | `ValueResolver` 增加“未命中回调”；XExcel 在 `CellFiller` 传单元格引用，XWord 在 `TextFiller` 传段落 | 0.5d |
| M5 | Stream 重载 | `byte[] Render(Stream template, object data)`、`void Render(Stream template, Stream output, object data)`、`void SaveAsByTemplate(Stream output, string templatePath, object data)`；XExcel/XWord 各一套，不改现有 `byte[]` 签名 | 两个入口类各加 2~3 个重载；复用现有 `MemoryStream` 逻辑；保证输入/输出流不被关闭 | 1.0d |
| M6 | 冒号解析修复（B-01） | `{{T:HH:mm:ss}}` → key `T`、format `HH:mm:ss`；键不含冒号，取**第一个**冒号；如需字面冒号用 `\:` | `TagFormat.Split`（两份）；补 `TagFormat` 单测 | 0.5d |
| M7 | 中文表头键（B-02） | `{{项目.名称}}` 正常触发表格行循环 | `TableFiller.ListTag` 改为“第一段任意非空字符 + `.`”；补中文用例 | 0.5d |
| M8 | null/空集合语义统一（B-06） | 约定 `null` 与空集合都删除模板行（或都保留，二选一并写进 README）；XExcel/XWord 行为一致 | `RowExpander.TryFindList` 区分“键不存在”与“值为 null”；`TableFiller` 对 null 走与空集合相同的删除分支 | 0.5d |
| M9 | 非标量值防护（B-03） | `{{B}}` 是 List、`{{Blob}}` 是 `byte[]` 时抛 `TemplateValueNotSupportedException`（带键名），不再输出类型名；同一行第二个列表至少输出空并在 README 写明 | `TagFormat.Format` 前置 `IsScalar` 判断；`CellFiller`/`TextFiller` 把键名带进异常 | 0.5d |

> 建议顺序：**M6 → M7 → M8 → M9 → M4 → M3 → M1 → M5 → M2**（先止血，再补大件；M2 会碰样式表，放最后减少冲突）。

### 7.2 值得补（合计 20.5 人天，按需取）

| ID | 项目 | 内容 | 工作量 |
|---|---|---|---|
| V-01 | XExcel 条件 | 单元格/行级 `@if`、`@elseif`、`@else`、`@endif`；条件为假时删除行或清空单元格（两种模式） | 1.5d |
| V-02 | XExcel 图片 | `{{Logo}}` 值 `byte[]` → `twoCellAnchor`；行展开时平移 `from.row`/`to.row`；PNG/JPEG 识别 | 2.0d |
| V-03 | XExcel 公式区间 | `$=SUM(C{{$enumrowstart}}:C{{$enumrowend}})`；渲染时去掉 `$` 并替换为实际行号；同时修正同表普通公式的简单 `A1` 引用（可选） | 1.0d |
| V-04 | XExcel 分组 | `@group` / `@header`：相同键连续行只保留首行值并按组合并 | 1.0d |
| V-05 | XExcel 纵向合并 | `@merge` / `@endmerge` / `@mergelimit`，等价 `MergeSameCells` | 1.0d |
| V-06 | XExcel 动态 Sheet | 模板 Sheet 名 `$Items$`，按集合生成 N 个 Sheet；`SheetName` 属性决定页名 | 1.0d |
| V-07 | XWord 列表套列表 | `{{foreach Items}}...{{endforeach}}`，`Separator` 支持；表格内/段落内均可 | 1.5d |
| V-08 | XWord 颜色/高亮 | `XWordColorText { Text, FontColor, HighlightColor }`；一个 run 拆成多个带 `w:color`/`w:highlight` 的 run | 0.5d |
| V-09 | XWord 超链接 | `XWordHyperLink { Url, Text }`；创建 `HyperlinkRelationship(..., true)` + `w:hyperlink r:id` | 0.5d |
| V-10 | XWord 浮动图片 | `XWordPicture.IsFloating` → `wp:anchor`（`behindDoc`、`wrapSquare`） | 0.5d |
| V-11 | XWord 标量列表/嵌套路径 | `{{Items}}`（`string[]`）按段落重复；`{{Obj.Items.Name}}` 支持多级列表键 | 1.0d |
| V-12 | 异步（仅文件重载） | `SaveAsByTemplateAsync` / `RenderAsync`，`CancellationToken`；内部用 `FileStream(useAsync:true)` + `WriteAsync`，不包 `Task.Run` | 0.5d |
| V-13 | XPdf PNG | 8-bit RGB/RGBA 非隔行 PNG：拼 `IDAT` + inflate + 反 filter，写 `/FlateDecode`；调色板/16-bit 先报错 | 1.0d |
| V-14 | XPdf 压缩 | 内容流 + 字体流 `FlateDecode`（注意 .NET Framework `DeflateStream` 无 zlib 头，需手工加 `78 9C` 与 Adler-32） | 0.5d |
| V-15 | XPdf 字体子集 | 重写 `glyf`/`loca`/`maxp`/`head.indexToLocFormat`，更新 `CIDToGIDMap`；风险高 | 2.0d |
| V-16 | XPdf 文本样式 | 粗体/斜体（`Helvetica-Bold/Oblique` 或 TTF 变体）、颜色、下划线；`TextStyle` 参数 | 1.5d |
| V-17 | XPdf 链接/书签 | `/Annots` + `/Subtype /Link` + `/URI`；`/Outlines` 书签树 | 1.0d |
| V-18 | XPdf 页眉页脚 | 每页 `Header/Footer` 回调或字符串，支持左右/居中、页码占位 | 1.0d |
| V-19 | XPdf 表格样式 | 单元格底色、`colspan`、对齐、斑马纹；行高按内容 | 1.0d |
| V-20 | XPdf 图片等比缩放 | `ImageFit.Width/Height/Contain/Cover`，按 JPEG 的宽高比计算 | 0.5d |

### 7.3 不必补（明确不做，避免走偏）

| ID | 项 | 理由 | 若真要做的工作量 |
|---|---|---|---|
| N-01 | 通用 xlsx 读/写、POCO 导出、多 Sheet 导出、`InsertSheet` | 与“模板填充”是两种产品；MiniExcel 已成熟，直接引用即可 | 8~12d |
| N-02 | CSV 读写/互转/追加 | 同上；`CsvHelper` 或 MiniExcel 更合适 | 3~4d |
| N-03 | 逐行流式 / 低内存 / SST 磁盘缓存 | OpenXML SDK DOM 架构决定做不了；要重写 XML 层 | 15d+ |
| N-04 | DataTable / Dapper / IDataReader 适配 | 不是模板引擎职责 | 2~3d |
| N-05 | Fluent 单元格映射、列特性（`[Column]`） | 面向“代码定义布局”，与“模板定义布局”冲突；无需求证据 | 4~5d |
| N-06 | Office→PDF（xlsx/docx/pptx 渲染） | MiniPdf 的核心，工作量与排版保真度都是另一个量级；XALL 不应进入 | 30~60d |
| N-07 | CLI / NativeAOT | 当前是库形态；需要时再加 | 2~3d |
| N-08 | Excel 注释/批注读取、Sheet 维度 | 运维/诊断，非核心 | 1d |
| N-09 | PDF 加密 / PDF-A / Tagged PDF | 合规驱动，非通用需求 | 3~5d/项 |
| N-10 | 直接复制 MiniExcel 的 Apache-2.0 源码 | 不能把 Apache-2.0 源码改成 MIT 发布；需保留 Apache 许可与 NOTICE，风险高于按行为重写 | — |

### 7.4 建议的落地节奏

| 阶段 | 内容 | 天数 | 产出判据 |
|---|---|---|---|
| Sprint 1（止血） | M6、M7、M8、M9、M4 | 2.5d | 时间格式、中文表头、null/空集合、类型名脏输出、缺失键都有回归用例 |
| Sprint 2（Word 可用） | M3、M1、V-08、V-09 | 3.5d | 报销单（逐行图片 + 条件 + 彩色/链接）可端到端产出 |
| Sprint 3（Excel 可用） | M5、M2、V-01、V-03 | 5.5d | 财务表：数字参与 SUM、条件行、合计公式随行数变化 |
| Sprint 4（按需） | V-02、V-04、V-05、V-06 | 5.0d | 商品目录/分组报表 |
| PDF（按需） | V-13、V-14、V-16、V-20 | 3.5d | 带 PNG/彩色标题/压缩的中文 PDF，体积可控 |
| 不做 | §7.3 | — | — |

---

## 8. 判据（能跑的命令 / 能看的字段）

### 8.1 回归基线（先确保现在全绿）

```powershell
dotnet build D:\develop\XALL\XExcel\XExcel.sln -v q --nologo
& D:\develop\XALL\XExcel\tests\XExcel.Tests\bin\Debug\net452\XExcel.Tests.exe
# 期望：全部通过：13 项；$LASTEXITCODE = 0

dotnet build D:\develop\XALL\XWord\XWord.sln -v q --nologo
& D:\develop\XALL\XWord\tests\XWord.Tests\bin\Debug\net452\XWord.Tests.exe
# 期望：全部通过：10 项；$LASTEXITCODE = 0

dotnet build D:\develop\XALL\XPdf\XPdf.sln -v q --nologo
& D:\develop\XALL\XPdf\tests\XPdf.Tests\bin\Debug\net452\XPdf.Tests.exe
# 期望：全部通过：5 项；$LASTEXITCODE = 0
```

### 8.2 “现在确实没有”的静态判据

```powershell
# 条件 / 颜色 / 超链接 / 嵌套循环：应无输出
Select-String -Path D:\develop\XALL\XWord\src\XWord\*.cs -Pattern 'endif|endforeach|MiniWordColorText|HyperlinkRelationship'
Select-String -Path D:\develop\XALL\XExcel\src\XExcel\*.cs -Pattern '@if|endif|@group|enumrowstart|TwoCellAnchor'

# 数字类型 / 图片锚点 / 超链接：应无输出
Select-String -Path D:\develop\XALL\XExcel\src\XExcel\*.cs -Pattern 'CellValues\.Number|NumberingFormat|TwoCellAnchor|Hyperlink'

# PDF 压缩 / 链接 / 粗体：应无输出
Select-String -Path D:\develop\XALL\XPdf\src\XPdf\*.cs -Pattern 'FlateDecode|Subtype /Link|Helvetica-Bold'

# 公开 API 面：XExcel 只有 Render/SaveAsByTemplate，XWord 同
Select-String -Path D:\develop\XALL\XExcel\src\XExcel\ExcelTemplate.cs -Pattern 'public static'
Select-String -Path D:\develop\XALL\XWord\src\XWord\WordTemplate.cs -Pattern 'public static'
```

### 8.3 逐项验收

| ID | 怎么跑 / 看哪个字段 | 通过标准 |
|---|---|---|
| M6 | 单测直接调用 `XAll.XExcel.TagFormat.Split("T:HH:mm:ss", out k, out f)`；再渲染模板 `{{T:HH:mm:ss}}`，数据 `T = 2026-12-02 14:30:00` | `k == "T"`、`f == "HH:mm:ss"`；单元格文本 `14:30:00` |
| M7 | `XlsxBuilder` 不适用；用 `DocxBuilder.Table(body, new[]{ "项目", "金额" }, new[]{ "{{项目.名称}}", "{{项目.金额}}" })`，数据 `项目 = [{名称:"A",金额:1},{名称:"B",金额:2}]` | `DocxReader.TableCells(out,0)` 有 3 行（表头 + 2 数据）；无 `{{`；`OpenXmlValidator` 0 错误 |
| B-03 / M9 | 模板一行写 `{{A.X}}` 与 `{{B.Y}}`（`A`、`B` 各 2 项），再写 `{{B}}`；另测 `{{Blob}}` = `byte[]` | `{{B.Y}}` 列为空是已知限制；输出不含 `System.Collections.Generic` / `System.Byte`；要么空、要么显式抛“不支持的值类型” |
| M8 | 同一模板分别用 `Items = null` 与 `Items = new object[0]` 渲染 | 两种数据生成的数据行数相同（都为 0），都不残留模板行；行为写入 README |
| M4 | `WordTemplate.Render(tpl, new { }, new RenderOptions { ThrowOnMissingKey = true })`；模板含 `{{Title}}` | 抛 `TemplateKeyMissingException`，`.Key == "Title"`；不传 options 时仍为空串 |
| M1 | 段落 `{{if VIP}}VIP 客户{{else}}普通客户{{endif}}`；再测 `@if(Amount > 1000)` 跨两段 | `VIP=true` → `DocxReader.BodyText` 含“VIP 客户”不含“普通客户”；`false` 反之；XML 无 `if/endif`；校验 0 错误 |
| M3 | 表格 2 行 `{{Items.Photo}}`，每行 `XWordPicture` 不同字节 | `document.MainDocumentPart.ImageParts.Count() == 2`；`BodyText` 无 `{{`；`word/media` 2 个条目；校验 0 错误 |
| M5 | `var ms = new MemoryStream(); ExcelTemplate.Render(new MemoryStream(tpl), data)` 返回 `byte[]`；再测 `Render(new MemoryStream(tpl), ms, data)`；XWord 同理 | 返回值与 `Render(byte[],...)` `SequenceEqual`；`ms` 内容与返回值一致；输入流未被 dispose |
| M2 | 模板 `B2 = {{Amount}}`（`decimal 1234.5`）、`B3 = {{Date}}`（`DateTime`）；读回 | `XlsxReader.Sheet(out,0).Cell("B2").Inline == false`；`double.Parse(cell.Text) == 1234.5`；`Cell("B2").StyleIndex` 对应的 `CellFormat.NumberFormatId` 为 `0` 或显式格式；`B3` 为日期序列值且 `numFmtId` 是日期格式 |
| V-01 | 模板 `@if(Status == "A")` 两行；数据两种 | 条件为假时这两行不存在（`Sheet.Rows` 数量差 2），且下方合计行上移；无 `@if` 文本 |
| V-02 | `{{Logo}}` = 8×8 PNG 字节 | 输出含 `xl/drawings/drawing1.xml`；`<xdr:from><xdr:row>` 与展开后的行号一致；`xl/media` 数量 == 数据条数 |
| V-03 | 模板 `C5` 写 `$=SUM(C{{$enumrowstart}}:C{{$enumrowend}})`，列表 3 项 | `sheet1.xml` 含 `<f>SUM(C3:C5)</f>`（行号按实际），不含 `$enumrowstart`；Excel 打开可重算 |
| V-04 | 列表按 `Dept` 分组 3 行，`@group`/`@header` | `XlsxReader.MergedRanges(out,0)` 含 `A3:A5`（示例）；只有首行有值；表头保留 |
| V-05 | `@merge`/`@endmerge` 包住同值单元格 | 输出 `MergeCells` 数量符合预期；非首行单元格为空；标签被清除 |
| V-06 | 模板 Sheet 名 `$Funds$`，`Funds` 3 项 | `xl/workbook.xml` 有 3 个 `<sheet>`，名称等于 `SheetName`（无则 `fund1..3`）；每页 `{{Id}}` 已填 |
| V-07 | 单元格 `{{foreach Details}}{{Text}}={{Value}}{{endforeach}}`，`Separator=" / "` | 文本为 `Air=Airplane / Parking=Car`（或按实现的分隔符）；无 `foreach/endforeach` |
| V-08 | `XWordColorText { Text="Jack", FontColor="#eb70AB", HighlightColor="#a56abe" }` | 字体色断言 `Descendants<W.Color>().First().Val == "EB70AB"`；背景色若用 `w:shd` 实现则断言 `Descendants<W.Shading>().First().Fill == "A56ABE"`（若用 `w:highlight` 只能落到 Word 的命名色枚举） |
| V-09 | `XWordHyperLink { Url="https://example.com", Text="链接" }` | `Descendants<W.Hyperlink>().Count() == 1`；`MainDocumentPart.HyperlinkRelationships.Single().IsExternal == true` 且 `Uri == new Uri("https://example.com")` |
| V-10 | `XWordPicture { IsFloating=true, ... }` | `Descendants<DW.Anchor>().Count() == 1`、`Descendants<DW.Inline>().Count() == 0`；校验 0 错误 |
| V-11 | 表格 `{{Items}}`，`Items = ["甲","乙"]`；另测 `{{Obj.Items.Name}}` | 表格数据行 2 行；`{{Obj.Items.Name}}` 展开 2 行；无类型名 |
| V-12 | `await WordTemplate.SaveAsByTemplateAsync(out, tpl, data)` | 文件存在；字节与同步版一致；取消令牌已取消时抛 `OperationCanceledException` |
| V-13 | `doc.Image(png8x8, 40, 40)` | 输出含 `/Subtype /Image`、`/Filter /FlateDecode`、`/Width 8`；不含 `/DCTDecode`；Acrobat/`pdftoppm` 可打开 |
| V-14 | 200 行表格 + 中文段落，开启建议的 `doc.Compress = true` | `new FileInfo(pdf).Length < 0.7 * 未压缩长度`；内容流含 `/Filter /FlateDecode`；解压后仍含 `Tj` 与原文 |
| V-15 | 用 `C:\Windows\Fonts\simhei.ttf`（约 9MB）渲染一页中文 | 输出 `< 2MB`；`/FontFile2` 的 `/Length1` 明显小于原字体；`/ToUnicode` 存在；`pdftotext`（若装）能取到“季度” |
| V-16 | `doc.Paragraph("标题", 14, bold:true, color:0xCC0000)` 之类 | 含 `/BaseFont /Helvetica-Bold`；内容流含 `0.8 0 0 rg`（或对应 RGB）；视觉加粗 |
| V-17 | `doc.Link("官网", "https://example.com", x, y)`、`doc.Bookmark(...)` | 含 `/Annots`、`/Subtype /Link`、`/URI (https://example.com)`；书签有 `/Outlines` |
| V-18 | `doc.Header("机密")` 三页文档 | 每页内容流都含“机密”；页脚页码仍正确 |
| V-19 | 表头跨 2 列 + 斑马纹 | 表头只出现一次文本，横线跨两列；偶数行有填充矩形（`re f`） |
| V-20 | `doc.Image(jpeg, fit: Contain, boxW: 100, boxH: 60)` | 输出 `cm` 矩阵的宽高比与原图一致（误差 < 1%）；不超出 box |

### 8.4 “它们有”的判据（复核对照，不跑我们的代码）

| 能力 | 直接看 |
|---|---|
| MiniExcel 条件/分组/公式/动态 Sheet/图片 | README `#docs-template` 的 §6/§7/§8/§10/§12/§13，搜索 `@if(`、`@group`、`enumrowstart`、`$property$`、`EnableConvertByteArray` |
| MiniExcel 元数据/注释 | `QueryCellsWithMetadata`、`RetrieveComments` 章节 |
| MiniWord 条件/嵌套/颜色/链接/浮动图 | README `#tags`，搜索 `@if`、`foreach`、`MiniWordColorText`、`MiniWordHyperLink`；release-note 0.9.0 |
| MiniPdf 能力 | `documents/README.nuget.md` 的 Features / Conversion Options；`MiniPdf.csproj` 的 `System.Drawing.Common` 与 TFM |

---

## 9. 落地风险与注意事项

1. **许可证**：MiniExcel/MiniWord/MiniPdf 都是 Apache-2.0。可以参考行为与测试用例思路，但不要把源码逐行搬进 MIT 项目；保留 NOTICE/来源说明是底线。
2. **条件删除的粒度**：MiniWord 0.9.0 修过“删 `@if~@endif` 之间所有元素而不是段落”的 bug。XWord 实现时要先定义：条件为假是删段落（会少一个空行）还是清空内容（保留行距）。建议默认删段落，并提供 `KeepEmptyParagraph` 选项。
3. **行展开的连锁影响**（XExcel）：公式、定义名称、`ListObject`、AutoFilter、打印区域、数据验证、条件格式、超链接、批注、图片锚点都引用旧行号。M2/V-02/V-03 必须一次性列清“修哪些、不修哪些”，否则会出现“数字对了、公式错了”的半成品。
4. **数字写类型**：写完必须跑 `OpenXmlValidator`；数值单元格不写 `t`，`CellValue` 用 invariant 数字；日期直接用 `DateTime.ToOADate()`（与 Excel 1900 序列及闰年 bug 一致），不要自己减基准；`numFmtId` 要么用内置（0/2/4/14…），要么在 `styles.xml` 里新增并去重。
5. **PDF 压缩**：.NET Framework 的 `DeflateStream` 输出 raw deflate，PDF 的 `/FlateDecode` 要 zlib（`78 9C` + Adler-32）。不要直接塞 `DeflateStream` 结果，否则 PDF 阅读器报“流损坏”。
6. **PNG 解码**：先只支持非隔行、8-bit、RGB/RGBA、无 alpha 调色板；`IDAT` 可能多块，需拼接；反 filter 五种类型都要实现。调色板/16-bit/隔行先明确抛 `NotSupportedException`，不要静默出黑图。
7. **字体子集化**：收益大但风险最高（`loca` 短/长格式、复合字形、`hmtx` 截断）。如果只是为了体积，优先 V-14 压缩字体流（simhei 9MB → 约 5MB），子集化放到最后。
8. **net452 + C# 7.3**：不要引入 `Span<T>`、`IAsyncEnumerable`、`ValueTask` 等；异步只能用 `Task` + `FileStream(useAsync:true)`；`System.IO.Compression` 在 net452 需要程序集引用（XPdf 目前没有，需加 `<Reference Include="System.IO.Compression" />`）。
9. **不要用 `Task.Run` 包装同步渲染**冒充异步：会占用线程池且没有吞吐收益；只在文件 I/O 重载里做真异步。
10. **兼容性**：M5 新增 Stream 重载时不要改现有签名；`byte[]` 版本保留，避免破坏 0.1.0 使用者。

---

## 附录 A：证据索引（文件:行）

| 断言 | 位置 |
|---|---|
| XExcel 写单元格永远是 InlineString | `XExcel/src/XExcel/CellText.cs:55` |
| XExcel 只按第一个列表展开 | `XExcel/src/XExcel/RowExpander.cs:38`、`:44` |
| XExcel 非标量走 `Convert.ToString` | `XExcel/src/XExcel/ValueResolver.cs:176` |
| XExcel 格式串冒号取最后一个 | `XExcel/src/XExcel/ValueResolver.cs:147` |
| XExcel 合并单元格随行复制/平移 | `XExcel/src/XExcel/MergeHelper.cs:33-77` |
| XExcel 入口只有 3 个方法 | `XExcel/src/XExcel/ExcelTemplate.cs:14-58` |
| XWord 图片先于表格展开 | `XWord/src/XWord/WordTemplate.cs:77-78` |
| XWord 表格行正则限定 ASCII | `XWord/src/XWord/TableFiller.cs:18` |
| XWord 列表键只取第一段 | `XWord/src/XWord/TableFiller.cs:38` |
| XWord 格式串冒号取最后一个 | `XWord/src/XWord/ValueResolver.cs:165` |
| XWord 图片只认整段单标签 | `XWord/src/XWord/PictureFiller.cs:31`、`:119` |
| XPdf 只支持 JPEG | `XPdf/src/XPdf/PdfDocument.cs:147`、`:348-354` |
| XPdf 内容流不压缩 | `XPdf/src/XPdf/PdfDocument.cs:184`（`AddStream(..., null)`） |
| XPdf 整份字体嵌入 | `XPdf/src/XPdf/PdfFont.cs:164` |
| XPdf 只有 Helvetica | `XPdf/src/XPdf/PdfFont.cs:66` |
| XExcel 输出校验用例 | `XExcel/tests/XExcel.Tests/Tests.cs`（`OutputPassesOpenXmlValidation`） |
| XWord 输出校验用例 | `XWord/tests/XWord.Tests/ValidationTests.cs:18-58` |
| 测试读回工具字段 | `XExcel/tests/XExcel.Tests/XlsxReader.cs`（`CellInfo.Inline/StyleIndex/Text`）；`XWord/tests/XWord.Tests/DocxBuilder.cs`（`DocxReader.BodyText/TableCells`） |

## 附录 B：参考链接

- MiniExcel README：https://github.com/mini-software/MiniExcel#docs-template
- MiniExcel v1 README（Async/CSV/AddPicture/MergeSameCells）：https://github.com/mini-software/MiniExcel/blob/master/README_V1.md
- MiniWord README（Tags / If / ColorText / HyperLink / List inside list）：https://github.com/mini-software/MiniWord#tags
- MiniWord release notes（0.3.0–0.9.2）：https://github.com/mini-software/MiniWord/blob/main/release-note/README.md
- MiniPdf README：https://github.com/mini-software/MiniPdf
- MiniPdf .NET 指南（转换选项 / LowMemory / RegisterFont）：https://github.com/mini-software/MiniPdf/blob/main/documents/README.nuget.md
