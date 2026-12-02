# XExcel

C# 的 Excel（.xlsx）模板引擎，纯 OpenXML 实现，不依赖 Office / COM / Interop，Windows 与跨平台环境都能跑。

- 目标框架：`net452` 与 `netstandard2.0`（同一份源码，C# 7.3）
- 依赖：[DocumentFormat.OpenXml 3.5.1](https://www.nuget.org/packages/DocumentFormat.OpenXml)
- 命名空间：`XAll.XExcel`
- 入口：`XAll.XExcel.ExcelTemplate`

## 快速开始

```csharp
using XAll.XExcel;

var data = new
{
    Title = "2026 年第一季度销售报表",
    User = new { Name = "张三" },
    Amount = 1234.5m,
    Date = new DateTime(2026, 3, 31),
    Items = new[]
    {
        new { Name = "苹果", Qty = 3, Price = 6.5m },
        new { Name = "香蕉", Qty = 5, Price = 4.0m }
    }
};

// 1) 直接拿字节，方便返回给 Web 下载或存数据库
byte[] result = ExcelTemplate.Render(File.ReadAllBytes("template.xlsx"), data);

// 2) 或者直接落盘
ExcelTemplate.SaveAsByTemplate("output.xlsx", "template.xlsx", data);

// 3) 数据已经是字典时
ExcelTemplate.Render(templateBytes, new Dictionary<string, object>
{
    { "Title", "..." }
});
```

`data` 支持 `IDictionary<string, object>`、`IDictionary`（其它键类型）、匿名对象和 POCO；
键名大小写不敏感，属性、字段都能取。

## 模板语法

### 单元格标签

在任意单元格里写 `{{Key}}`，渲染时替换成数据值：

| 模板 | 数据 | 输出 |
| --- | --- | --- |
| `{{Title}}` | `"报表"` | `报表` |
| `{{User.Name}}` | `User = new { Name = "张三" }` | `张三` |
| `{{User.Address.City}}` | 三层字典 / POCO | `上海` |
| `{{Amount:N2}}` | `1234.5m` | `1,234.50` |
| `{{Date:yyyy/MM/dd}}` | `new DateTime(2026, 12, 2)` | `2026/12/02` |
| `单价 {{Price:N1}} 元` | `9.87d` | `单价 9.9 元` |

- 一个格子里可以有多个标签，标签两侧也可以有普通文本。
- 格式后缀用 `键:格式` 的写法，格式串直接交给 `IFormattable.ToString(format, CurrentCulture)`，
  所以 `N2`、`P1`、`yyyy/MM/dd`、`#,##0.00` 这类 .NET 格式串都可用。
- 数字和日期最终以**文本**写入单元格（见「已知限制」）。

渲染后的单元格统一写成 `InlineString`，原来的 `CellValue` 会被移除；
单元格的 `StyleIndex`（字体、边框、填充、对齐等样式）原样保留。

### 行循环

某一行的单元格里出现「列表键」时，这一行就是模板行：

```text
A1: 名称          B1: 数量
A2: {{Items.Name}} B2: {{Items.Qty}}
A3: 合计          B3: {{Total}}
```

```csharp
new { Items = new[] { new { Name = "苹果", Qty = 3 }, new { Name = "香蕉", Qty = 5 } }, Total = 8 }
```

渲染结果是表头 + 2 行数据 + 合计行：

- 模板行按列表条数复制（`Row.CloneNode(true)`），行高、单元格样式都保留；
- 复制出来的行插在模板行原来的位置，模板行最后被删除；
- 行号（`RowIndex`）和单元格引用（`A2`）会重新编号，保证连续，Excel 不会提示修复；
- 列表为空时模板行直接删除，下面的合计行自动上移；
- 同一个工作表里可以有多个不同列表的模板行（例如 `{{First.Name}}` 和 `{{Second.Name}}` 各占一行），互不影响。

列表元素是字典或 POCO 时，字段会平铺到当前行作用域，所以 `{{Items.Name}}` 里的 `Items`
在行内会被替换成「当前元素」，写成 `{{Name}}` 也能取到。

### 多工作表

`WorkbookPart.WorksheetParts` 里的每个工作表都会依次处理，无需额外配置。

### 合并单元格

`MergeCells` 会跟着行复制一起维护：

- 模板行整行合并（例如 `A2:C2`）：生成几行数据就复制几份合并区域；
- 模板行下方的合并区域：整体按插入的行数平移；
- 跨模板行的纵向合并：随生成的行数拉长；
- 空列表删除模板行时，该行上的合并区域一并消失。

### 共享字符串表

读取时兼容两种写法：

- `Cell.DataType = SharedString` + `CellValue` 里的索引 → 从 `SharedStringTablePart` 取文本；
- `Cell.InlineString`（含富文本 run）→ 直接拼 `<t>` 文本。

写回统一用 `InlineString`，不再维护共享字符串索引；渲染结束时会顺带把
`SharedStringTable` 里残留 `{{...}}` 的条目清理成纯文本，避免下游再看到模板标签。

## 构建与测试

```powershell
cd D:\develop\XALL\XExcel
dotnet build XExcel.sln -v q --nologo
& "D:\develop\XALL\XExcel\tests\XExcel.Tests\bin\Debug\net452\XExcel.Tests.exe"
```

测试工程是 net452 控制台程序，自己实现断言：每条用例打印 `[PASS]` / `[FAIL]`，
全部通过时退出码为 0，否则为 1（可直接接 CI）。用例覆盖：

1. 单元格：共享字符串 / 内联字符串替换并保留样式
2. 单元格：共享字符串表不残留标签
3. 文本：多级键（字典）
4. 文本：POCO / 匿名对象
5. 格式：`N2` / 日期 / 混合文本
6. 行循环：复制模板行（行高、样式、行号）
7. 行循环：同表两个列表互不干扰
8. 行循环：空列表删除模板行
9. 工作表：多个表都处理
10. 合并单元格：随行复制与平移
11. 合并单元格：空列表删除模板行时一并清理
12. 文件：`SaveAsByTemplate`
13. 输出：通过 OpenXML 校验（`OpenXmlValidator`）

## 目录结构

```text
XExcel/
├── XExcel.sln
├── LICENSE
├── README.md
├── src/XExcel/
│   ├── XExcel.csproj
│   ├── ExcelTemplate.cs      入口 API
│   ├── SheetRenderer.cs      工作表处理主流程
│   ├── CellFiller.cs         {{tag}} 替换
│   ├── RowExpander.cs        行循环
│   ├── MergeHelper.cs        合并单元格平移 / 复制
│   ├── CellText.cs           单元格读写 + 共享字符串快照
│   ├── SharedStringCleaner.cs 共享字符串表清理
│   └── ValueResolver.cs      数据解析与格式化
└── tests/XExcel.Tests/
    ├── XExcel.Tests.csproj
    ├── Program.cs            测试运行器 + 断言
    ├── XlsxBuilder.cs        测试用 xlsx 生成器
    ├── XlsxReader.cs         测试用读回工具
    └── Tests.cs              用例
```

## 已知限制

- **只支持 .xlsx**：不支持老的 .xls、加密 / 密码保护的文件。
- **结果写作文本**：替换后的值是 `InlineString`，不会被 Excel 当成数字或日期参与计算；
  需要计算时请在模板里用公式引用别的单元格，或渲染后自行转换类型。
- **不支持嵌套行循环**：一行只按它引用的第一个列表展开，父子表（列表里套列表）需要多次渲染或自己拆分数据。
- **一行里多个列表**：同一行同时出现两个不同列表的标签时，只按第一个列表展开，建议把不同列表拆到不同行。
- **公式 / 图表 / 条件格式 / 数据验证 / 图片锚点**不会随行复制或平移；删行、插行后引用旧行号的公式需要自己修正。
- **Excel 表格对象（ListObject）与超链接**：模板里用「插入 → 表格」做的结构化表格，其 `ref` 范围不会自动扩展；
  单元格超链接也不会跟着行一起复制。行循环建议用普通区域 + 手工样式。
- **打印区域 / 页面设置**不会随行数变化调整。
- **富文本单元格**：单元格里原本有多个 run（不同字体颜色的局部文本）时，替换后整格会变成单一格式；
  `StyleIndex`（单元格级样式）保留，run 级字体设置不保留。
- **共享字符串表清理**会把带 `{{...}}` 的富文本条目塌成纯文本（这些条目对应的单元格已经改写，一般无影响）。
- **合并单元格**只处理行方向：模板行上的横向合并会复制，跨行合并会拉长；列方向不做任何扩展。
