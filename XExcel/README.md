# XExcel

**[English](README.en.md)** | 简体中文

> .NET 的 Excel（xlsx）模板引擎，**不依赖 Office / COM / Interop**。
> 目标框架：`net452`（.NET Framework 4.5.2）与 `netstandard2.0`。

![示例](docs/images/report.png)

## 安装

```bash
dotnet add package XExcel
```

## 快速开始

```csharp
using XAll.XExcel;

ExcelTemplate.SaveAsByTemplate("out.xlsx", "template.xlsx", new
{
    Title = "2026 年度服务明细",
    Date = new DateTime(2026, 12, 2),
    Amount = 1234.5m,
    Items = new[]
    {
        new { Name = "华东", Qty = 120, Price = 8600m },
        new { Name = "华南", Qty = 98,  Price = 3200m },
        new { Name = "华北", Qty = 143, Price = 4800m }
    }
});
```

也可以从流进、从流出（输入/输出流都不会被关闭）：

```csharp
using (var input = File.OpenRead("template.xlsx"))
using (var output = File.Create("out.xlsx"))
{
    ExcelTemplate.Render(input, output, data);
}
```

## 这个库适合什么

- **适合**：Excel 版式已经定稿（台账、对账单、汇总表），需要按数据批量生成；数字/日期要参与 SUM、排序、筛选。
- **不适合**：在代码里从零画 Excel、读写任意 xlsx、CSV 转换（这些不是模板引擎的职责）。
- 模板就是最终稿：只替换单元格、复制行、维护合并单元格，样式全部沿用模板。

## 模板语法

| 写法 | 作用 |
|---|---|
| `{{Title}}` | 单元格文本替换；共享字符串、内联字符串都支持，保留 `StyleIndex` |
| `{{User.Name}}` | 多级路径（字典 / POCO / 匿名对象） |
| `{{Amount}}` | 数字/日期/布尔按**真正的单元格类型**写入，可参与 `SUM`、日期计算 |
| `{{Amount:N2}}` / `{{Date:yyyy-mm-dd}}` | 映射成 Excel 数字格式（自动写入 `numFmt`，不改变原有字体/边框/底色） |
| 某行含 `{{Items.Name}}` | 按 `Items` 列表复制整行，行高/样式保留，`RowIndex` 自动重排 |
| `{{Obj.Items.Name}}` | 嵌套路径列表键 |
| `{{if X >= 100}}重点{{else}}常规{{endif}}` | 单元格内条件（可嵌套） |
| `@if(条件)` / `@elseif` / `@else` / `@endif` | 整行条件：条件为假的整行删除，行号重新压紧 |
| `$=SUM(B{{$enumrowstart}}:B{{$enumrowend}})` | 公式区间，渲染时替换成实际数据行号 |
| 合并单元格 | 跟随行复制/删除平移 |

多工作表都会处理；共享字符串表里的 `{{...}}` 会被清理掉。

## 数字与日期

值类型决定写入方式：

| 值 | 单元格 |
|---|---|
| `decimal` / `double` / `int` … | 数值（无 `t`，只有 `<v>`），可被 `SUM`/排序/筛选 |
| `DateTime` / `DateTimeOffset` | Excel 日期序列值 + 日期 `numFmt` |
| `bool` | 布尔单元格（`t="b"`） |
| `string` | InlineString |
| `List` / `byte[]` / 字典 | 抛 `TemplateValueNotSupportedException` |

格式串会尽量映射到 Excel 内置/自定义 `numFmt`（`N2` → `#,##0.00`、`P1` → `0.0%`、
`yyyy/MM/dd` → `yyyy/mm/dd`）；映射不了的格式退回文本，避免写出坏数字。

## 缺失键与非标量

```csharp
ExcelTemplate.Render(template, data, new RenderOptions { ThrowOnMissingKey = true });
```

找不到的键默认输出空串；开启后抛 `TemplateKeyMissingException`，`.Key` 和 `.Location`（单元格地址）都有值。

## 示例

```powershell
dotnet build XExcel.sln -v q
& "samples\XExcel.Samples\bin\Debug\net452\XExcel.Samples.exe"
```

产物：`samples/output/template.xlsx`、`samples/output/report.xlsx`。
示例是《2026 年第一季度销售与费用台账》：三个工作表、合并标题、表头样式、
8 行明细、数字/日期、条件列、`SUM` 公式区间、看板 KPI。

![费用汇总](docs/images/expense.png)

![经营看板](docs/images/dashboard.png)

完整的场景说明、工作表结构和语法清单见 [`samples/README.md`](samples/README.md)。

## 已知限制

- 只支持 `.xlsx`，不支持 `.xls` / 加密文件。
- 不支持嵌套行循环；同一行多个列表只按第一个展开（其余列为空）。
- 图表、条件格式、数据验证、图片锚点不随行复制；公式只处理 `$=` 标记的区间，普通 `A1` 引用不重写。
- `@if` 行级条件要求该行整行只有一个标记（放在某个单元格里）。

## 测试

```powershell
dotnet build XExcel.sln
& "tests\XExcel.Tests\bin\Debug\net452\XExcel.Tests.exe"
```

22 项：单元格、共享字符串、嵌套键、POCO、格式化、行循环、多列表、空列表、多表、
合并单元格、文件输出、schema 校验、数字/日期/布尔类型、公式区间、行级条件、
单元格内条件、null 集合、缺失键、非标量、嵌套列表、Stream 重载。

## License

MIT
