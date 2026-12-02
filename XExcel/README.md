# XExcel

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
    Items = new[]
    {
        new { Name = "华东", Qty = 120 },
        new { Name = "华南", Qty = 98  },
        new { Name = "华北", Qty = 143 }
    }
});
```

## 模板语法

| 写法 | 作用 |
|---|---|
| `{{Title}}` | 单元格文本替换；共享字符串、内联字符串都支持，保留 `StyleIndex` |
| `{{User.Name}}` | 多级路径（字典 / POCO / 匿名对象） |
| `{{Amount:N2}}` / `{{Date:yyyy/MM/dd}}` | 格式化 |
| 某行含 `{{Items.Name}}` | 按 `Items` 列表复制整行，行高/样式保留，`RowIndex` 自动重排 |
| 合并单元格 | 跟随行复制/删除平移 |

多工作表都会处理；共享字符串表里的 `{{...}}` 会被清理掉。

## 示例

```powershell
dotnet build XExcel.sln -v q
& "samples\XExcel.Samples\bin\Debug\net452\XExcel.Samples.exe"
```

产物：`samples/output/template.xlsx`、`samples/output/report.xlsx`。

## 已知限制

- 只支持 `.xlsx`，不支持 `.xls` / 加密文件。
- 结果统一写成文本（InlineString），不参与数值/日期计算；需要计算请在模板里用公式或后续在 Excel 里转换。
- 不支持嵌套行循环；同一行多个列表只按第一个展开。
- 公式、图表、条件格式、数据验证、图片锚点不随行复制。

## 测试

```powershell
dotnet build XExcel.sln
& "tests\XExcel.Tests\bin\Debug\net452\XExcel.Tests.exe"
```

13 项：单元格、共享字符串、嵌套键、POCO、格式化、行循环、多列表、空列表、多表、合并单元格、文件输出、schema 校验。

## License

MIT
