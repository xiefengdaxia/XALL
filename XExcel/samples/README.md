# XExcel 示例：2026 年第一季度销售与费用台账

**[English](README.en.md)** | 简体中文

一个 3 个工作表的经营台账，标题、表头、数字格式、条件和公式都是真实业务样式。

![销售台账](../docs/images/report.png)

## 三个工作表

| 工作表 | 内容 | 演示的能力 |
|---|---|---|
| 销售台账 | 8 行客户明细 + 合计 | 合并标题、表头底纹、数字/日期类型、单元格条件、`$=` 公式区间 |
| 费用汇总 | 4 个部门的预算/实际/差异 | 百分比、排名、占比、行级 `@if` 条件 |
| 经营看板 | 4 个 KPI + 8 列区域表 | 合并单元格磁贴、大字号、多列布局、`SUM` 合计 |

![费用汇总](../docs/images/expense.png)

![经营看板](../docs/images/dashboard.png)

## 关键点

- `{{Items.Qty}}`、`{{Items.Amount:N2}}` 写成**真正的数值单元格**，Excel 里可以直接 `SUM`、排序、筛选；
- `{{Items.Date:yyyy-mm-dd}}` 写日期序列值 + 日期 `numFmt`；
- `{{if Items.Qty >= 100}}重点{{else}}常规{{endif}}` 是单元格内条件；
- `@if(ShowVariance)` … `@else` … `@endif` 是整行条件，假分支整行删除、行号自动压紧；
- `$=SUM(B{{$enumrowstart}}:B{{$enumrowend}})` 在行展开后替换成实际行号；
- 合并单元格随行复制/删除平移；
- 两个工作表都设置了横向、按宽度缩放，导出 PDF 不会被截断。

## 运行

```powershell
dotnet build XExcel.Samples.csproj
& "bin\Debug\net452\XExcel.Samples.exe"
```

产物：

```
output/
  template.xlsx   # 模板
  report.xlsx     # 成品（Excel 可直接打开）
```

示例还会打印每个工作表的行数、合并区域和公式数量，便于快速自检。
