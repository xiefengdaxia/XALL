# XWord 示例：项目服务验收报告

**[English](README.en.md)** | 简体中文

一份 3 页的商务验收报告，从模板到成品全部由代码生成，不依赖 Office。

![封面](../docs/images/report.png)

## 场景

- 模板：`output/template.docx`（示例运行时用 Open XML SDK 现场生成）
- 成品：`output/report.docx`
- 数据：客户 / 项目 / 合同、5 条服务明细、费用汇总、4 张现场照片、验收结论、签章

## 页面结构

| 页 | 内容 | 演示的能力 |
|---|---|---|
| 1 | 封面 | 深蓝品牌条、文档控制条、信息表、`{{if}}` 段落内条件、日期格式 |
| 2 | 项目概况 + 服务明细 + 费用汇总 | 三格指标、表格行循环、表头重复、`@if` 跨段条件 |
| 3 | 现场照片 + 相关资料 + 签章 | 逐行图片、彩色文字、超链接、提示框、签章表 |

![明细页](../docs/images/detail.png)

![照片与签章](../docs/images/photos.png)

## 覆盖的语法

- `{{Title}}` / `{{User.Name}}` / `{{Amount:N2}}` / `{{Date:yyyy年MM月dd日}}`
- `{{if IsVIP}}…{{else}}…{{endif}}`（段内，可嵌套）
- `@if(Total >= 100000)` … `@else` … `@endif`（跨段）
- `{{Items.Name}}` / `{{Items.Amount:N2}}`（表格行循环，保留样式）
- `{{Items.Photo}}`（表格行内逐行图片）
- `{{Stamp}}` → `XWordColorText`，`{{ReportLink}}` → `XWordHyperLink`
- 页眉页脚 + `PAGE` / `NUMPAGES` 域

## 运行

```powershell
dotnet build XWord.Samples.csproj
& "bin\Debug\net452\XWord.Samples.exe"
```

产物：

```
output/
  template.docx   # 模板
  report.docx     # 成品（Word 可直接打开）
```

> `WordTemplate.Render` 同时支持 `byte[]`、`Stream` 和文件路径；示例里还演示了
> `Render(Stream)` 与 `SaveAsByTemplate` 的结果一致性自检。
