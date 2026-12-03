# XSlide 示例：2026 年度经营分析汇报

**[English](README.en.md)** | 简体中文

用一份真实版式的 7 页 PPT 模板，生成 10 页汇报，覆盖 XSlide 的全部能力。

![封面](../docs/images/cover.png)

## 场景

- 模板：`templates/template.pptx`（7 页，由 `make-template.ps1` 用 PowerPoint 生成）
- 成品：`output/report.pptx`（10 页）
- 数据：区域收入、KPI、三个月经营明细、两个附件

## 成品页面

| 页 | 内容 | 演示的能力 |
|---|---|---|
| 1 | 封面 | 多级键、日期格式、图片占位、形状超链接 |
| 2 | 核心指标 | 数字格式 `N1 / P1 / N0`、卡片版式 |
| 3–4 | 区域收入 | 表格行循环 + `RowsPerSlide = 4` 跨页续排（7 条 → 2 页） |
| 5 | 产品亮点 | 大图占位、三个数据块、超链接 |
| 6–8 | 月度明细 | 整页复制（`RepeatSlideIndex = 5`，三个月 → 3 页） |
| 9 | 附件 | 3 个真实 OLE 对象（CSV / TXT / ZIP），图标取 Windows 文件类型图标 |
| 10 | 结尾 | 品牌页、超链接 |

![KPI 页](../docs/images/kpi.png)

![附件页](../docs/images/attachment.png)

## 运行

```powershell
dotnet build XSlide.Samples.csproj
& "bin\Debug\net452\XSlide.Samples.exe"
```

产物：

```
output/
  report.pptx          # 成品（PowerPoint 可直接打开）
  template.pptx        # 模板副本
  logo.png             # 运行期生成的 Logo
  product.png          # 运行期生成的产品图
  区域明细.csv          # CSV 附件（UTF-8 带 BOM）
  数据口径说明.txt      # TXT 附件（UTF-8 带 BOM）
  现场照片.zip          # ZIP 附件（内含上面的 PNG）
```

## 模板是怎么来的

`templates/template.pptx` 由 `make-template.ps1` 用本机 PowerPoint 生成（作者侧一次性脚本，**运行时不需要 Office**）：

```powershell
& ".\make-template.ps1"
```

脚本会画封面装饰圆、品牌条、KPI 卡片、表格、月份模板页、圆角附件磁贴和结尾页。
修改版式后重新运行脚本，再跑示例即可。

> 附件是真正的 OLE 对象（CFB + `\x01CompObj` + `\x01Ole10Native`），双击由 PowerPoint 调本机程序打开。
> 具体格式与坑见仓库根目录 `HANDOFF.md` 的「内嵌附件的边界」。
