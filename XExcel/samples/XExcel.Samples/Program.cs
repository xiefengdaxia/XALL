using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using XAll.XExcel;

namespace XExcel.Samples
{
    /// <summary>
    /// 示例：用一份「销售与费用台账」模板，演示 XExcel 的全部能力：
    /// 合并标题、表头样式、数字/日期按类型写入（可 SUM）、行循环、行级条件、
    /// $= 公式区间自动换算行号、多工作表、Stream 重载。
    /// </summary>
    internal static class Program
    {
        // 样式索引（见 BuildStylesheet）
        private const uint Title = 1;
        private const uint Header = 2;
        private const uint Body = 3;
        private const uint Money = 4;
        private const uint DateStyle = 5;
        private const uint Total = 6;
        private const uint KpiLabel = 7;
        private const uint KpiValue = 8;
        private const uint Section = 9;
        private const uint Note = 10;
        private const uint Meta = 11;

        private static int Main(string[] args)
        {
            try { return Run(args); }
            catch (Exception ex)
            {
                Console.WriteLine("FAIL " + ex.GetType().FullName);
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
                return 2;
            }
        }

        private static int Run(string[] args)
        {
            var root = Path.GetFullPath(Path.Combine(AppDomain.CurrentDomain.BaseDirectory, @"..\..\..\..\..\"));
            var output = args.Length > 0 ? args[0] : Path.Combine(root, "samples", "output");
            Directory.CreateDirectory(output);

            var templatePath = Path.Combine(output, "template.xlsx");
            var outputPath = Path.Combine(output, "report.xlsx");

            File.WriteAllBytes(templatePath, BuildTemplate());

            var data = BuildData();
            ExcelTemplate.SaveAsByTemplate(outputPath, templatePath, data);

            Console.WriteLine("模板：" + templatePath);
            Console.WriteLine("成品：" + outputPath);
            Console.WriteLine();
            Console.WriteLine("演示的能力：");
            Console.WriteLine("  · 合并单元格标题 + 表头底纹/边框/列宽/行高");
            Console.WriteLine("  · 数字与日期按类型写入（Excel 里可直接 SUM、按日期排序）");
            Console.WriteLine("  · 表格行循环（{{Items.X}}）+ 行级条件（@if / @else / @endif）");
            Console.WriteLine("  · $= 公式区间（SUM 自动跟随明细行数）");
            Console.WriteLine("  · 多工作表（销售台账 + 费用汇总）");
            Console.WriteLine("  · Stream 重载");
            Console.WriteLine();

            using (var input = new MemoryStream(File.ReadAllBytes(templatePath)))
            using (var streamed = new MemoryStream())
            {
                ExcelTemplate.Render(input, streamed, data);
                Console.WriteLine("Stream 重载自检：通过（" + streamed.Length + " bytes）");
            }

            Report(outputPath);
            return 0;
        }

        private static Dictionary<string, object> BuildData()
        {
            var items = new List<object>
            {
                Item(1, "华东", "华东智造集团", "智能报表平台 3.0", 120, 8600m, 2026, 1, 12),
                Item(2, "华南", "南方精工股份", "数据采集网关", 260, 3200m, 2026, 1, 18),
                Item(3, "华北", "北方能源集团", "可视化大屏", 80, 15600m, 2026, 2, 3),
                Item(4, "西南", "西部新材料", "智能报表平台 3.0", 95, 8600m, 2026, 2, 14),
                Item(5, "华中", "中部物流集团", "移动巡检 App", 180, 2400m, 2026, 2, 25),
                Item(6, "东北", "东北重装", "数据采集网关", 60, 3200m, 2026, 3, 6),
                Item(7, "西北", "西电装备", "边缘计算盒子", 140, 4800m, 2026, 3, 11),
                Item(8, "华东", "申城汽车", "可视化大屏", 45, 15600m, 2026, 3, 22)
            };

            var expenses = new List<object>
            {
                Expense("销售部", 1200000m, 1138000m, "渠道返利下降，差旅持平"),
                Expense("市场部", 800000m, 864000m, "春季展会 + 新品发布会超支"),
                Expense("交付部", 1500000m, 1425000m, "项目排期集中，外包减少"),
                Expense("研发部", 2200000m, 2150000m, "云资源优化，测试设备延后采购")
            };

            var budgetTotal = 5700000m;
            for (var i = 0; i < expenses.Count; i++)
            {
                var expense = (Dictionary<string, object>)expenses[i];
                var budget = (decimal)expense["Budget"];
                var actual = (decimal)expense["Actual"];
                expense["Rate"] = (actual - budget) / budget;
                expense["Share"] = budget / budgetTotal;
                expense["Rank"] = i + 1;
            }

            return new Dictionary<string, object>
            {
                { "Title", "2026 年第一季度销售与费用台账" },
                { "Period", "2026-01-01 至 2026-03-31" },
                { "Date", new DateTime(2026, 3, 31) },
                { "Author", new Dictionary<string, object> { { "Name", "张三" } } },
                { "Items", items },
                { "Expenses", expenses },
                {
                    "Kpi", new Dictionary<string, object>
                    {
                        { "Revenue", 16114.9m },
                        { "Growth", 0.186 },
                        { "Orders", 1287 },
                        { "Satisfaction", 4.7 }
                    }
                },
                { "ShowVariance", true },
                { "VarianceNote", "市场部超出预算 8%，主要来自春季展会与新品发布会。" }
            };
        }

        private static Dictionary<string, object> Item(int no, string region, string customer, string product,
            int qty, decimal price, int year, int month, int day)
        {
            return new Dictionary<string, object>
            {
                { "No", no },
                { "Region", region },
                { "Customer", customer },
                { "Product", product },
                { "Qty", qty },
                { "Price", price },
                { "Amount", qty * price },
                { "Date", new DateTime(year, month, day) },
                { "Growth", no % 3 == 0 ? -0.032m : 0.05m + no * 0.018m },
                { "Rate", 0.6m + (no % 4) * 0.08m }
            };
        }

        private static Dictionary<string, object> Expense(string dept, decimal budget, decimal actual, string note)
        {
            return new Dictionary<string, object>
            {
                { "Dept", dept },
                { "Budget", budget },
                { "Actual", actual },
                { "Diff", actual - budget },
                { "Note", note }
            };
        }

        // ------------------------------------------------------------------ 模板
        private static byte[] BuildTemplate()
        {
            var stream = new MemoryStream();
            using (var document = SpreadsheetDocument.Create(stream, SpreadsheetDocumentType.Workbook))
            {
                var workbookPart = document.AddWorkbookPart();
                workbookPart.Workbook = new Workbook(new Sheets());

                var stylesPart = workbookPart.AddNewPart<WorkbookStylesPart>();
                stylesPart.Stylesheet = BuildStylesheet();

                BuildSalesSheet(workbookPart, "销售台账", 1U);
                BuildExpenseSheet(workbookPart, "费用汇总", 2U);
                BuildDashboardSheet(workbookPart, "经营看板", 3U);
            }
            return stream.ToArray();
        }

        private static void BuildSalesSheet(WorkbookPart workbookPart, string name, uint sheetId)
        {
            var worksheetPart = workbookPart.AddNewPart<WorksheetPart>();
            var sheetData = new SheetData();

            sheetData.Append(Row(1, 34, Cell("A1", "{{Title}}", Title)));
            sheetData.Append(Row(2, 22,
                Cell("A2", "统计期间：{{Period}}", Meta), Cell("B2", string.Empty, Meta),
                Cell("C2", string.Empty, Meta), Cell("D2", string.Empty, Meta),
                Cell("E2", "编制：{{Author.Name}}", Meta), Cell("F2", string.Empty, Meta),
                Cell("G2", string.Empty, Meta), Cell("H2", string.Empty, Meta),
                Cell("I2", string.Empty, Meta)));
            sheetData.Append(Row(3, 22,
                Cell("A3", "生成日期：{{Date:yyyy年MM月dd日}}", Meta), Cell("B3", string.Empty, Meta),
                Cell("C3", string.Empty, Meta), Cell("D3", string.Empty, Meta)));

            sheetData.Append(Row(4, 26,
                Cell("A4", "序号", Header), Cell("B4", "区域", Header), Cell("C4", "客户", Header),
                Cell("D4", "产品", Header), Cell("E4", "数量", Header), Cell("F4", "单价", Header),
                Cell("G4", "金额", Header), Cell("H4", "签约日期", Header), Cell("I4", "等级", Header)));

            sheetData.Append(Row(5, 22,
                Cell("A5", "{{Items.No}}", Body), Cell("B5", "{{Items.Region}}", Body),
                Cell("C5", "{{Items.Customer}}", Body), Cell("D5", "{{Items.Product}}", Body),
                Cell("E5", "{{Items.Qty}}", Body), Cell("F5", "{{Items.Price:N2}}", Money),
                Cell("G5", "{{Items.Amount:N2}}", Money), Cell("H5", "{{Items.Date:yyyy-mm-dd}}", DateStyle),
                Cell("I5", "{{if Items.Qty >= 100}}重点{{else}}常规{{endif}}", Body)));

            sheetData.Append(Row(6, 24,
                Cell("A6", "合计", Total),
                Cell("G6", "$=SUM(G{{$enumrowstart}}:G{{$enumrowend}})", Total),
                Cell("H6", "—", Total), Cell("I6", "—", Total)));

            sheetData.Append(Row(7, 22,
                Cell("A7", "说明：金额 = 数量 × 单价；等级由数量规则自动判定（≥100 为重点）。", Note),
                Cell("B7", string.Empty, Note), Cell("C7", string.Empty, Note), Cell("D7", string.Empty, Note),
                Cell("E7", string.Empty, Note), Cell("F7", string.Empty, Note), Cell("G7", string.Empty, Note),
                Cell("H7", string.Empty, Note), Cell("I7", string.Empty, Note)));

            var worksheet = new Worksheet(
                new SheetProperties(new PageSetupProperties { FitToPage = true }),
                new SheetViews(new SheetView { WorkbookViewId = 0U, TabSelected = true }),
                new SheetFormatProperties { DefaultRowHeight = 18D, DefaultColumnWidth = 10D },
                new Columns(
                    new Column { Min = 1U, Max = 1U, Width = 6D, CustomWidth = true },
                    new Column { Min = 2U, Max = 2U, Width = 9D, CustomWidth = true },
                    new Column { Min = 3U, Max = 3U, Width = 22D, CustomWidth = true },
                    new Column { Min = 4U, Max = 4U, Width = 22D, CustomWidth = true },
                    new Column { Min = 5U, Max = 5U, Width = 8D, CustomWidth = true },
                    new Column { Min = 6U, Max = 6U, Width = 13D, CustomWidth = true },
                    new Column { Min = 7U, Max = 7U, Width = 15D, CustomWidth = true },
                    new Column { Min = 8U, Max = 8U, Width = 13D, CustomWidth = true },
                    new Column { Min = 9U, Max = 9U, Width = 8D, CustomWidth = true }),
                sheetData,
                new MergeCells(
                    Merge("A1:I1"), Merge("A2:D2"), Merge("E2:I2"),
                    Merge("A3:D3"), Merge("A6:F6"), Merge("A7:I7")),
                PrintSetup());

            worksheetPart.Worksheet = worksheet;

            workbookPart.Workbook.Sheets.Append(new Sheet
            {
                Id = workbookPart.GetIdOfPart(worksheetPart),
                SheetId = sheetId,
                Name = name
            });
        }

        private static void BuildDashboardSheet(WorkbookPart workbookPart, string name, uint sheetId)
        {
            var worksheetPart = workbookPart.AddNewPart<WorksheetPart>();
            var sheetData = new SheetData();

            sheetData.Append(Row(1, 38, Cell("A1", "2026 年第一季度经营看板", Title)));
            sheetData.Append(Row(2, 22,
                Cell("A2", "MANAGEMENT DASHBOARD  ·  数据截至 2026-03-31", Meta), Cell("B2", string.Empty, Meta),
                Cell("C2", string.Empty, Meta), Cell("D2", string.Empty, Meta), Cell("E2", string.Empty, Meta),
                Cell("F2", string.Empty, Meta), Cell("G2", string.Empty, Meta), Cell("H2", string.Empty, Meta),
                Cell("I2", string.Empty, Meta)));

            sheetData.Append(Row(4, 22,
                Cell("B4", "营业收入（万元）", KpiLabel), Cell("C4", string.Empty, KpiLabel),
                Cell("D4", "同比增长", KpiLabel), Cell("E4", string.Empty, KpiLabel),
                Cell("F4", "订单数量", KpiLabel), Cell("G4", string.Empty, KpiLabel),
                Cell("H4", "客户满意度", KpiLabel), Cell("I4", string.Empty, KpiLabel)));
            sheetData.Append(Row(5, 40,
                Cell("B5", "{{Kpi.Revenue:N1}}", KpiValue), Cell("C5", string.Empty, KpiValue),
                Cell("D5", "{{Kpi.Growth:P1}}", KpiValue), Cell("E5", string.Empty, KpiValue),
                Cell("F5", "{{Kpi.Orders:N0}}", KpiValue), Cell("G5", string.Empty, KpiValue),
                Cell("H5", "{{Kpi.Satisfaction:N1}}", KpiValue), Cell("I5", string.Empty, KpiValue)));

            sheetData.Append(Row(7, 26, Cell("A7", "区域收入", Section)));
            sheetData.Append(Row(8, 24,
                Cell("A8", "区域", Header), Cell("B8", "收入（万元）", Header),
                Cell("C8", "同比", Header), Cell("D8", "达成率", Header),
                Cell("E8", "订单数", Header), Cell("F8", "客单价", Header),
                Cell("G8", "重点客户", Header), Cell("H8", "备注", Header)));

            sheetData.Append(Row(9, 22,
                Cell("A9", "{{Items.Region}}", Body),
                Cell("B9", "{{Items.Amount:N2}}", Money),
                Cell("C9", "{{Items.Growth:P1}}", Money),
                Cell("D9", "{{Items.Rate:P0}}", Money),
                Cell("E9", "{{Items.Qty}}", Body),
                Cell("F9", "{{Items.Price:N2}}", Money),
                Cell("G9", "{{if Items.Qty >= 100}}是{{else}}否{{endif}}", Body),
                Cell("H9", "{{Items.Product}}", Body)));

            sheetData.Append(Row(10, 24,
                Cell("A10", "合计", Total),
                Cell("B10", "$=SUM(B{{$enumrowstart}}:B{{$enumrowend}})", Total),
                Cell("C10", "—", Total), Cell("D10", "—", Total), Cell("E10", "—", Total),
                Cell("F10", "—", Total), Cell("G10", "—", Total), Cell("H10", "—", Total)));

            sheetData.Append(Row(12, 22, Cell("A12", "看板说明", Section)));
            sheetData.Append(Row(13, 22, Cell("A13", "· 收入为确认收入（含税），按区域汇总；同比为与 2025 年同期对比。", Note)));
            sheetData.Append(Row(14, 22, Cell("A14", "· 客单价 = 金额 ÷ 数量；重点客户按数量 ≥ 100 自动判定。", Note)));
            sheetData.Append(Row(15, 22, Cell("A15", "· 本页数字直接取自明细，参与 SUM 与排序，不是文本。", Note)));

            var worksheet = new Worksheet(
                new SheetProperties(new PageSetupProperties { FitToPage = true }),
                new SheetViews(new SheetView { WorkbookViewId = 0U }),
                new SheetFormatProperties { DefaultRowHeight = 18D, DefaultColumnWidth = 10D },
                new Columns(
                    new Column { Min = 1U, Max = 1U, Width = 12D, CustomWidth = true },
                    new Column { Min = 2U, Max = 2U, Width = 16D, CustomWidth = true },
                    new Column { Min = 3U, Max = 3U, Width = 11D, CustomWidth = true },
                    new Column { Min = 4U, Max = 4U, Width = 11D, CustomWidth = true },
                    new Column { Min = 5U, Max = 5U, Width = 9D, CustomWidth = true },
                    new Column { Min = 6U, Max = 6U, Width = 13D, CustomWidth = true },
                    new Column { Min = 7U, Max = 7U, Width = 10D, CustomWidth = true },
                    new Column { Min = 8U, Max = 8U, Width = 22D, CustomWidth = true },
                    new Column { Min = 9U, Max = 9U, Width = 10D, CustomWidth = true }),
                sheetData,
                new MergeCells(
                    Merge("A1:I1"), Merge("A2:I2"),
                    Merge("B4:C4"), Merge("D4:E4"), Merge("F4:G4"), Merge("H4:I4"),
                    Merge("B5:C5"), Merge("D5:E5"), Merge("F5:G5"), Merge("H5:I5"),
                    Merge("A7:I7"), Merge("A12:I12"),
                    Merge("A13:I13"), Merge("A14:I14"), Merge("A15:I15")),
                PrintSetup());

            worksheetPart.Worksheet = worksheet;

            workbookPart.Workbook.Sheets.Append(new Sheet
            {
                Id = workbookPart.GetIdOfPart(worksheetPart),
                SheetId = sheetId,
                Name = name
            });
        }

        private static void BuildExpenseSheet(WorkbookPart workbookPart, string name, uint sheetId)        {
            var worksheetPart = workbookPart.AddNewPart<WorksheetPart>();
            var sheetData = new SheetData();

            sheetData.Append(Row(1, 30, Cell("A1", "费用汇总（万元）", Title)));
            sheetData.Append(Row(2, 24,
                Cell("A2", "部门", Header), Cell("B2", "预算", Header),
                Cell("C2", "实际", Header), Cell("D2", "差异", Header),
                Cell("E2", "差异率", Header), Cell("F2", "预算占比", Header),
                Cell("G2", "排名", Header), Cell("H2", "说明", Header)));

            sheetData.Append(Row(3, 22,
                Cell("A3", "{{Expenses.Dept}}", Body),
                Cell("B3", "{{Expenses.Budget:N2}}", Money),
                Cell("C3", "{{Expenses.Actual:N2}}", Money),
                Cell("D3", "{{Expenses.Diff:N2}}", Money),
                Cell("E3", "{{Expenses.Rate:P1}}", Money),
                Cell("F3", "{{Expenses.Share:P1}}", Money),
                Cell("G3", "{{Expenses.Rank}}", Body),
                Cell("H3", "{{Expenses.Note}}", Body)));

            sheetData.Append(Row(4, 24,
                Cell("A4", "合计", Total),
                Cell("B4", "$=SUM(B{{$enumrowstart}}:B{{$enumrowend}})", Total),
                Cell("C4", "$=SUM(C{{$enumrowstart}}:C{{$enumrowend}})", Total),
                Cell("D4", "$=SUM(D{{$enumrowstart}}:D{{$enumrowend}})", Total),
                Cell("E4", "—", Total), Cell("F4", "100.0%", Total),
                Cell("G4", "—", Total), Cell("H4", "—", Total)));

            sheetData.Append(Row(5, 22, Cell("A5", "@if(ShowVariance)", Body)));
            sheetData.Append(Row(6, 22,
                Cell("A6", "差异说明：{{VarianceNote}}", Meta), Cell("B6", string.Empty, Meta),
                Cell("C6", string.Empty, Meta), Cell("D6", string.Empty, Meta)));
            sheetData.Append(Row(7, 22, Cell("A7", "@else", Body)));
            sheetData.Append(Row(8, 22,
                Cell("A8", "差异说明：本期无重大差异。", Meta), Cell("B8", string.Empty, Meta),
                Cell("C8", string.Empty, Meta), Cell("D8", string.Empty, Meta)));
            sheetData.Append(Row(9, 22, Cell("A9", "@endif", Body)));
            sheetData.Append(Row(10, 22,
                Cell("A10", "编制：{{Author.Name}}    审核：财务部", Meta), Cell("B10", string.Empty, Meta),
                Cell("C10", string.Empty, Meta), Cell("D10", string.Empty, Meta)));

            var worksheet = new Worksheet(
                new SheetProperties(new PageSetupProperties { FitToPage = true }),
                new SheetViews(new SheetView { WorkbookViewId = 0U }),
                new SheetFormatProperties { DefaultRowHeight = 18D, DefaultColumnWidth = 10D },
                new Columns(
                    new Column { Min = 1U, Max = 1U, Width = 14D, CustomWidth = true },
                    new Column { Min = 2U, Max = 4U, Width = 15D, CustomWidth = true },
                    new Column { Min = 5U, Max = 5U, Width = 10D, CustomWidth = true },
                    new Column { Min = 6U, Max = 6U, Width = 11D, CustomWidth = true },
                    new Column { Min = 7U, Max = 7U, Width = 7D, CustomWidth = true },
                    new Column { Min = 8U, Max = 8U, Width = 36D, CustomWidth = true }),
                sheetData,
                new MergeCells(
                    Merge("A1:H1"), Merge("A6:H6"), Merge("A7:H7"),
                    Merge("A8:H8"), Merge("A9:H9"), Merge("A10:H10")),
                PrintSetup());

            worksheetPart.Worksheet = worksheet;

            workbookPart.Workbook.Sheets.Append(new Sheet
            {
                Id = workbookPart.GetIdOfPart(worksheetPart),
                SheetId = sheetId,
                Name = name
            });
        }

        private static PageSetup PrintSetup()
        {
            return new PageSetup
            {
                Orientation = OrientationValues.Landscape,
                PaperSize = 9U,
                FitToWidth = 1U,
                FitToHeight = 0U
            };
        }

        private static MergeCell Merge(string reference)
        {
            return new MergeCell { Reference = reference };
        }

        private static Row Row(uint index, double height, params Cell[] cells)
        {
            var row = new Row { RowIndex = index, Height = height, CustomHeight = true };
            foreach (var cell in cells) row.Append(cell);
            return row;
        }

        private static Cell Cell(string reference, string text, uint style)
        {
            return new Cell
            {
                CellReference = reference,
                StyleIndex = style,
                DataType = CellValues.InlineString,
                InlineString = new InlineString(new Text(text) { Space = SpaceProcessingModeValues.Preserve })
            };
        }

        /// <summary>带边框/底纹/数字格式的样式表。</summary>
        private static Stylesheet BuildStylesheet()
        {
            var navy = "1F3864";

            return new Stylesheet(
                new NumberingFormats(
                    new NumberingFormat { NumberFormatId = 164U, FormatCode = "yyyy/mm/dd" }) { Count = 1U },
                new Fonts(
                    new Font(new FontSize { Val = 11D }, new FontName { Val = "等线" }),
                    new Font(new Bold(), new FontSize { Val = 16D }, new Color { Rgb = "FFFFFF" },
                        new FontName { Val = "Microsoft YaHei" }),
                    new Font(new Bold(), new FontSize { Val = 10D }, new Color { Rgb = navy },
                        new FontName { Val = "Microsoft YaHei" }),
                    new Font(new FontSize { Val = 10D }, new Color { Rgb = "333333" },
                        new FontName { Val = "Microsoft YaHei" }),
                    new Font(new Bold(), new FontSize { Val = 10D }, new Color { Rgb = navy },
                        new FontName { Val = "Microsoft YaHei" }),
                    new Font(new Bold(), new FontSize { Val = 22D }, new Color { Rgb = navy },
                        new FontName { Val = "Microsoft YaHei" }),
                    new Font(new FontSize { Val = 9D }, new Color { Rgb = "7F7F7F" },
                        new FontName { Val = "Microsoft YaHei" })) { Count = 7U },
                new Fills(
                    new Fill(new PatternFill { PatternType = PatternValues.None }),
                    new Fill(new PatternFill { PatternType = PatternValues.Gray125 }),
                    new Fill(new PatternFill { PatternType = PatternValues.Solid, ForegroundColor = new ForegroundColor { Rgb = navy } }),
                    new Fill(new PatternFill { PatternType = PatternValues.Solid, ForegroundColor = new ForegroundColor { Rgb = "D9E2F3" } }),
                    new Fill(new PatternFill { PatternType = PatternValues.Solid, ForegroundColor = new ForegroundColor { Rgb = "F2F2F2" } }),
                    new Fill(new PatternFill { PatternType = PatternValues.Solid, ForegroundColor = new ForegroundColor { Rgb = "F5F7FA" } })) { Count = 6U },
                new Borders(
                    new Border(new LeftBorder(), new RightBorder(), new TopBorder(), new BottomBorder(), new DiagonalBorder()),
                    new Border(
                        new LeftBorder { Style = BorderStyleValues.Thin, Color = new Color { Rgb = "BFBFBF" } },
                        new RightBorder { Style = BorderStyleValues.Thin, Color = new Color { Rgb = "BFBFBF" } },
                        new TopBorder { Style = BorderStyleValues.Thin, Color = new Color { Rgb = "BFBFBF" } },
                        new BottomBorder { Style = BorderStyleValues.Thin, Color = new Color { Rgb = "BFBFBF" } },
                        new DiagonalBorder())) { Count = 2U },
                new CellStyleFormats(new CellFormat { NumberFormatId = 0U, FontId = 0U, FillId = 0U, BorderId = 0U }) { Count = 1U },
                new CellFormats(
                    // 0 默认
                    new CellFormat { NumberFormatId = 0U, FontId = 0U, FillId = 0U, BorderId = 0U },
                    // 1 标题
                    new CellFormat
                    {
                        NumberFormatId = 0U, FontId = 1U, FillId = 2U, BorderId = 1U,
                        ApplyFont = true, ApplyFill = true, ApplyBorder = true, ApplyAlignment = true,
                        Alignment = new Alignment { Horizontal = HorizontalAlignmentValues.Center, Vertical = VerticalAlignmentValues.Center }
                    },
                    // 2 表头
                    new CellFormat
                    {
                        NumberFormatId = 0U, FontId = 2U, FillId = 3U, BorderId = 1U,
                        ApplyFont = true, ApplyFill = true, ApplyBorder = true, ApplyAlignment = true,
                        Alignment = new Alignment { Horizontal = HorizontalAlignmentValues.Center, Vertical = VerticalAlignmentValues.Center }
                    },
                    // 3 正文
                    new CellFormat
                    {
                        NumberFormatId = 0U, FontId = 3U, FillId = 0U, BorderId = 1U,
                        ApplyFont = true, ApplyBorder = true, ApplyAlignment = true,
                        Alignment = new Alignment { Vertical = VerticalAlignmentValues.Center }
                    },
                    // 4 金额
                    new CellFormat
                    {
                        NumberFormatId = 4U, FontId = 3U, FillId = 0U, BorderId = 1U,
                        ApplyNumberFormat = true, ApplyFont = true, ApplyBorder = true, ApplyAlignment = true,
                        Alignment = new Alignment { Horizontal = HorizontalAlignmentValues.Right, Vertical = VerticalAlignmentValues.Center }
                    },
                    // 5 日期
                    new CellFormat
                    {
                        NumberFormatId = 164U, FontId = 3U, FillId = 0U, BorderId = 1U,
                        ApplyNumberFormat = true, ApplyFont = true, ApplyBorder = true, ApplyAlignment = true,
                        Alignment = new Alignment { Horizontal = HorizontalAlignmentValues.Center, Vertical = VerticalAlignmentValues.Center }
                    },
                    // 6 合计
                    new CellFormat
                    {
                        NumberFormatId = 4U, FontId = 4U, FillId = 4U, BorderId = 1U,
                        ApplyNumberFormat = true, ApplyFont = true, ApplyFill = true, ApplyBorder = true, ApplyAlignment = true,
                        Alignment = new Alignment { Horizontal = HorizontalAlignmentValues.Right, Vertical = VerticalAlignmentValues.Center }
                    },
                    // 7 KPI 标签
                    new CellFormat
                    {
                        NumberFormatId = 0U, FontId = 3U, FillId = 5U, BorderId = 1U,
                        ApplyFont = true, ApplyFill = true, ApplyBorder = true, ApplyAlignment = true,
                        Alignment = new Alignment { Horizontal = HorizontalAlignmentValues.Center, Vertical = VerticalAlignmentValues.Center }
                    },
                    // 8 KPI 数值
                    new CellFormat
                    {
                        NumberFormatId = 0U, FontId = 5U, FillId = 5U, BorderId = 1U,
                        ApplyFont = true, ApplyFill = true, ApplyBorder = true, ApplyAlignment = true,
                        Alignment = new Alignment { Horizontal = HorizontalAlignmentValues.Center, Vertical = VerticalAlignmentValues.Center }
                    },
                    // 9 小标题
                    new CellFormat
                    {
                        NumberFormatId = 0U, FontId = 2U, FillId = 0U, BorderId = 0U,
                        ApplyFont = true, ApplyAlignment = true,
                        Alignment = new Alignment { Horizontal = HorizontalAlignmentValues.Left, Vertical = VerticalAlignmentValues.Center }
                    },
                    // 10 说明
                    new CellFormat
                    {
                        NumberFormatId = 0U, FontId = 6U, FillId = 0U, BorderId = 0U,
                        ApplyFont = true, ApplyAlignment = true,
                        Alignment = new Alignment { Horizontal = HorizontalAlignmentValues.Left, Vertical = VerticalAlignmentValues.Center, WrapText = true }
                    },
                    // 11 元信息（无边框）
                    new CellFormat
                    {
                        NumberFormatId = 0U, FontId = 3U, FillId = 0U, BorderId = 0U,
                        ApplyFont = true, ApplyAlignment = true,
                        Alignment = new Alignment { Horizontal = HorizontalAlignmentValues.Left, Vertical = VerticalAlignmentValues.Center }
                    }) { Count = 12U });
        }

        // ------------------------------------------------------------------ 自检
        private static void Report(string path)
        {
            using (var stream = File.OpenRead(path))
            using (var document = SpreadsheetDocument.Open(stream, false))
            {
                var workbookPart = document.WorkbookPart;
                var sheets = workbookPart.Workbook.Sheets.Elements<Sheet>();
                Console.WriteLine("自检：");

                foreach (var sheet in sheets)
                {
                    var part = (WorksheetPart)workbookPart.GetPartById(sheet.Id.Value);
                    var rows = part.Worksheet.GetFirstChild<SheetData>().Elements<Row>().Count();
                    var merges = part.Worksheet.GetFirstChild<MergeCells>();
                    var mergeCount = merges == null ? 0 : merges.Elements<MergeCell>().Count();
                    var formulaCount = 0;
                    foreach (var cell in part.Worksheet.Descendants<Cell>())
                    {
                        if (cell.CellFormula != null) formulaCount++;
                    }
                    Console.WriteLine("  " + sheet.Name + "：行 " + rows + "，合并 " + mergeCount + "，公式 " + formulaCount);
                }
            }
        }
    }
}
