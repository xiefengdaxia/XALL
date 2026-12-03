using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.IO;
using System.Linq;
using System.Text;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using XAll.XWord;
using A = DocumentFormat.OpenXml.Drawing;
using DColor = System.Drawing.Color;
using DFont = System.Drawing.Font;
using W = DocumentFormat.OpenXml.Wordprocessing;

namespace XWord.Samples
{
    /// <summary>
    /// 示例：用一份「项目服务验收报告」模板，演示 XWord 的全部能力：
    /// 跨 run 标签、多级键、数字/日期格式、页眉页脚、带样式的表格行循环、
    /// 表格行内逐行图片、段落内条件与跨段落条件、彩色文字、超链接、Stream 重载。
    /// </summary>
    internal static class Program
    {
        private static readonly string Navy = "1F3864";
        private static readonly string Blue = "2F5597";
        private static readonly string Grey = "595959";
        private static readonly string LightGrey = "D9D9D9";
        private static readonly string HeaderFill = "1F3864";
        private static readonly string ZebraFill = "EDF2F9";

        private static int Main(string[] args)
        {
            var root = Path.GetFullPath(Path.Combine(AppDomain.CurrentDomain.BaseDirectory, @"..\..\..\..\..\"));
            var output = args.Length > 0 ? args[0] : Path.Combine(root, "samples", "output");
            Directory.CreateDirectory(output);

            var templatePath = Path.Combine(output, "template.docx");
            var outputPath = Path.Combine(output, "report.docx");

            // 运行期生成照片，示例不依赖外部素材。
            var photos = new[]
            {
                CreatePhoto("设备安装", DColor.FromArgb(47, 85, 151)),
                CreatePhoto("系统调试", DColor.FromArgb(198, 155, 79)),
                CreatePhoto("培训交付", DColor.FromArgb(76, 140, 110)),
                CreatePhoto("现场验收", DColor.FromArgb(120, 96, 160))
            };

            File.WriteAllBytes(templatePath, BuildTemplate());

            var data = BuildData(photos);
            WordTemplate.SaveAsByTemplate(outputPath, templatePath, data);

            Console.WriteLine("模板：" + templatePath);
            Console.WriteLine("成品：" + outputPath);
            Console.WriteLine();
            Console.WriteLine("演示的能力：");
            Console.WriteLine("  · 跨 run 标签 / 多级键 / 数字与日期格式");
            Console.WriteLine("  · 页眉页脚（文本 + PAGE/NUMPAGES 域）");
            Console.WriteLine("  · 带样式的表格行循环（表头底纹、斑马纹、列宽、行高）");
            Console.WriteLine("  · 表格行内逐行图片（每行一张现场照片）");
            Console.WriteLine("  · 段落内条件 {{if}} 与跨段落 @if … @endif");
            Console.WriteLine("  · 彩色文字 + 超链接");
            Console.WriteLine("  · Stream 重载（同一模板从内存流渲染）");
            Console.WriteLine();

            // 演示 Stream 重载：从内存流读模板、写到内存流，结果与 SaveAsByTemplate 内容一致。
            using (var input = new MemoryStream(File.ReadAllBytes(templatePath)))
            using (var streamed = new MemoryStream())
            {
                WordTemplate.Render(input, streamed, data);
                var same = BodyText(streamed.ToArray()) == BodyText(File.ReadAllBytes(outputPath));
                Console.WriteLine("Stream 重载自检：" + (same ? "通过" : "内容不一致") +
                                  "（" + streamed.Length + " bytes）");
            }

            Report(outputPath);
            return 0;
        }

        private static Dictionary<string, object> BuildData(byte[][] photos)
        {
            var items = new List<object>
            {
                Detail(1, "设备安装与布线", 2, 18000m, photos[0], "设备就位、线缆标识清晰，走线符合工艺要求。"),
                Detail(2, "控制系统调试", 3, 12000m, photos[1], "采集延迟稳定在 3 秒内，异常告警联调通过。"),
                Detail(3, "用户培训（2 天）", 2, 6500m, photos[2], "完成 3 个角色、共 28 人的操作培训与考核。"),
                Detail(4, "现场验收与移交", 1, 9000m, photos[3], "双方现场确认验收结果，资料清单已移交。"),
                Detail(5, "一年期运维保障", 12, 3200m, null, "7×24 远程支持，季度巡检 4 次。")
            };

            var user = new Dictionary<string, object>
            {
                { "Name", "张三" },
                { "Email", "zhangsan@example.com" }
            };

            return new Dictionary<string, object>
            {
                { "DocNo", "XALL-AC-2026-0387" },
                { "Title", "项目服务验收报告" },
                { "Customer", "华东智造集团有限公司" },
                { "Project", "智能产线数据采集与报表平台" },
                { "Contract", "HT-2026-EC-0117" },
                { "Date", new DateTime(2026, 12, 3) },
                { "Author", user },
                { "Reviewer", "李四" },
                { "IsVIP", true },
                { "ServiceLevel", "金牌" },
                { "Subtotal", 121700m },
                { "Discount", 9700m },
                { "Total", 112000m },
                { "SignatureDate", new DateTime(2026, 12, 5) },
                { "Items", items },
                { "ItemCount", items.Count },
                {
                    "Stamp",
                    new XWordColorText("已验收", "#2E7D32", "#E8F5E9")
                },
                {
                    "ReportLink",
                    new XWordHyperLink("在线验收单：https://github.com/xiefengdaxia/XALL",
                        "https://github.com/xiefengdaxia/XALL")
                }
            };
        }

        private static Dictionary<string, object> Detail(int no, string name, int qty, decimal price,
            byte[] photo, string note)
        {
            var item = new Dictionary<string, object>
            {
                { "No", no },
                { "Name", name },
                { "Qty", qty },
                { "Price", price },
                { "Amount", qty * price },
                { "Note", note }
            };
            if (photo != null) item["Photo"] = new XWordPicture(photo) { WidthEmu = 685800, HeightEmu = 514350 };
            return item;
        }

        // ------------------------------------------------------------------ 模板
        private static byte[] BuildTemplate()
        {
            var stream = new MemoryStream();
            using (var document = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
            {
                var main = document.AddMainDocumentPart();
                var body = new Body();

                // ---------------- 封面
                body.Append(CoverBand());
                Spacer(body, 22);
                body.Append(Text("SERVICE ACCEPTANCE REPORT", 10, false, Blue, JustificationValues.Left, 4, true));
                body.Append(Text("{{Title}}", 24, true, Navy, JustificationValues.Left, 6, true));
                body.Append(Text("{{Customer}} · {{Project}}", 11, false, Grey, JustificationValues.Left, 20, false));

                var info = new Table(new TableProperties(
                        Borderless(),
                        new TableWidth { Width = "9000", Type = TableWidthUnitValues.Dxa },
                        new TableLayout { Type = TableLayoutValues.Fixed }),
                    new TableGrid(new GridColumn { Width = "2600" }, new GridColumn { Width = "6400" }));

                info.Append(InfoRow("客户名称", "{{Customer}}"));
                info.Append(InfoRow("项目名称", "{{Project}}"));
                info.Append(InfoRow("合同编号", "{{Contract}}"));
                info.Append(InfoRow("验收日期", "{{Date:yyyy年MM月dd日}}"));
                info.Append(InfoRow("编制 / 审核", "{{Author.Name}} / {{Reviewer}}"));
                info.Append(InfoRow("文档编号", "{{DocNo}}"));
                body.Append(info);

                Spacer(body, 18);
                body.Append(Text("服务等级：{{if IsVIP}}金牌（SLA 4 小时响应）{{else}}标准（SLA 24 小时响应）{{endif}}",
                    11, false, Grey, JustificationValues.Left, 12, false));
                body.Append(Text("本报告由 XALL 模板引擎生成，所有数据来自项目执行台账。",
                    9, false, Grey, JustificationValues.Left, 0, false));

                Spacer(body, 26);
                body.Append(MetaStrip(new[]
                {
                    "文档编号", "{{DocNo}}", "版本", "V1.0", "密级", "机密"
                }));
                body.Append(PageBreak());

                // ---------------- 一、项目概况
                body.Append(Heading("一、项目概况", 1));
                body.Append(BodyText(
                    "受 {{Customer}} 委托，XALL 于 2026 年完成「{{Project}}」的实施与交付。" +
                    "本报告汇总服务内容、费用结算与现场验收情况，作为双方结算与质保的依据。"));
                body.Append(BodyText(
                    "项目自合同签订后 6 周内完成上线，关键指标达到合同约定：数据采集延迟低于 3 秒，" +
                    "报表生成成功率 99.98%，用户培训覆盖率 100%。"));
                body.Append(KpiStrip(
                    new[] { "服务明细", "合同金额（元）", "服务周期" },
                    new[] { "{{ItemCount}} 项", "{{Total:N2}}", "6 周" }));

                // ---------------- 二、服务明细
                body.Append(Heading("二、服务明细", 1));
                var detail = new Table(new TableProperties(
                        Borderless(),
                        new TableWidth { Width = "9000", Type = TableWidthUnitValues.Dxa },
                        new TableLayout { Type = TableLayoutValues.Fixed }),
                    new TableGrid(
                        new GridColumn { Width = "700" }, new GridColumn { Width = "3400" },
                        new GridColumn { Width = "900" }, new GridColumn { Width = "1300" },
                        new GridColumn { Width = "1600" }, new GridColumn { Width = "1100" }));

                detail.Append(HeaderRow("序号", "服务内容", "数量", "单价（元）", "金额（元）", "等级"));
                detail.Append(DataRow(
                    "{{Items.No}}", "{{Items.Name}}", "{{Items.Qty}}", "{{Items.Price:N2}}",
                    "{{Items.Amount:N2}}", "{{if Items.Qty >= 2}}重点{{else}}常规{{endif}}"));
                body.Append(detail);

                // ---------------- 三、费用汇总
                body.Append(Heading("三、费用汇总", 1));
                var summary = new Table(new TableProperties(
                        Borderless(),
                        new TableWidth { Width = "5600", Type = TableWidthUnitValues.Dxa },
                        new TableLayout { Type = TableLayoutValues.Fixed },
                        new TableJustification { Val = TableRowAlignmentValues.Right }),
                    new TableGrid(new GridColumn { Width = "3400" }, new GridColumn { Width = "2200" }));

                summary.Append(SummaryRow("服务小计", "{{Subtotal:N2}}", false));
                summary.Append(SummaryRow("合同优惠", "-{{Discount:N2}}", false));
                summary.Append(SummaryRow("应付合计（元）", "{{Total:N2}}", true));
                body.Append(summary);

                body.Append(BodyText("@if(Total >= 100000)"));
                body.Append(BodyText("本合同达到大额合同标准，按 8 折结算，质保期延长至 18 个月。"));
                body.Append(BodyText("@else"));
                body.Append(BodyText("本合同按标准折扣结算，质保期为 12 个月。"));
                body.Append(BodyText("@endif"));

                // ---------------- 四、现场照片
                body.Append(Heading("四、现场照片", 1));
                var photosTable = new Table(new TableProperties(
                        Borderless(),
                        new TableWidth { Width = "9000", Type = TableWidthUnitValues.Dxa },
                        new TableLayout { Type = TableLayoutValues.Fixed }),
                    new TableGrid(new GridColumn { Width = "1900" }, new GridColumn { Width = "2500" },
                        new GridColumn { Width = "4600" }));
                photosTable.Append(PhotoRow("{{Items.Photo}}", "{{Items.Name}}", "{{Items.Note}}"));
                body.Append(photosTable);

                // ---------------- 五、相关资料
                body.Append(Heading("五、相关资料", 1));
                body.Append(BodyText("在线验收单（点击打开）："));
                body.Append(Text("{{ReportLink}}", 11, false, Blue, JustificationValues.Left, 10, false));
                body.Append(Callout("验收结论", "{{Stamp}}", "E8F5E9", "2E7D32"));

                // ---------------- 签章
                body.Append(Heading("六、签章确认", 1));
                var sign = new Table(new TableProperties(
                        Borderless(),
                        new TableWidth { Width = "9000", Type = TableWidthUnitValues.Dxa },
                        new TableLayout { Type = TableLayoutValues.Fixed }),
                    new TableGrid(new GridColumn { Width = "4500" }, new GridColumn { Width = "4500" }));
                sign.Append(SignRow("甲方（盖章）：{{Customer}}", "乙方（盖章）：XALL Software"));
                sign.Append(SignRow("授权代表：", "授权代表：{{Author.Name}}"));
                sign.Append(SignRow("日期：{{SignatureDate:yyyy年MM月dd日}}", "日期：{{SignatureDate:yyyy年MM月dd日}}"));
                body.Append(sign);

                main.Document = new Document(body);

                // ---------------- 页眉页脚
                var headerPart = main.AddNewPart<HeaderPart>();
                headerPart.Header = BuildHeader();
                var footerPart = main.AddNewPart<FooterPart>();
                footerPart.Footer = BuildFooter();

                var section = new SectionProperties();
                section.Append(new HeaderReference { Type = HeaderFooterValues.Default, Id = main.GetIdOfPart(headerPart) });
                section.Append(new FooterReference { Type = HeaderFooterValues.Default, Id = main.GetIdOfPart(footerPart) });
                section.Append(new PageSize { Width = 11906U, Height = 16838U });
                section.Append(new PageMargin
                {
                    Top = 1134, Bottom = 1134, Left = 1134, Right = 1134,
                    Header = 567, Footer = 567, Gutter = 0
                });
                body.Append(section);
            }
            return stream.ToArray();
        }

        private static Header BuildHeader()
        {
            var header = new Header();
            var table = new Table(new TableProperties(
                    new TableBorders(new BottomBorder { Val = BorderValues.Single, Size = 6, Color = Blue }),
                    new TableWidth { Width = "5000", Type = TableWidthUnitValues.Pct },
                    new TableLayout { Type = TableLayoutValues.Fixed }),
                new TableGrid(new GridColumn { Width = "6000" }, new GridColumn { Width = "3000" }));

            var row = new TableRow(
                Cell(null, Text("XALL SOFTWARE  ·  项目服务验收报告", 9, true, Blue)),
                Cell(null, Text("机密 · {{DocNo}}", 9, false, Grey, JustificationValues.Right)));
            table.Append(row);
            header.Append(table);
            header.Append(SpacerPara(4));
            return header;
        }

        private static Footer BuildFooter()
        {
            var footer = new Footer();
            var table = new Table(new TableProperties(
                    new TableBorders(new TopBorder { Val = BorderValues.Single, Size = 4, Color = LightGrey }),
                    new TableWidth { Width = "5000", Type = TableWidthUnitValues.Pct },
                    new TableLayout { Type = TableLayoutValues.Fixed }),
                new TableGrid(new GridColumn { Width = "6000" }, new GridColumn { Width = "3000" }));

            var right = new Paragraph(
                new ParagraphProperties(new Justification { Val = JustificationValues.Right }),
                SmallRun("第 "),
                new SimpleField(new Run(new Text("1"))) { Instruction = " PAGE " },
                SmallRun(" 页 / 共 "),
                new SimpleField(new Run(new Text("1"))) { Instruction = " NUMPAGES " },
                SmallRun(" 页"));

            table.Append(new TableRow(
                Cell(null, Text("XALL Software Co., Ltd.  ·  www.example.com", 8, false, Grey)),
                Cell(null, right)));

            footer.Append(table);
            return footer;
        }

        /// <summary>页脚小字 run。</summary>
        private static Run SmallRun(string text)
        {
            return new Run(new RunProperties(
                    new FontSize { Val = "16" },
                    new W.Color { Val = Grey },
                    new RunFonts { Ascii = "Microsoft YaHei", EastAsia = "Microsoft YaHei" }),
                new Text(text) { Space = SpaceProcessingModeValues.Preserve });
        }

        // ------------------------------------------------------------------ 数据行
        private static TableRow HeaderRow(params string[] values)
        {
            var row = new TableRow(new TableRowProperties(
                new TableRowHeight { Val = 480U, HeightType = HeightRuleValues.AtLeast },
                new CantSplit(), new TableHeader()));

            for (var i = 0; i < values.Length; i++)
            {
                row.Append(Cell(HeaderFill, Text(values[i], 10, true, "FFFFFF", JustificationValues.Center), true));
            }
            return row;
        }

        private static TableRow DataRow(params string[] values)
        {
            var row = new TableRow(new TableRowProperties(
                new TableRowHeight { Val = 420U, HeightType = HeightRuleValues.AtLeast }));
            for (var i = 0; i < values.Length; i++)
            {
                var align = i >= 2 && i <= 4
                    ? JustificationValues.Right
                    : i == 5 ? JustificationValues.Center : JustificationValues.Left;

                row.Append(Cell(null, Text(values[i], 10, false, Grey, align)));
            }
            return row;
        }

        private static TableRow SummaryRow(string label, string value, bool strong)
        {
            var row = new TableRow(new TableRowProperties(
                new TableRowHeight { Val = 420U, HeightType = HeightRuleValues.AtLeast },
                new CantSplit()));

            row.Append(Cell(null, Text(label, strong ? 11 : 10, strong, strong ? Navy : Grey, JustificationValues.Right)));
            row.Append(Cell(strong ? "D9E2F3" : null,
                Text(value, strong ? 11 : 10, strong, strong ? Navy : Grey, JustificationValues.Right)));
            return row;
        }

        private static TableRow PhotoRow(params string[] headerValues)
        {
            var row = new TableRow(new TableRowProperties(
                new TableRowHeight { Val = 900U, HeightType = HeightRuleValues.AtLeast }));
            row.Append(Cell(null, Text(headerValues[0], 16, false, Grey, JustificationValues.Center)));
            row.Append(Cell(null, Text(headerValues[1], 10, true, Navy)));
            row.Append(Cell(null, Text(headerValues[2], 9, false, Grey)));
            return row;
        }

        private static TableRow SignRow(params string[] values)
        {
            var row = new TableRow(new TableRowProperties(
                new TableRowHeight { Val = 700U, HeightType = HeightRuleValues.AtLeast }));
            foreach (var value in values)
            {
                row.Append(Cell(null, Text(value, 10, false, Grey, JustificationValues.Left)));
            }
            return row;
        }

        private static TableRow InfoRow(string label, string value)
        {
            var row = new TableRow(new TableRowProperties(
                new TableRowHeight { Val = 420U, HeightType = HeightRuleValues.AtLeast }));
            row.Append(Cell("F2F2F2", Text(label, 10, true, Navy)));
            row.Append(Cell(null, Text(value, 10, false, Grey)));
            return row;
        }

        // ------------------------------------------------------------------ 基础构件
        private static TableCell Cell(string fill, Paragraph paragraph, bool header = false)
        {
            var properties = new TableCellProperties(
                new TableCellWidth { Width = "0", Type = TableWidthUnitValues.Auto },
                new TableCellVerticalAlignment { Val = TableVerticalAlignmentValues.Center },
                new TableCellMargin(
                    new TopMargin { Width = "80", Type = TableWidthUnitValues.Dxa },
                    new LeftMargin { Width = "100", Type = TableWidthUnitValues.Dxa },
                    new BottomMargin { Width = "80", Type = TableWidthUnitValues.Dxa },
                    new RightMargin { Width = "100", Type = TableWidthUnitValues.Dxa }));

            if (!string.IsNullOrEmpty(fill))
            {
                properties.Append(new Shading { Val = ShadingPatternValues.Clear, Fill = fill });
                if (!header && fill == ZebraFill)
                {
                    // 斑马纹可选，这里保留入口
                }
            }

            return new TableCell(properties, paragraph);
        }

        private static TableBorders Borderless()
        {
            return new TableBorders(
                new TopBorder { Val = BorderValues.Single, Size = 4, Color = LightGrey },
                new LeftBorder { Val = BorderValues.Single, Size = 4, Color = LightGrey },
                new BottomBorder { Val = BorderValues.Single, Size = 4, Color = LightGrey },
                new RightBorder { Val = BorderValues.Single, Size = 4, Color = LightGrey },
                new InsideHorizontalBorder { Val = BorderValues.Single, Size = 4, Color = LightGrey },
                new InsideVerticalBorder { Val = BorderValues.Single, Size = 4, Color = LightGrey });
        }

        // ------------------------------------------------------------------ 版式构件
        private static Table CoverBand()
        {
            var table = new Table(new TableProperties(
                    new TableWidth { Width = "5000", Type = TableWidthUnitValues.Pct },
                    new TableLayout { Type = TableLayoutValues.Fixed },
                    new TableCellMarginDefault(
                        new TopMargin { Width = "120", Type = TableWidthUnitValues.Dxa },
                        new BottomMargin { Width = "120", Type = TableWidthUnitValues.Dxa },
                        new LeftMargin { Width = "140", Type = TableWidthUnitValues.Dxa },
                        new RightMargin { Width = "140", Type = TableWidthUnitValues.Dxa })),
                new TableGrid(new GridColumn { Width = "5600" }, new GridColumn { Width = "3400" }));

            var row = new TableRow(new TableRowProperties(
                new TableRowHeight { Val = 620U, HeightType = HeightRuleValues.AtLeast }));

            row.Append(BandCell("XALL SOFTWARE  ·  项目交付中心", "5600", 10, true, "FFFFFF",
                JustificationValues.Left));
            row.Append(BandCell("交付验收  ·  CONFIDENTIAL", "3400", 9, false, "C69B4F",
                JustificationValues.Right));

            table.Append(row);
            return table;
        }

        private static TableCell BandCell(string text, string width, int size, bool bold, string color,
            JustificationValues alignment)
        {
            return new TableCell(
                new TableCellProperties(
                    new TableCellWidth { Width = width, Type = TableWidthUnitValues.Dxa },
                    new Shading { Val = ShadingPatternValues.Clear, Fill = HeaderFill },
                    new TableCellVerticalAlignment { Val = TableVerticalAlignmentValues.Center },
                    new TableCellMargin(
                        new TopMargin { Width = "120", Type = TableWidthUnitValues.Dxa },
                        new BottomMargin { Width = "120", Type = TableWidthUnitValues.Dxa },
                        new LeftMargin { Width = "140", Type = TableWidthUnitValues.Dxa },
                        new RightMargin { Width = "140", Type = TableWidthUnitValues.Dxa })),
                Text(text, size, bold, color, alignment));
        }

        /// <summary>文档控制条：标签/值交替的一行表格。</summary>
        private static Table MetaStrip(string[] cells)
        {
            var widths = new[] { "1500", "3000", "900", "1500", "900", "1200" };
            var table = new Table(new TableProperties(
                    new TableWidth { Width = "5000", Type = TableWidthUnitValues.Pct },
                    new TableLayout { Type = TableLayoutValues.Fixed },
                    new TableBorders(
                        new TopBorder { Val = BorderValues.Single, Size = 12, Color = Blue },
                        new BottomBorder { Val = BorderValues.Single, Size = 4, Color = LightGrey })),
                new TableGrid(
                    new GridColumn { Width = widths[0] }, new GridColumn { Width = widths[1] },
                    new GridColumn { Width = widths[2] }, new GridColumn { Width = widths[3] },
                    new GridColumn { Width = widths[4] }, new GridColumn { Width = widths[5] }));

            var row = new TableRow(new TableRowProperties(
                new TableRowHeight { Val = 480U, HeightType = HeightRuleValues.AtLeast }));

            for (var i = 0; i < cells.Length && i < widths.Length; i++)
            {
                var isLabel = i % 2 == 0;
                row.Append(new TableCell(
                    new TableCellProperties(
                        new TableCellWidth { Width = widths[i], Type = TableWidthUnitValues.Dxa },
                        new Shading { Val = ShadingPatternValues.Clear, Fill = "F5F7FA" },
                        new TableCellVerticalAlignment { Val = TableVerticalAlignmentValues.Center },
                        new TableCellMargin(
                            new TopMargin { Width = "100", Type = TableWidthUnitValues.Dxa },
                            new BottomMargin { Width = "100", Type = TableWidthUnitValues.Dxa },
                            new LeftMargin { Width = "140", Type = TableWidthUnitValues.Dxa },
                            new RightMargin { Width = "100", Type = TableWidthUnitValues.Dxa })),
                    Text(cells[i], isLabel ? 9 : 10, !isLabel, isLabel ? Grey : Navy)));
            }

            table.Append(row);
            return table;
        }

        private static Paragraph PageBreak()
        {
            return new Paragraph(new Run(new Break { Type = BreakValues.Page }));
        }

        /// <summary>三格指标条：浅底 + 顶部细线，用来放关键数字。</summary>
        private static Table KpiStrip(string[] labels, string[] values)
        {
            var table = new Table(new TableProperties(
                    new TableWidth { Width = "5000", Type = TableWidthUnitValues.Pct },
                    new TableLayout { Type = TableLayoutValues.Fixed },
                    new TableBorders(
                        new TopBorder { Val = BorderValues.Single, Size = 12, Color = Blue },
                        new BottomBorder { Val = BorderValues.Single, Size = 4, Color = LightGrey })),
                new TableGrid(new GridColumn { Width = "3000" }, new GridColumn { Width = "3000" },
                    new GridColumn { Width = "3000" }));

            var row = new TableRow(new TableRowProperties(
                new TableRowHeight { Val = 620U, HeightType = HeightRuleValues.AtLeast }));

            for (var i = 0; i < labels.Length; i++)
            {
                var cell = new TableCell(
                    new TableCellProperties(
                        new TableCellWidth { Width = "3000", Type = TableWidthUnitValues.Dxa },
                        new Shading { Val = ShadingPatternValues.Clear, Fill = "F5F7FA" },
                        new TableCellVerticalAlignment { Val = TableVerticalAlignmentValues.Center },
                        new TableCellMargin(
                            new TopMargin { Width = "120", Type = TableWidthUnitValues.Dxa },
                            new BottomMargin { Width = "120", Type = TableWidthUnitValues.Dxa },
                            new LeftMargin { Width = "180", Type = TableWidthUnitValues.Dxa },
                            new RightMargin { Width = "180", Type = TableWidthUnitValues.Dxa })),
                    Text(labels[i], 9, false, Grey, JustificationValues.Left, 2),
                    Text(values[i], 16, true, Navy, JustificationValues.Left, 0));

                row.Append(cell);
            }

            table.Append(row);
            return table;
        }

        /// <summary>浅底 + 左侧色条的提示框。</summary>
        private static Table Callout(string label, string value, string fill, string accent)
        {
            var table = new Table(new TableProperties(
                    new TableWidth { Width = "5000", Type = TableWidthUnitValues.Pct },
                    new TableLayout { Type = TableLayoutValues.Fixed },
                    new TableBorders(
                        new TopBorder { Val = BorderValues.Nil },
                        new BottomBorder { Val = BorderValues.Nil },
                        new LeftBorder { Val = BorderValues.Nil },
                        new RightBorder { Val = BorderValues.Nil },
                        new InsideHorizontalBorder { Val = BorderValues.Nil },
                        new InsideVerticalBorder { Val = BorderValues.Nil })),
                new TableGrid(new GridColumn { Width = "9000" }));

            var cell = new TableCell(
                new TableCellProperties(
                    new TableCellWidth { Width = "9000", Type = TableWidthUnitValues.Dxa },
                    new Shading { Val = ShadingPatternValues.Clear, Fill = fill },
                    new TableCellBorders(new LeftBorder { Val = BorderValues.Single, Size = 24, Color = accent }),
                    new TableCellMargin(
                        new TopMargin { Width = "140", Type = TableWidthUnitValues.Dxa },
                        new BottomMargin { Width = "140", Type = TableWidthUnitValues.Dxa },
                        new LeftMargin { Width = "220", Type = TableWidthUnitValues.Dxa },
                        new RightMargin { Width = "160", Type = TableWidthUnitValues.Dxa })),
                Text(label, 9, false, Grey, JustificationValues.Left, 2),
                Text(value, 13, true, accent, JustificationValues.Left, 0));

            table.Append(new TableRow(cell));
            return table;
        }

        private static Paragraph Heading(string text, int level)        {
            var size = level <= 1 ? 15 : 12;
            var properties = new ParagraphProperties(
                new KeepNext(),
                new ParagraphBorders(new BottomBorder { Val = BorderValues.Single, Size = 6, Color = Blue }),
                new SpacingBetweenLines { Before = "260", After = "120", Line = "276", LineRule = LineSpacingRuleValues.Auto });

            var runProperties = new RunProperties(
                new Bold(),
                new FontSize { Val = (size * 2).ToString() },
                new W.Color { Val = Navy },
                new RunFonts { Ascii = "Microsoft YaHei", HighAnsi = "Microsoft YaHei", EastAsia = "Microsoft YaHei" });

            return new Paragraph(properties, new Run(runProperties, new Text(text) { Space = SpaceProcessingModeValues.Preserve }));
        }

        private static Paragraph BodyText(string text)
        {
            return new Paragraph(
                new ParagraphProperties(
                    new SpacingBetweenLines { After = "100", Line = "320", LineRule = LineSpacingRuleValues.Auto },
                    new Indentation { FirstLine = "420" }),
                new Run(new RunProperties(
                        new FontSize { Val = "21" },
                        new W.Color { Val = "333333" },
                        new RunFonts { Ascii = "Microsoft YaHei", EastAsia = "Microsoft YaHei" }),
                    new Text(text) { Space = SpaceProcessingModeValues.Preserve }));
        }

        private static Paragraph Text(string text, int size, bool bold, string color = null,
            JustificationValues? align = null, int after = 0, bool spaced = false, bool keepNext = false)
        {
            var properties = new ParagraphProperties(
                new SpacingBetweenLines { After = after.ToString(), Line = "300", LineRule = LineSpacingRuleValues.Auto });

            if (align != null) properties.Append(new Justification { Val = align.Value });
            if (keepNext) properties.PrependChild(new KeepNext());

            var runProperties = new RunProperties(new FontSize { Val = (size * 2).ToString() });
            if (bold) runProperties.Append(new Bold());
            if (!string.IsNullOrEmpty(color)) runProperties.Append(new W.Color { Val = color });
            runProperties.Append(new RunFonts { Ascii = "Microsoft YaHei", HighAnsi = "Microsoft YaHei", EastAsia = "Microsoft YaHei" });
            if (spaced) runProperties.Append(new Spacing { Val = 40 });

            return new Paragraph(properties,
                new Run(runProperties, new Text(text) { Space = SpaceProcessingModeValues.Preserve }));
        }

        private static Paragraph Rule(Body body, string color, int size)
        {
            return new Paragraph(new ParagraphProperties(
                new ParagraphBorders(new BottomBorder { Val = BorderValues.Single, Size = (UInt32Value)(uint)size, Color = color }),
                new SpacingBetweenLines { Before = "0", After = "0" }));
        }

        private static void Spacer(Body body, int points)
        {
            body.Append(SpacerPara(points));
        }

        private static Paragraph SpacerPara(int points)
        {
            return new Paragraph(new ParagraphProperties(
                new SpacingBetweenLines { After = points.ToString(), Line = "300", LineRule = LineSpacingRuleValues.Auto }));
        }

        private static byte[] CreatePhoto(string label, DColor color)
        {
            using (var bitmap = new Bitmap(320, 240))
            using (var stream = new MemoryStream())
            {
                using (var graphics = Graphics.FromImage(bitmap))
                {
                    graphics.SmoothingMode = SmoothingMode.AntiAlias;
                    using (var brush = new LinearGradientBrush(new Rectangle(0, 0, 320, 240), color,
                        ControlPaint(color), 45f))
                    {
                        graphics.FillRectangle(brush, 0, 0, 320, 240);
                    }
                    using (var font = new DFont("Microsoft YaHei", 26, FontStyle.Bold))
                    using (var brush = new SolidBrush(DColor.White))
                    {
                        var size = graphics.MeasureString(label, font);
                        graphics.DrawString(label, font, brush, (320 - size.Width) / 2, (240 - size.Height) / 2);
                    }
                }
                bitmap.Save(stream, ImageFormat.Png);
                return stream.ToArray();
            }
        }

        private static DColor ControlPaint(DColor color)
        {
            return DColor.FromArgb(
                Math.Min(255, color.R + 40),
                Math.Min(255, color.G + 40),
                Math.Min(255, color.B + 40));
        }

        // ------------------------------------------------------------------ 自检
        private static void Report(string path)
        {
            var bytes = File.ReadAllBytes(path);
            using (var stream = new MemoryStream(bytes))
            using (var document = WordprocessingDocument.Open(stream, false))
            {
                var body = document.MainDocumentPart.Document.Body;
                var paragraphs = CountChildren<Paragraph>(body);
                var tables = CountChildren<Table>(body);
                var drawings = document.MainDocumentPart.Document.Descendants<Drawing>().Count();
                var images = System.Linq.Enumerable.Count(document.MainDocumentPart.ImageParts);
                var links = System.Linq.Enumerable.Count(document.MainDocumentPart.HyperlinkRelationships);

                Console.WriteLine("自检：");
                Console.WriteLine("  段落：" + paragraphs + "，表格：" + tables);
                Console.WriteLine("  图片：" + drawings + " 张，图片部件：" + images + " 个");
                Console.WriteLine("  外部超链接：" + links + " 个");
                Console.WriteLine("  文件大小：" + bytes.Length + " bytes");
            }
        }

        private static int CountChildren<T>(OpenXmlElement root) where T : OpenXmlElement
        {
            var count = 0;
            foreach (var child in root.ChildElements)
            {
                if (child is T) count++;
            }
            return count;
        }

        /// <summary>正文纯文本，用于比较两次渲染的结果。</summary>
        private static string BodyText(byte[] docx)
        {
            var builder = new StringBuilder();
            using (var stream = new MemoryStream(docx))
            using (var document = WordprocessingDocument.Open(stream, false))
            {
                foreach (var paragraph in document.MainDocumentPart.Document.Body.Descendants<Paragraph>())
                {
                    builder.Append(paragraph.InnerText).Append('\n');
                }
            }
            return builder.ToString();
        }
    }
}
