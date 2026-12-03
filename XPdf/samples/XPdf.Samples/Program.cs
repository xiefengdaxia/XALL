using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.IO;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using XAll.XPdf;
using XAll.XWord;
using DColor = System.Drawing.Color;
using DFont = System.Drawing.Font;
using W = DocumentFormat.OpenXml.Wordprocessing;

namespace XPdf.Samples
{
    /// <summary>
    /// 示例：两条链路都演示一遍。
    /// 1) Word 模板 →（XWord 填充）→ docx →（XPdf）→ pdf；
    /// 2) 直接用 PdfDocument 编程式排版：彩色粗体标题、表格、PNG 图表、
    ///    页眉页脚、页码、内容流压缩、TrueType 子集化。
    /// </summary>
    internal static class Program
    {
        private static readonly string Navy = "1F3864";
        private static readonly string Grey = "595959";

        private static int Main(string[] args)
        {
            var root = Path.GetFullPath(Path.Combine(AppDomain.CurrentDomain.BaseDirectory, @"..\..\..\..\..\"));
            var output = args.Length > 0 ? args[0] : Path.Combine(root, "samples", "output");
            Directory.CreateDirectory(output);

            var simhei = @"C:\Windows\Fonts\simhei.ttf";
            var chinese = File.Exists(simhei) ? TrueTypePdfFont.FromFile(simhei) : null;

            var templatePath = Path.Combine(output, "template.docx");
            var docxPath = Path.Combine(output, "report.docx");
            var pdfPath = Path.Combine(output, "report.pdf");
            var directPath = Path.Combine(output, "direct.pdf");

            // ---------- 1) Word 模板 → docx → pdf
            var photo = CreatePhoto("现场验收", DColor.FromArgb(47, 85, 151));
            File.WriteAllBytes(Path.Combine(output, "photo.png"), photo);
            File.WriteAllBytes(templatePath, BuildTemplate());

            var data = BuildData(photo);
            WordTemplate.SaveAsByTemplate(docxPath, templatePath, data);

            var docx = File.ReadAllBytes(docxPath);
            PdfFont pdfFont = chinese != null ? (PdfFont)chinese : new StandardPdfFont();
            var pdf = DocxToPdf.Convert(docx, pdfFont,
                PdfDocument.A4Width, PdfDocument.A4Height, true);
            File.WriteAllBytes(pdfPath, pdf);

            // ---------- 2) 直接排版的 PDF
            var chart = CreateChart();
            File.WriteAllBytes(Path.Combine(output, "chart.png"), chart);
            File.WriteAllBytes(directPath, BuildDirectPdf(chart, chinese));

            Console.WriteLine("Word 模板：" + templatePath);
            Console.WriteLine("填充后的 docx：" + docxPath + "  (" + docx.Length + " bytes)");
            Console.WriteLine("docx → pdf：" + pdfPath + "  (" + pdf.Length + " bytes)");
            Console.WriteLine("直接排版：" + directPath + "  (" + new FileInfo(directPath).Length + " bytes)");
            Console.WriteLine();
            Console.WriteLine("演示的能力：");
            Console.WriteLine("  · docx → pdf：段落/标题/表格/图片/页眉页脚/页码");
            Console.WriteLine("  · 中文 TrueType 嵌入 + 字形子集化（体积从 9MB 降到几百 KB）");
            Console.WriteLine("  · 粗体 / 斜体 / 颜色 / 下划线");
            Console.WriteLine("  · PNG 与 JPEG 图片，Contain / Cover 等比缩放");
            Console.WriteLine("  · 页眉页脚三段式（左/中/右）+ {page}/{pages}");
            Console.WriteLine("  · 内容流与字体流 FlateDecode 压缩");
            return 0;
        }

        private static Dictionary<string, object> BuildData(byte[] photo)
        {
            var items = new List<object>
            {
                new { Region = "华东", Revenue = 5123.4m, Growth = 0.186 },
                new { Region = "华南", Revenue = 3287.6m, Growth = 0.091 },
                new { Region = "华北", Revenue = 2654.2m, Growth = -0.032 },
                new { Region = "西南", Revenue = 1876.5m, Growth = 0.215 },
                new { Region = "华中", Revenue = 1543.8m, Growth = 0.064 }
            };

            return new Dictionary<string, object>
            {
                { "Title", "2026 年度经营分析报告" },
                { "Period", "2026-01-01 至 2026-12-31" },
                { "Date", new DateTime(2026, 12, 3) },
                { "Author", new Dictionary<string, object> { { "Name", "张三" } } },
                { "IsVIP", true },
                { "Items", items },
                { "Total", 16114.9m },
                { "Photo", new XWordPicture(photo) { WidthEmu = 1828800, HeightEmu = 1219200 } }
            };
        }

        private static byte[] BuildTemplate()
        {
            var stream = new MemoryStream();
            using (var document = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
            {
                var main = document.AddMainDocumentPart();
                var body = new Body();

                body.Append(Paragraph("{{Title}}", 36, true, Navy, JustificationValues.Left));
                body.Append(Paragraph("报告期间：{{Period}}", 11, false, Grey, JustificationValues.Left));
                body.Append(Paragraph("编制：{{Author.Name}}", 11, false, Grey, JustificationValues.Left));
                body.Append(Paragraph("服务等级：{{if IsVIP}}金牌（SLA 4 小时）{{else}}标准（SLA 24 小时）{{endif}}",
                    11, false, Grey, JustificationValues.Left));
                body.Append(new Paragraph(new Run(new Text(string.Empty))));

                var table = new Table();
                table.Append(Row(true, "区域", "收入（万元）", "同比"));
                table.Append(Row(false, "{{Items.Region}}", "{{Items.Revenue:N1}}", "{{Items.Growth:P1}}"));
                table.Append(Row(false, "合计", "{{Total:N1}}", "—"));
                body.Append(table);

                body.Append(new Paragraph(new Run(new Text(string.Empty))));
                body.Append(Paragraph("现场照片", 13, true, Navy, JustificationValues.Left));
                body.Append(Paragraph("{{Photo}}", 11, false, Grey, JustificationValues.Left));

                main.Document = new Document(body);

                var footerPart = main.AddNewPart<FooterPart>();
                var footer = new Footer(new Paragraph(new Run(
                    new RunProperties { FontSize = new FontSize { Val = "16" } },
                    new Text("XALL Software Co., Ltd.  ·  内部资料") { Space = SpaceProcessingModeValues.Preserve })));
                footerPart.Footer = footer;

                var section = new SectionProperties();
                section.Append(new FooterReference { Type = HeaderFooterValues.Default, Id = main.GetIdOfPart(footerPart) });
                section.Append(new PageSize { Width = 11906U, Height = 16838U });
                section.Append(new PageMargin { Top = 1134, Bottom = 1134, Left = 1134, Right = 1134, Header = 567, Footer = 567 });
                body.Append(section);
            }
            return stream.ToArray();
        }

        private static byte[] BuildDirectPdf(byte[] chart, TrueTypePdfFont chinese)
        {
            var doc = new PdfDocument();
            if (chinese != null) doc.Font = chinese;
            doc.Compress = true;

            doc.HeaderLeft = "XALL · 2026 年度经营分析";
            doc.HeaderRight = "机密";
            doc.FooterLeft = "XALL Software Co., Ltd.";
            doc.FooterRight = "第 {page} 页 / 共 {pages} 页";

            doc.Heading("一、核心指标", 1);
            doc.Paragraph("营业收入：16,114.9 万元    同比增长：18.6%    订单数量：1,287",
                12, 1.5, PdfTextAlignment.Left, new PdfTextStyle(true, false, 0x1F3864));
            doc.Paragraph("全年目标完成 92%，华东与西南是主要增长来源。", 10.5, new PdfTextStyle(false, true, 0x595959));

            doc.Space(4);
            doc.Heading("二、区域收入", 2);
            doc.Table(
                new[] { "区域", "收入（万元）", "同比", "达成率" },
                new List<string[]>
                {
                    new[] { "华东", "5,123.4", "18.6%", "92%" },
                    new[] { "华南", "3,287.6", "9.1%", "81%" },
                    new[] { "华北", "2,654.2", "-3.2%", "74%" },
                    new[] { "西南", "1,876.5", "21.5%", "88%" },
                    new[] { "华中", "1,543.8", "6.4%", "79%" },
                    new[] { "东北", "987.3", "-11.8%", "62%" },
                    new[] { "西北", "642.1", "4.2%", "71%" }
                },
                new[] { 90.0, 130.0, 90.0, 90.0 });

            doc.Heading("三、趋势图", 2);
            doc.Paragraph("下图由 PNG 直接嵌入（FlateDecode），等比缩放到 300 × 180 的框内。", 10.5);
            doc.Image(chart, 300, 180, PdfImageFit.Contain);

            doc.Space(10);
            doc.Heading("四、结论", 1);
            doc.Paragraph("1. 华东与西南保持双位数增长，建议继续加大渠道投入。", 11);
            doc.Paragraph("2. 东北同比下滑 11.8%，需要在下半年调整渠道政策。", 11);
            doc.Paragraph("3. 新品上市三个月贡献收入 1,120 万元，占全年增量 37%。", 11);

            doc.Space(8);
            doc.Paragraph("在线看板（示例）：https://github.com/xiefengdaxia/XALL",
                10.5, new PdfTextStyle { Underline = true, Color = 0x2F5597 });

            return doc.ToArray();
        }

        private static Paragraph Paragraph(string text, int halfPoints, bool bold, string color,
            JustificationValues alignment)
        {
            var properties = new ParagraphProperties(new Justification { Val = alignment },
                new SpacingBetweenLines { After = "80" });

            var runProperties = new RunProperties(
                new FontSize { Val = halfPoints.ToString() },
                new RunFonts { Ascii = "Microsoft YaHei", EastAsia = "Microsoft YaHei" });
            if (bold) runProperties.Append(new Bold());
            if (!string.IsNullOrEmpty(color)) runProperties.Append(new W.Color { Val = color });

            return new Paragraph(properties,
                new Run(runProperties, new Text(text) { Space = SpaceProcessingModeValues.Preserve }));
        }

        private static TableRow Row(bool header, params string[] values)
        {
            var row = new TableRow();
            foreach (var value in values)
            {
                var runProperties = new RunProperties(new FontSize { Val = header ? "20" : "20" });
                if (header) runProperties.Bold = new Bold();

                row.Append(new TableCell(
                    new TableCellProperties(new Shading
                    {
                        Val = ShadingPatternValues.Clear,
                        Fill = header ? "D9E2F3" : "FFFFFF"
                    }),
                    new Paragraph(new Run(runProperties, new Text(value)))));
            }
            return row;
        }

        private static byte[] CreatePhoto(string label, DColor color)
        {
            using (var bitmap = new Bitmap(480, 320))
            using (var stream = new MemoryStream())
            {
                using (var graphics = Graphics.FromImage(bitmap))
                {
                    graphics.SmoothingMode = SmoothingMode.AntiAlias;
                    using (var brush = new LinearGradientBrush(new Rectangle(0, 0, 480, 320), color,
                        DColor.FromArgb(Math.Min(255, color.R + 40), Math.Min(255, color.G + 40), Math.Min(255, color.B + 40)),
                        45f))
                    {
                        graphics.FillRectangle(brush, 0, 0, 480, 320);
                    }
                    using (var font = new DFont("Microsoft YaHei", 34, FontStyle.Bold))
                    using (var brush = new SolidBrush(DColor.White))
                    {
                        var size = graphics.MeasureString(label, font);
                        graphics.DrawString(label, font, brush, (480 - size.Width) / 2, (320 - size.Height) / 2);
                    }
                }
                bitmap.Save(stream, ImageFormat.Png);
                return stream.ToArray();
            }
        }

        private static byte[] CreateChart()
        {
            using (var bitmap = new Bitmap(600, 360))
            using (var stream = new MemoryStream())
            {
                using (var graphics = Graphics.FromImage(bitmap))
                {
                    graphics.SmoothingMode = SmoothingMode.AntiAlias;
                    graphics.Clear(DColor.White);

                    var values = new[] { 0.42f, 0.61f, 0.53f, 0.78f, 0.66f, 0.89f, 0.74f, 0.95f };
                    var width = 52;
                    for (var i = 0; i < values.Length; i++)
                    {
                        var height = (int)(values[i] * 260);
                        using (var brush = new SolidBrush(i < 4
                            ? DColor.FromArgb(47, 85, 151)
                            : DColor.FromArgb(198, 155, 79)))
                        {
                            graphics.FillRectangle(brush, 40 + i * (width + 22), 300 - height, width, height);
                        }
                    }

                    using (var pen = new Pen(DColor.FromArgb(220, 220, 220), 2))
                    {
                        graphics.DrawLine(pen, 24, 300, 576, 300);
                    }
                }
                bitmap.Save(stream, ImageFormat.Png);
                return stream.ToArray();
            }
        }
    }
}
