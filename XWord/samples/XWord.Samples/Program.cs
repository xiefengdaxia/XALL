using System;
using System.Collections.Generic;
using System.IO;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using XAll.XWord;

namespace XWord.Samples
{
    internal static class Program
    {
        private static int Main(string[] args)
        {
            var root = Path.GetFullPath(Path.Combine(AppDomain.CurrentDomain.BaseDirectory, @"..\..\..\..\..\"));
            var output = args.Length > 0 ? args[0] : Path.Combine(root, "samples", "output");
            Directory.CreateDirectory(output);

            var templatePath = Path.Combine(output, "template.docx");
            var outputPath = Path.Combine(output, "report.docx");

            File.WriteAllBytes(templatePath, BuildTemplate());

            var data = new Dictionary<string, object>
            {
                { "Title", "2026 年度服务报告" },
                { "Date", new DateTime(2026, 12, 2) },
                { "User", new Dictionary<string, object> { { "Name", "张三" } } },
                {
                    "Items", new List<object>
                    {
                        new Dictionary<string, object> { { "Name", "华东" }, { "Qty", 120 }, { "Amount", 1234567.89m } },
                        new Dictionary<string, object> { { "Name", "华南" }, { "Qty", 98 }, { "Amount", 987654.32m } },
                        new Dictionary<string, object> { { "Name", "华北" }, { "Qty", 143 }, { "Amount", 1567890.00m } }
                    }
                }
            };

            WordTemplate.SaveAsByTemplate(outputPath, templatePath, data);

            Console.WriteLine("模板：" + templatePath);
            Console.WriteLine("成品：" + outputPath);
            return 0;
        }

        private static byte[] BuildTemplate()
        {
            var stream = new MemoryStream();
            using (var document = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
            {
                var main = document.AddMainDocumentPart();
                var body = new Body();

                body.Append(Paragraph("{{Title}}", 36, true));
                body.Append(Paragraph("生成日期：{{Date:yyyy年MM月dd日}}", 11, false));
                body.Append(Paragraph("负责人：{{User.Name}}", 11, false));
                body.Append(new Paragraph(new Run(new Text(""))));

                var table = new Table();
                table.Append(Row(true, "区域", "数量", "金额"));
                table.Append(Row(false, "{{Items.Name}}", "{{Items.Qty}}", "{{Items.Amount:N2}}"));
                body.Append(table);

                main.Document = new Document(body);
            }
            return stream.ToArray();
        }

        private static Paragraph Paragraph(string text, int halfPoints, bool bold)
        {
            var runProperties = new RunProperties { FontSize = new FontSize { Val = halfPoints.ToString() } };
            if (bold) runProperties.Bold = new Bold();

            return new Paragraph(new Run(runProperties, new Text(text) { Space = SpaceProcessingModeValues.Preserve }));
        }

        private static TableRow Row(bool header, params string[] values)
        {
            var row = new TableRow();
            foreach (var value in values)
            {
                var runProperties = new RunProperties();
                if (header) runProperties.Bold = new Bold();

                row.Append(new TableCell(new Paragraph(new Run(runProperties, new Text(value)))));
            }
            return row;
        }
    }
}
