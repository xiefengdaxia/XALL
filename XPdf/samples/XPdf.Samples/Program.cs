using System;
using System.Collections.Generic;
using System.IO;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using XAll.XPdf;
using XAll.XWord;

namespace XPdf.Samples
{
    internal static class Program
    {
        private static int Main(string[] args)
        {
            var root = Path.GetFullPath(Path.Combine(AppDomain.CurrentDomain.BaseDirectory, @"..\..\..\..\..\"));
            var output = args.Length > 0 ? args[0] : Path.Combine(root, "samples", "output");
            Directory.CreateDirectory(output);

            var templatePath = Path.Combine(output, "template.docx");
            var docxPath = Path.Combine(output, "report.docx");
            var pdfPath = Path.Combine(output, "report.pdf");

            var template = BuildTemplate();
            File.WriteAllBytes(templatePath, template);

            var data = new Dictionary<string, object>
            {
                { "Title", "2026 年度服务报告" },
                { "Date", new DateTime(2026, 12, 2) },
                {
                    "Items", new List<object>
                    {
                        new Dictionary<string, object> { { "Name", "华东" }, { "Qty", 120 } },
                        new Dictionary<string, object> { { "Name", "华南" }, { "Qty", 98 } },
                        new Dictionary<string, object> { { "Name", "华北" }, { "Qty", 143 } }
                    }
                }
            };

            var docx = WordTemplate.Render(template, data);
            File.WriteAllBytes(docxPath, docx);

            PdfFont font = new StandardPdfFont();
            var simhei = @"C:\Windows\Fonts\simhei.ttf";
            if (File.Exists(simhei)) font = TrueTypePdfFont.FromFile(simhei);

            using (var stream = new MemoryStream(docx))
            {
                var pdf = DocxToPdf.Convert(docx, font);
                File.WriteAllBytes(pdfPath, pdf);
                Console.WriteLine("PDF：" + pdfPath + " (" + pdf.Length + " bytes)");
            }

            Console.WriteLine("DOCX：" + docxPath);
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
                body.Append(Paragraph("本报告由 Word 模板生成，再转换为 PDF。", 11, false));
                body.Append(new Paragraph(new Run(new Text(""))));

                var table = new Table();
                table.Append(Row(true, "区域", "数量"));
                table.Append(Row(false, "{{Items.Name}}", "{{Items.Qty}}"));
                body.Append(table);

                body.Append(Paragraph("以上数据由 XWord + XPdf 自动生成。", 11, false));

                main.Document = new Document(body);
            }
            return stream.ToArray();
        }

        private static Paragraph Paragraph(string text, int halfPoints, bool bold)
        {
            var properties = new RunProperties { FontSize = new FontSize { Val = halfPoints.ToString() } };
            if (bold) properties.Bold = new Bold();
            return new Paragraph(new Run(properties, new Text(text) { Space = SpaceProcessingModeValues.Preserve }));
        }

        private static TableRow Row(bool header, params string[] values)
        {
            var row = new TableRow();
            foreach (var value in values)
            {
                var properties = new RunProperties();
                if (header) properties.Bold = new Bold();
                row.Append(new TableCell(new Paragraph(new Run(properties, new Text(value)))));
            }
            return row;
        }
    }
}
