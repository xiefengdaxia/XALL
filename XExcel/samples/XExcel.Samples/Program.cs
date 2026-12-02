using System;
using System.Collections.Generic;
using System.IO;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using XAll.XExcel;

namespace XExcel.Samples
{
    internal static class Program
    {
        private static int Main(string[] args)
        {
            var root = Path.GetFullPath(Path.Combine(AppDomain.CurrentDomain.BaseDirectory, @"..\..\..\..\..\"));
            var output = args.Length > 0 ? args[0] : Path.Combine(root, "samples", "output");
            Directory.CreateDirectory(output);

            var templatePath = Path.Combine(output, "template.xlsx");
            var outputPath = Path.Combine(output, "report.xlsx");

            File.WriteAllBytes(templatePath, BuildTemplate());

            var data = new Dictionary<string, object>
            {
                { "Title", "2026 年度服务明细" },
                {
                    "Items", new List<object>
                    {
                        new Dictionary<string, object> { { "Name", "华东" }, { "Qty", 120 } },
                        new Dictionary<string, object> { { "Name", "华南" }, { "Qty", 98 } },
                        new Dictionary<string, object> { { "Name", "华北" }, { "Qty", 143 } }
                    }
                }
            };

            ExcelTemplate.SaveAsByTemplate(outputPath, templatePath, data);

            Console.WriteLine("模板：" + templatePath);
            Console.WriteLine("成品：" + outputPath);
            return 0;
        }

        private static byte[] BuildTemplate()
        {
            var stream = new MemoryStream();
            using (var document = SpreadsheetDocument.Create(stream, SpreadsheetDocumentType.Workbook))
            {
                var workbookPart = document.AddWorkbookPart();
                workbookPart.Workbook = new Workbook();

                var worksheetPart = workbookPart.AddNewPart<WorksheetPart>();
                var sheetData = new SheetData();

                sheetData.Append(Row(1, Cell("A1", "{{Title}}")));
                sheetData.Append(Row(3, Cell("A3", "区域"), Cell("B3", "数量")));
                sheetData.Append(Row(4, Cell("A4", "{{Items.Name}}"), Cell("B4", "{{Items.Qty}}")));

                worksheetPart.Worksheet = new Worksheet(sheetData);
                workbookPart.Workbook.AppendChild(new Sheets(new Sheet
                {
                    Id = workbookPart.GetIdOfPart(worksheetPart),
                    SheetId = 1U,
                    Name = "明细"
                }));
            }
            return stream.ToArray();
        }

        private static Row Row(uint index, params Cell[] cells)
        {
            var row = new Row { RowIndex = index };
            foreach (var cell in cells) row.Append(cell);
            return row;
        }

        private static Cell Cell(string reference, string text)
        {
            return new Cell
            {
                CellReference = reference,
                DataType = CellValues.InlineString,
                InlineString = new InlineString(new Text(text))
            };
        }
    }
}
