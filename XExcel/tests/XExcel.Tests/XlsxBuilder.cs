using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;

namespace XExcel.Tests
{
    /// <summary>测试用最小 xlsx 生成器（不依赖 Excel）。</summary>
    internal static class XlsxBuilder
    {
        public static byte[] Build(params Action<SheetBuilder>[] sheets)
        {
            var stream = new MemoryStream();
            using (var document = SpreadsheetDocument.Create(stream, SpreadsheetDocumentType.Workbook))
            {
                var workbookPart = document.AddWorkbookPart();
                workbookPart.Workbook = new Workbook(new Sheets());

                var stylesPart = workbookPart.AddNewPart<WorkbookStylesPart>();
                stylesPart.Stylesheet = BuildStylesheet();

                var sharedPart = workbookPart.AddNewPart<SharedStringTablePart>();
                var sharedTable = new SharedStringTable();
                sharedPart.SharedStringTable = sharedTable;

                var strings = new Dictionary<string, int>(StringComparer.Ordinal);

                uint sheetId = 1;
                foreach (var build in sheets)
                {
                    var builder = new SheetBuilder();
                    build(builder);

                    var worksheetPart = workbookPart.AddNewPart<WorksheetPart>();
                    var sheetData = new SheetData();
                    var worksheet = new Worksheet(sheetData);
                    worksheetPart.Worksheet = worksheet;

                    foreach (var row in builder.Rows)
                    {
                        var sheetRow = new Row { RowIndex = (uint)row.Index };
                        if (row.Height != null) sheetRow.Height = row.Height.Value;

                        foreach (var spec in row.Cells)
                        {
                            sheetRow.Append(BuildCell(spec, strings, sharedTable));
                        }
                        sheetData.Append(sheetRow);
                    }

                    if (builder.Merges.Count > 0)
                    {
                        var merges = new MergeCells { Count = (uint)builder.Merges.Count };
                        foreach (var reference in builder.Merges)
                        {
                            merges.Append(new MergeCell { Reference = reference });
                        }
                        worksheet.Append(merges);
                    }

                    workbookPart.Workbook.Sheets.Append(new Sheet
                    {
                        Id = workbookPart.GetIdOfPart(worksheetPart),
                        SheetId = sheetId,
                        Name = "Sheet" + sheetId.ToString(CultureInfo.InvariantCulture)
                    });
                    sheetId++;
                }

                sharedTable.Count = (uint)sharedTable.Elements<SharedStringItem>().Count();
                sharedTable.UniqueCount = sharedTable.Count;
            }
            return stream.ToArray();
        }

        private static Cell BuildCell(CellSpec spec, Dictionary<string, int> strings, SharedStringTable table)
        {
            var cell = new Cell { CellReference = spec.Reference };
            if (spec.StyleIndex != null) cell.StyleIndex = spec.StyleIndex.Value;

            if (spec.Inline)
            {
                cell.DataType = CellValues.InlineString;
                cell.InlineString = new InlineString(new Text(spec.Text));
                return cell;
            }

            int index;
            if (!strings.TryGetValue(spec.Text, out index))
            {
                index = strings.Count;
                strings[spec.Text] = index;
                table.Append(new SharedStringItem(new Text(spec.Text)));
            }

            cell.DataType = CellValues.SharedString;
            cell.CellValue = new CellValue(index.ToString(CultureInfo.InvariantCulture));
            return cell;
        }

        /// <summary>两份 cellXfs：0 是默认，1 带居中，用来验证 StyleIndex 是否保留。</summary>
        private static Stylesheet BuildStylesheet()
        {
            return new Stylesheet(
                new Fonts(new Font(new FontSize { Val = 11D }, new FontName { Val = "Calibri" })) { Count = 1U },
                new Fills(
                    new Fill(new PatternFill { PatternType = PatternValues.None }),
                    new Fill(new PatternFill { PatternType = PatternValues.Gray125 })) { Count = 2U },
                new Borders(new Border(
                    new LeftBorder(), new RightBorder(), new TopBorder(), new BottomBorder(),
                    new DiagonalBorder())) { Count = 1U },
                new CellStyleFormats(new CellFormat { NumberFormatId = 0U, FontId = 0U, FillId = 0U, BorderId = 0U })
                {
                    Count = 1U
                },
                new CellFormats(
                    new CellFormat { NumberFormatId = 0U, FontId = 0U, FillId = 0U, BorderId = 0U },
                    new CellFormat
                    {
                        NumberFormatId = 0U,
                        FontId = 0U,
                        FillId = 0U,
                        BorderId = 0U,
                        ApplyAlignment = true,
                        Alignment = new Alignment { Horizontal = HorizontalAlignmentValues.Center }
                    }) { Count = 2U });
        }
    }

    internal sealed class RowSpec
    {
        public int Index;
        public double? Height;
        public readonly List<CellSpec> Cells = new List<CellSpec>();
    }

    internal sealed class CellSpec
    {
        public string Reference;
        public string Text;
        public uint? StyleIndex;
        public bool Inline;
    }

    /// <summary>链式地描述一个工作表：行、单元格、合并区域。</summary>
    internal sealed class SheetBuilder
    {
        public readonly List<RowSpec> Rows = new List<RowSpec>();
        public readonly List<string> Merges = new List<string>();

        private RowSpec _current;

        public SheetBuilder Row(int index, double? height = null)
        {
            _current = new RowSpec { Index = index, Height = height };
            Rows.Add(_current);
            return this;
        }

        public SheetBuilder Text(string reference, string text)
        {
            return Add(reference, text, null, false);
        }

        public SheetBuilder Styled(string reference, string text, uint styleIndex)
        {
            return Add(reference, text, styleIndex, false);
        }

        public SheetBuilder Inline(string reference, string text)
        {
            return Add(reference, text, null, true);
        }

        public SheetBuilder Merge(string reference)
        {
            Merges.Add(reference);
            return this;
        }

        private SheetBuilder Add(string reference, string text, uint? styleIndex, bool inline)
        {
            if (_current == null) throw new InvalidOperationException("先调用 Row(...) 再写单元格。");

            _current.Cells.Add(new CellSpec
            {
                Reference = reference,
                Text = text,
                StyleIndex = styleIndex,
                Inline = inline
            });
            return this;
        }
    }
}
