using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;

namespace XExcel.Tests
{
    /// <summary>读回输出，做断言用。</summary>
    internal static class XlsxReader
    {
        public static List<SheetInfo> Read(byte[] xlsx)
        {
            var result = new List<SheetInfo>();

            using (var stream = new MemoryStream(xlsx))
            using (var document = SpreadsheetDocument.Open(stream, false))
            {
                var workbookPart = document.WorkbookPart;
                var strings = SharedStrings(workbookPart);
                var styles = ReadStyles(workbookPart);

                foreach (var sheet in workbookPart.Workbook.Sheets.Elements<Sheet>())
                {
                    var worksheetPart = (WorksheetPart)workbookPart.GetPartById(sheet.Id.Value);
                    result.Add(ReadSheet(worksheetPart.Worksheet, sheet.Name == null ? null : sheet.Name.Value,
                        strings, styles));
                }
            }

            return result;
        }

        public static SheetInfo Sheet(byte[] xlsx, int index)
        {
            return Read(xlsx)[index];
        }

        public static List<string> MergedRanges(byte[] xlsx, int index)
        {
            return Sheet(xlsx, index).Merges;
        }

        public static List<string> SharedStrings(byte[] xlsx)
        {
            using (var stream = new MemoryStream(xlsx))
            using (var document = SpreadsheetDocument.Open(stream, false))
            {
                return SharedStrings(document.WorkbookPart);
            }
        }

        private static List<string> SharedStrings(WorkbookPart workbookPart)
        {
            var result = new List<string>();
            var part = workbookPart.SharedStringTablePart;
            if (part == null || part.SharedStringTable == null) return result;

            foreach (var item in part.SharedStringTable.Elements<SharedStringItem>())
            {
                result.Add(TextOf(item));
            }
            return result;
        }

        /// <summary>cellXfs 的 numFmtId 列表 + 自定义 numFmt 代码表。</summary>
        private static StyleInfo ReadStyles(WorkbookPart workbookPart)
        {
            var info = new StyleInfo();
            var part = workbookPart.WorkbookStylesPart;
            if (part == null || part.Stylesheet == null) return info;

            var numbering = part.Stylesheet.GetFirstChild<NumberingFormats>();
            if (numbering != null)
            {
                foreach (var format in numbering.Elements<NumberingFormat>())
                {
                    if (format.NumberFormatId != null && format.FormatCode != null)
                        info.Codes[format.NumberFormatId.Value] = format.FormatCode.Value;
                }
            }

            var xfs = part.Stylesheet.GetFirstChild<CellFormats>();
            if (xfs != null)
            {
                foreach (var xf in xfs.Elements<CellFormat>())
                {
                    info.Formats.Add(xf.NumberFormatId == null ? 0U : xf.NumberFormatId.Value);
                }
            }
            return info;
        }

        private static SheetInfo ReadSheet(Worksheet worksheet, string name, List<string> strings, StyleInfo styles)
        {
            var info = new SheetInfo { Name = name };

            var sheetData = worksheet.GetFirstChild<SheetData>();
            if (sheetData != null)
            {
                foreach (var row in sheetData.Elements<Row>())
                {
                    var rowInfo = new RowInfo
                    {
                        RowIndex = row.RowIndex == null ? 0U : row.RowIndex.Value,
                        Height = row.Height == null ? (double?)null : row.Height.Value
                    };

                    foreach (var cell in row.Elements<Cell>())
                    {
                        var styleIndex = cell.StyleIndex == null ? (uint?)null : cell.StyleIndex.Value;
                        var numberFormatId = styles.FormatId(styleIndex);

                        rowInfo.Cells.Add(new CellInfo
                        {
                            Reference = cell.CellReference == null ? null : cell.CellReference.Value,
                            Text = CellText(cell, strings),
                            StyleIndex = styleIndex,
                            NumberFormatId = numberFormatId,
                            NumberFormatCode = styles.Code(numberFormatId),
                            Inline = cell.DataType != null && cell.DataType.Value == CellValues.InlineString,
                            IsBoolean = cell.DataType != null && cell.DataType.Value == CellValues.Boolean,
                            IsNumber = cell.DataType == null && cell.CellValue != null,
                            Formula = cell.CellFormula == null ? null : cell.CellFormula.Text
                        });
                    }

                    info.Rows.Add(rowInfo);
                }
            }

            var merges = worksheet.GetFirstChild<MergeCells>();
            if (merges != null)
            {
                foreach (var merge in merges.Elements<MergeCell>())
                {
                    if (merge.Reference != null) info.Merges.Add(merge.Reference.Value);
                }
            }

            return info;
        }

        private static string CellText(Cell cell, List<string> strings)
        {
            var inline = cell.GetFirstChild<InlineString>();
            if (inline != null) return TextOf(inline);

            var value = cell.CellValue;
            if (value == null) return string.Empty;

            if (cell.DataType != null && cell.DataType.Value == CellValues.SharedString)
            {
                int index;
                if (int.TryParse(value.Text, NumberStyles.Integer, CultureInfo.InvariantCulture, out index) &&
                    index >= 0 && index < strings.Count)
                {
                    return strings[index];
                }
                return null;
            }

            return value.Text;
        }

        private static string TextOf(OpenXmlElement element)
        {
            var builder = new StringBuilder();
            foreach (var text in element.Descendants<Text>()) builder.Append(text.Text ?? string.Empty);
            return builder.ToString();
        }
    }

    internal sealed class StyleInfo
    {
        public readonly List<uint> Formats = new List<uint>();
        public readonly Dictionary<uint, string> Codes = new Dictionary<uint, string>();

        public uint FormatId(uint? styleIndex)
        {
            if (styleIndex == null || styleIndex.Value >= Formats.Count) return 0;
            return Formats[(int)styleIndex.Value];
        }

        public string Code(uint numberFormatId)
        {
            string code;
            if (Codes.TryGetValue(numberFormatId, out code)) return code;

            // 内置格式只列出测试会用到的几个。
            switch (numberFormatId)
            {
                case 0: return "General";
                case 14: return "m/d/yyyy";
                case 2: return "0.00";
                default: return "#" + numberFormatId.ToString(CultureInfo.InvariantCulture);
            }
        }
    }

    internal sealed class SheetInfo
    {
        public string Name;
        public readonly List<RowInfo> Rows = new List<RowInfo>();
        public readonly List<string> Merges = new List<string>();

        public RowInfo Row(uint rowIndex)
        {
            foreach (var row in Rows)
            {
                if (row.RowIndex == rowIndex) return row;
            }
            return null;
        }

        public CellInfo Cell(string reference)
        {
            foreach (var row in Rows)
            {
                foreach (var cell in row.Cells)
                {
                    if (string.Equals(cell.Reference, reference, StringComparison.OrdinalIgnoreCase)) return cell;
                }
            }
            return null;
        }

        public string Text(string reference)
        {
            var cell = Cell(reference);
            return cell == null ? null : cell.Text;
        }

        /// <summary>所有单元格文本，拼起来便于「没有残留标签」这类断言。</summary>
        public string AllText()
        {
            var builder = new StringBuilder();
            foreach (var row in Rows)
            {
                foreach (var cell in row.Cells) builder.Append(cell.Text).Append('|');
            }
            return builder.ToString();
        }
    }

    internal sealed class RowInfo
    {
        public uint RowIndex;
        public double? Height;
        public readonly List<CellInfo> Cells = new List<CellInfo>();
    }

    internal sealed class CellInfo
    {
        public string Reference;
        public string Text;
        public uint? StyleIndex;
        public uint NumberFormatId;
        public string NumberFormatCode;
        public bool Inline;
        public bool IsNumber;
        public bool IsBoolean;
        public string Formula;
    }
}


