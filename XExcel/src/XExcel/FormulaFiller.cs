using System;
using System.Collections.Generic;
using System.Globalization;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Spreadsheet;

namespace XAll.XExcel
{
    /// <summary>
    /// 公式区间：模板单元格写 $=SUM(C{{$enumrowstart}}:C{{$enumrowend}})，
    /// 渲染时去掉 $ 前缀，把占位符换成最近一次行展开后的实际行号。
    /// </summary>
    internal static class FormulaFiller
    {
        private const string RowStartTag = "{{$enumrowstart}}";
        private const string RowEndTag = "{{$enumrowend}}";

        public static void Fill(Worksheet worksheet, List<RowExpansion> expansions,
            SharedStringLookup sharedStrings)
        {
            if (worksheet == null || expansions == null || expansions.Count == 0) return;

            var sheetData = worksheet.GetFirstChild<SheetData>();
            if (sheetData == null) return;

            foreach (var row in sheetData.Elements<Row>())
            {
                foreach (var cell in row.Elements<Cell>())
                {
                    var text = CellText.Read(cell, sharedStrings);
                    if (text == null) continue;

                    var trimmed = text.Trim();
                    if (!trimmed.StartsWith("$=", StringComparison.Ordinal)) continue;

                    int rowIndex, column;
                    if (cell.CellReference == null ||
                        !CellText.TryParseReference(cell.CellReference.Value, out rowIndex, out column)) continue;

                    var range = NearestExpansion(expansions, rowIndex);
                    if (range == null) continue;

                    var formula = trimmed.Substring(2)
                        .Replace(RowStartTag, range[0].ToString(CultureInfo.InvariantCulture))
                        .Replace(RowEndTag, range[1].ToString(CultureInfo.InvariantCulture));

                    foreach (var child in new List<OpenXmlElement>(cell.ChildElements))
                    {
                        if (child is CellValue || child is InlineString) child.Remove();
                    }

                    cell.DataType = null;
                    cell.CellFormula = new CellFormula(formula);
                }
            }
        }

        /// <summary>找到公式上方最近的一次行展开，返回 [起始行, 结束行]（1 基）。</summary>
        private static int[] NearestExpansion(List<RowExpansion> expansions, int rowIndex)
        {
            int[] best = null;
            var bestEnd = -1;

            var offset = 0;
            foreach (var expansion in expansions)
            {
                var start = expansion.Index + offset;
                var end = start + expansion.Count - 1;
                offset += expansion.Count - 1;

                if (end < rowIndex && end > bestEnd)
                {
                    best = new[] { start, end };
                    bestEnd = end;
                }
            }
            return best;
        }
    }
}
