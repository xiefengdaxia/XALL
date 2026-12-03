using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;

namespace XAll.XExcel
{
    /// <summary>
    /// 单个工作表处理：先行级条件筛选，再展开行循环，逐行填充单元格，
    /// 修复合并单元格，最后把 $= 公式区间落成实际行号。
    /// </summary>
    internal static class SheetRenderer
    {
        public static void RenderAll(WorkbookPart workbookPart, ValueResolver resolver,
            SharedStringLookup sharedStrings, NumberFormatRegistry formats)
        {
            foreach (var worksheetPart in workbookPart.WorksheetParts)
            {
                RenderSheet(worksheetPart, resolver, sharedStrings, formats);
            }
        }

        private static void RenderSheet(WorksheetPart worksheetPart, ValueResolver resolver,
            SharedStringLookup sharedStrings, NumberFormatRegistry formats)
        {
            var worksheet = worksheetPart.Worksheet;
            if (worksheet == null) return;

            var sheetData = worksheet.GetFirstChild<SheetData>();
            if (sheetData == null) return;

            // 1) 行级 @if 先筛掉不需要的行（也会把行号压紧）。
            RowConditionFiller.Fill(worksheet, resolver, sharedStrings);

            var merges = MergeHelper.Snapshot(worksheet);
            var expansions = new List<RowExpansion>();

            // 行 → 该行使用的数据作用域（普通行用根作用域，复制行用列表项作用域）。
            var targets = new List<KeyValuePair<Row, ValueResolver>>();

            var rows = sheetData.Elements<Row>().ToList();
            var delta = 0;
            var lastIndex = 0;

            foreach (var row in rows)
            {
                var sourceIndex = NextRowIndex(row, ref lastIndex);

                string listKey;
                List<object> items;
                if (RowExpander.TryFindList(row, resolver, sharedStrings, out listKey, out items))
                {
                    if (items != null)
                    {
                        for (var i = 0; i < items.Count; i++)
                        {
                            var clone = (Row)row.CloneNode(true);
                            clone.RowIndex = (uint)(sourceIndex + delta + i);
                            Renumber(clone);
                            sheetData.InsertBefore(clone, row);
                            targets.Add(new KeyValuePair<Row, ValueResolver>(clone, resolver.With(listKey, items[i])));
                        }
                    }

                    // 模板行用完即删；空列表 / null 集合就什么都不留。
                    row.Remove();
                    expansions.Add(new RowExpansion(sourceIndex, items == null ? 0 : items.Count));
                    delta += (items == null ? 0 : items.Count) - 1;
                }
                else
                {
                    if (row.RowIndex == null || delta != 0)
                    {
                        row.RowIndex = (uint)(sourceIndex + delta);
                        Renumber(row);
                    }

                    targets.Add(new KeyValuePair<Row, ValueResolver>(row, resolver));
                }
            }

            foreach (var target in targets)
            {
                CellFiller.FillRow(target.Key, target.Value, sharedStrings, formats);
            }

            MergeHelper.Rewrite(worksheet, merges, expansions);
            FormulaFiller.Fill(worksheet, expansions, sharedStrings);
        }

        /// <summary>行号变了，单元格引用（A1）也要跟着改，否则 Excel 会修复文件。</summary>
        private static void Renumber(Row row)
        {
            if (row.RowIndex == null) return;

            var rowIndex = row.RowIndex.Value.ToString(CultureInfo.InvariantCulture);
            foreach (var cell in row.Elements<Cell>())
            {
                if (cell.CellReference == null || string.IsNullOrEmpty(cell.CellReference.Value)) continue;

                int oldRow, column;
                if (!CellText.TryParseReference(cell.CellReference.Value, out oldRow, out column)) continue;

                cell.CellReference = CellText.ColumnName(column) + rowIndex;
            }
        }

        /// <summary>取行的原始行号；没有显式行号时按上一行 +1 推算（并补写回去）。</summary>
        private static int NextRowIndex(Row row, ref int lastIndex)
        {
            var index = row.RowIndex;
            if (index != null && index.Value > 0)
            {
                lastIndex = (int)index.Value;
            }
            else
            {
                lastIndex = lastIndex + 1;
            }
            return lastIndex;
        }
    }
}
