using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using DocumentFormat.OpenXml.Spreadsheet;

namespace XAll.XExcel
{
    /// <summary>
    /// 合并单元格维护：行复制后把 MergeCells 的引用一起平移，
    /// 模板行上的「行内合并」按数据条数复制，跨模板行的纵向合并则随之拉长。
    /// </summary>
    internal static class MergeHelper
    {
        public static List<MergeRange> Snapshot(Worksheet worksheet)
        {
            var result = new List<MergeRange>();
            if (worksheet == null) return result;

            var merges = worksheet.GetFirstChild<MergeCells>();
            if (merges == null) return result;

            foreach (var merge in merges.Elements<MergeCell>())
            {
                if (merge.Reference == null || string.IsNullOrEmpty(merge.Reference.Value)) continue;

                MergeRange range;
                if (MergeRange.TryParse(merge.Reference.Value, out range)) result.Add(range);
            }
            return result;
        }

        public static void Rewrite(Worksheet worksheet, List<MergeRange> original, List<RowExpansion> expansions)
        {
            if (worksheet == null || original == null || original.Count == 0) return;

            var merges = worksheet.GetFirstChild<MergeCells>();
            if (merges == null) return;

            var ranges = new List<MergeRange>();
            foreach (var range in original)
            {
                var expansion = Find(expansions, range.StartRow);

                // 模板行自己就是一行合并：每个数据行复制一份。
                if (range.StartRow == range.EndRow && expansion != null)
                {
                    var row = MapRow(range.StartRow, expansions, false);
                    for (var i = 0; i < expansion.Count; i++)
                    {
                        ranges.Add(new MergeRange(row + i, row + i, range.StartColumn, range.EndColumn));
                    }
                    continue;
                }

                var startRow = MapRow(range.StartRow, expansions, false);
                var endRow = MapRow(range.EndRow, expansions, true);
                if (endRow < startRow) endRow = startRow;

                ranges.Add(new MergeRange(startRow, endRow, range.StartColumn, range.EndColumn));
            }

            foreach (var child in merges.Elements<MergeCell>().ToList()) child.Remove();
            foreach (var range in ranges)
            {
                merges.Append(new MergeCell { Reference = range.ToString() });
            }

            // 模板行被删光时可能一个合并都不剩，空的 MergeCells 不符合 schema。
            if (ranges.Count == 0)
            {
                merges.Remove();
                return;
            }

            merges.Count = (uint)ranges.Count;
        }

        private static RowExpansion Find(List<RowExpansion> expansions, int row)
        {
            foreach (var expansion in expansions)
            {
                if (expansion.Index == row) return expansion;
            }
            return null;
        }

        /// <summary>原始行号 → 复制后的行号；isEnd 时落在最后一个复制行上。</summary>
        private static int MapRow(int row, List<RowExpansion> expansions, bool isEnd)
        {
            var offset = 0;
            foreach (var expansion in expansions)
            {
                if (expansion.Index < row)
                {
                    offset += expansion.Count - 1;
                }
                else if (expansion.Index == row)
                {
                    return row + offset + (isEnd ? expansion.Count - 1 : 0);
                }
                else
                {
                    break;
                }
            }
            return row + offset;
        }
    }

    /// <summary>合并区域，行列都从 1 开始。</summary>
    internal sealed class MergeRange
    {
        public MergeRange(int startRow, int endRow, int startColumn, int endColumn)
        {
            StartRow = startRow;
            EndRow = endRow;
            StartColumn = startColumn;
            EndColumn = endColumn;
        }

        public int StartRow { get; private set; }

        public int EndRow { get; private set; }

        public int StartColumn { get; private set; }

        public int EndColumn { get; private set; }

        public static bool TryParse(string reference, out MergeRange range)
        {
            range = null;
            if (string.IsNullOrEmpty(reference)) return false;

            var parts = reference.Split(':');
            if (parts.Length == 0 || parts.Length > 2) return false;

            int startRow, startColumn, endRow, endColumn;
            if (!CellText.TryParseReference(parts[0].Trim(), out startRow, out startColumn)) return false;

            if (parts.Length == 1)
            {
                endRow = startRow;
                endColumn = startColumn;
            }
            else if (!CellText.TryParseReference(parts[1].Trim(), out endRow, out endColumn))
            {
                return false;
            }

            range = new MergeRange(Math.Min(startRow, endRow), Math.Max(startRow, endRow),
                Math.Min(startColumn, endColumn), Math.Max(startColumn, endColumn));
            return true;
        }

        public override string ToString()
        {
            return CellText.ColumnName(StartColumn) + StartRow.ToString(CultureInfo.InvariantCulture) + ":" +
                   CellText.ColumnName(EndColumn) + EndRow.ToString(CultureInfo.InvariantCulture);
        }
    }
}
