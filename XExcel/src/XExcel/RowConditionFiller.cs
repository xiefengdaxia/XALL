using System;
using System.Collections.Generic;
using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using DocumentFormat.OpenXml.Spreadsheet;

namespace XAll.XExcel
{
    /// <summary>
    /// 行级条件：模板里整行写 @if(表达式) / @elseif(表达式) / @else / @endif，
    /// 条件不成立的整行删除，标记行本身也删除；随后把行号重新压紧、合并区域跟着收缩。
    /// </summary>
    internal static class RowConditionFiller
    {
        private static readonly Regex IfRegex =
            new Regex(@"^@(if|elseif)\s*\((.+)\)\s*$", RegexOptions.Compiled | RegexOptions.Singleline);

        private static readonly Regex ElseRegex = new Regex(@"^@else\s*$", RegexOptions.Compiled);
        private static readonly Regex EndIfRegex = new Regex(@"^@endif\s*$", RegexOptions.Compiled);

        public static void Fill(Worksheet worksheet, ValueResolver resolver, SharedStringLookup sharedStrings)
        {
            if (worksheet == null || resolver == null) return;

            var sheetData = worksheet.GetFirstChild<SheetData>();
            if (sheetData == null) return;

            var rows = new List<Row>(sheetData.Elements<Row>());
            if (rows.Count == 0) return;

            var frames = new List<Frame>();
            var kept = new List<Row>();
            var deleted = new List<int>();

            var position = 0;
            foreach (var row in rows)
            {
                position++;
                var index = row.RowIndex != null && row.RowIndex.Value > 0
                    ? (int)row.RowIndex.Value
                    : position;

                string directive, expression;
                if (TryDirective(RowText(row, sharedStrings), out directive, out expression))
                {
                    Apply(directive, expression, frames, resolver);
                    row.Remove();
                    deleted.Add(index);
                    continue;
                }

                if (!IsActive(frames))
                {
                    row.Remove();
                    deleted.Add(index);
                    continue;
                }

                kept.Add(row);
            }

            if (deleted.Count == 0) return;

            CompactMerges(worksheet, deleted);
            Renumber(kept);
        }

        private static void Apply(string directive, string expression, List<Frame> frames, ValueResolver resolver)
        {
            if (directive == "if")
            {
                var parentActive = IsActive(frames);
                var frame = new Frame
                {
                    ParentActive = parentActive,
                    Active = parentActive && ConditionEvaluator.Evaluate(expression, resolver)
                };
                frame.Taken = frame.Active;
                frames.Add(frame);
                return;
            }

            if (frames.Count == 0) return;
            var current = frames[frames.Count - 1];

            if (directive == "elseif")
            {
                current.Active = current.ParentActive && !current.Taken &&
                                 ConditionEvaluator.Evaluate(expression, resolver);
                if (current.Active) current.Taken = true;
            }
            else if (directive == "else")
            {
                current.Active = current.ParentActive && !current.Taken;
                current.Taken = true;
            }
            else if (directive == "endif")
            {
                frames.RemoveAt(frames.Count - 1);
            }
        }

        private static bool IsActive(List<Frame> frames)
        {
            for (var i = 0; i < frames.Count; i++)
            {
                if (!frames[i].Active) return false;
            }
            return true;
        }

        private static bool TryDirective(string raw, out string directive, out string expression)
        {
            directive = null;
            expression = null;

            var text = (raw ?? string.Empty).Trim();
            if (text.Length < 2 || text[0] != '@') return false;

            var match = IfRegex.Match(text);
            if (match.Success)
            {
                directive = match.Groups[1].Value;
                expression = match.Groups[2].Value;
                return true;
            }

            if (ElseRegex.IsMatch(text))
            {
                directive = "else";
                return true;
            }

            if (EndIfRegex.IsMatch(text))
            {
                directive = "endif";
                return true;
            }

            return false;
        }

        private static string RowText(Row row, SharedStringLookup sharedStrings)
        {
            var builder = new StringBuilder();
            foreach (var cell in row.Elements<Cell>())
            {
                var text = CellText.Read(cell, sharedStrings);
                if (!string.IsNullOrEmpty(text)) builder.Append(text);
            }
            return builder.ToString();
        }

        /// <summary>删除行后把保留行压紧成 1..n，并同步单元格引用。</summary>
        private static void Renumber(List<Row> rows)
        {
            for (var i = 0; i < rows.Count; i++)
            {
                var row = rows[i];
                row.RowIndex = (uint)(i + 1);

                var index = (i + 1).ToString(CultureInfo.InvariantCulture);
                foreach (var cell in row.Elements<Cell>())
                {
                    if (cell.CellReference == null || string.IsNullOrEmpty(cell.CellReference.Value)) continue;

                    int oldRow, column;
                    if (!CellText.TryParseReference(cell.CellReference.Value, out oldRow, out column)) continue;
                    cell.CellReference = CellText.ColumnName(column) + index;
                }
            }
        }

        /// <summary>合并区域跟随删除行收缩；整块被删掉时移除该合并。</summary>
        private static void CompactMerges(Worksheet worksheet, List<int> deleted)
        {
            var merges = worksheet.GetFirstChild<MergeCells>();
            if (merges == null || deleted.Count == 0) return;

            deleted.Sort();

            var ranges = new List<string>();
            foreach (var merge in merges.Elements<MergeCell>())
            {
                MergeRange range;
                if (merge.Reference == null || !MergeRange.TryParse(merge.Reference.Value, out range)) continue;

                var removedInside = 0;
                var removedBefore = 0;
                foreach (var row in deleted)
                {
                    if (row < range.StartRow) removedBefore++;
                    else if (row <= range.EndRow) removedInside++;
                }

                var length = range.EndRow - range.StartRow + 1 - removedInside;
                if (length <= 0) continue;

                var start = range.StartRow - removedBefore;
                ranges.Add(new MergeRange(start, start + length - 1, range.StartColumn, range.EndColumn).ToString());
            }

            foreach (var child in new List<MergeCell>(merges.Elements<MergeCell>())) child.Remove();
            foreach (var reference in ranges) merges.Append(new MergeCell { Reference = reference });

            if (ranges.Count == 0)
            {
                merges.Remove();
                return;
            }
            merges.Count = (uint)ranges.Count;
        }

        private sealed class Frame
        {
            public bool ParentActive;
            public bool Taken;
            public bool Active;
        }
    }
}
