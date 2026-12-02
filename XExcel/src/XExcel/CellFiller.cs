using System;
using System.Text.RegularExpressions;
using DocumentFormat.OpenXml.Spreadsheet;

namespace XAll.XExcel
{
    /// <summary>
    /// 单元格填充：把 {{tag}} 换成数据值，写回 InlineString，保留样式（StyleIndex）。
    /// </summary>
    internal static class CellFiller
    {
        internal static readonly Regex TagRegex = new Regex(@"\{\{([^{}]+)\}\}", RegexOptions.Compiled);

        public static void FillRow(Row row, ValueResolver resolver, SharedStringLookup sharedStrings)
        {
            if (row == null || resolver == null) return;

            foreach (var cell in row.Elements<Cell>())
            {
                Fill(cell, resolver, sharedStrings);
            }
        }

        private static void Fill(Cell cell, ValueResolver resolver, SharedStringLookup sharedStrings)
        {
            var text = CellText.Read(cell, sharedStrings);
            if (text == null || text.IndexOf("{{", StringComparison.Ordinal) < 0) return;

            var replaced = ReplaceTags(text, resolver);
            CellText.Write(cell, replaced);
        }

        public static string ReplaceTags(string text, ValueResolver resolver)
        {
            if (text == null) return null;

            return TagRegex.Replace(text, match => resolver.ResolveTag(match.Groups[1].Value.Trim()));
        }
    }
}
