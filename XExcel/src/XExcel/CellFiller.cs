using System;
using System.Text.RegularExpressions;
using DocumentFormat.OpenXml.Spreadsheet;

namespace XAll.XExcel
{
    /// <summary>
    /// 单元格填充：把 {{tag}} 换成数据值。
    /// 整格只有一个标签时按值类型写（数字/日期/布尔），保留样式（StyleIndex）；
    /// 夹在文字中间时仍拼成字符串。
    /// </summary>
    internal static class CellFiller
    {
        internal static readonly Regex TagRegex = new Regex(@"\{\{([^{}]+)\}\}", RegexOptions.Compiled);

        public static void FillRow(Row row, ValueResolver resolver, SharedStringLookup sharedStrings,
            NumberFormatRegistry formats)
        {
            if (row == null || resolver == null) return;

            foreach (var cell in row.Elements<Cell>())
            {
                Fill(cell, resolver, sharedStrings, formats);
            }
        }

        private static void Fill(Cell cell, ValueResolver resolver, SharedStringLookup sharedStrings,
            NumberFormatRegistry formats)
        {
            var text = CellText.Read(cell, sharedStrings);
            if (text == null || text.IndexOf("{{", StringComparison.Ordinal) < 0) return;

            // 单元格内条件先展开，剩下的普通标签再取值。
            text = InlineCondition.Apply(text, resolver);

            var reference = cell.CellReference == null ? null : cell.CellReference.Value;
            var trimmed = text.Trim();

            // $= 开头的公式区间留给 FormulaFiller，避免占位符被当成普通标签清掉。
            if (trimmed.StartsWith("$=", StringComparison.Ordinal)) return;

            if (IsSingleTag(trimmed))
            {
                object value;
                string format;
                string key;
                var tag = trimmed.Substring(2, trimmed.Length - 4);
                TagFormat.Split(tag, out key, out format);

                if (!resolver.TryResolveTag(tag, reference, out value, out format))
                {
                    CellText.Write(cell, string.Empty);
                    return;
                }

                CellText.WriteValue(cell, value, format, key, formats,
                    cell.StyleIndex == null ? (uint?)null : cell.StyleIndex.Value);
                return;
            }

            var replaced = ReplaceTags(text, resolver, reference);
            CellText.Write(cell, replaced);
        }

        public static string ReplaceTags(string text, ValueResolver resolver)
        {
            return ReplaceTags(text, resolver, null);
        }

        public static string ReplaceTags(string text, ValueResolver resolver, string location)
        {
            if (text == null) return null;

            return TagRegex.Replace(text, match => resolver.ResolveTag(match.Groups[1].Value.Trim(), location));
        }

        private static bool IsSingleTag(string text)
        {
            return text.Length > 4 &&
                   text.StartsWith("{{", StringComparison.Ordinal) &&
                   text.EndsWith("}}", StringComparison.Ordinal) &&
                   text.IndexOf("}}", 2, StringComparison.Ordinal) == text.Length - 2;
        }
    }
}
