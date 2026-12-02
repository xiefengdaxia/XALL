using System;
using System.Collections;
using System.Collections.Generic;
using System.Text.RegularExpressions;
using DocumentFormat.OpenXml.Spreadsheet;

namespace XAll.XExcel
{
    /// <summary>
    /// 行循环：一行里的标签引用了列表（例如 {{Items.Name}}）时，
    /// 按列表条数复制该行，保留行高与单元格样式。
    /// </summary>
    internal static class RowExpander
    {
        public static bool TryFindList(Row row, ValueResolver resolver, SharedStringLookup sharedStrings,
            out string key, out List<object> items)
        {
            key = null;
            items = null;
            if (row == null) return false;

            foreach (var cell in row.Elements<Cell>())
            {
                var text = CellText.Read(cell, sharedStrings);
                if (text == null || text.IndexOf("{{", StringComparison.Ordinal) < 0) continue;

                foreach (Match match in CellFiller.TagRegex.Matches(text))
                {
                    string tagKey, format;
                    TagFormat.Split(match.Groups[1].Value.Trim(), out tagKey, out format);

                    var root = RootKey(tagKey);
                    if (root == null) continue;

                    var list = AsList(resolver.Resolve(root));
                    if (list == null) continue;

                    key = root;
                    items = list;
                    return true;
                }
            }

            return false;
        }

        private static string RootKey(string key)
        {
            if (string.IsNullOrEmpty(key)) return null;

            var dot = key.IndexOf('.');
            var root = dot < 0 ? key : key.Substring(0, dot);
            root = root.Trim();
            return root.Length == 0 ? null : root;
        }

        /// <summary>只有真正的「列表」才触发行循环；字典、字符串、byte[] 都不算。</summary>
        private static List<object> AsList(object value)
        {
            if (value == null || value is string || value is byte[] || value is IDictionary) return null;

            var enumerable = value as IEnumerable;
            if (enumerable == null) return null;

            var result = new List<object>();
            foreach (var item in enumerable) result.Add(item);
            return result;
        }
    }

    /// <summary>一次行复制：模板行原位置 + 生成的行数。</summary>
    internal sealed class RowExpansion
    {
        public RowExpansion(int index, int count)
        {
            Index = index;
            Count = count;
        }

        public int Index { get; private set; }

        public int Count { get; private set; }
    }
}
