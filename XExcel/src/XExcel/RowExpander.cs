using System;
using System.Collections;
using System.Collections.Generic;
using System.Text;
using System.Text.RegularExpressions;
using DocumentFormat.OpenXml.Spreadsheet;

namespace XAll.XExcel
{
    /// <summary>
    /// 行循环：一行里的标签引用了列表（{{Items.Name}} / {{Obj.Items.Name}} / {{Items}}）时，
    /// 按列表条数复制该行，保留行高与单元格样式。null 集合与空集合都删除模板行。
    /// </summary>
    internal static class RowExpander
    {
        public static bool TryFindList(Row row, ValueResolver resolver, SharedStringLookup sharedStrings,
            out string key, out List<object> items)
        {
            key = null;
            items = null;
            if (row == null) return false;

            var tags = new List<string>();
            foreach (var cell in row.Elements<Cell>())
            {
                var text = CellText.Read(cell, sharedStrings);
                if (text == null || text.IndexOf("{{", StringComparison.Ordinal) < 0) continue;

                foreach (Match match in CellFiller.TagRegex.Matches(text))
                {
                    string tagKey, format;
                    TagFormat.Split(match.Groups[1].Value.Trim(), out tagKey, out format);
                    if (!string.IsNullOrEmpty(tagKey)) tags.Add(tagKey);
                }
            }
            if (tags.Count == 0) return false;

            // 第一轮：真正的列表优先。
            foreach (var tagKey in tags)
            {
                var segments = tagKey.Split('.');

                for (var length = segments.Length; length >= 1; length--)
                {
                    var candidate = Join(segments, length);

                    object value;
                    if (!resolver.TryResolve(candidate, out value)) continue;

                    var list = AsList(value);
                    if (list != null)
                    {
                        key = candidate;
                        items = list;
                        return true;
                    }

                    if (value == null && IsNullCollectionKey(candidate, tags))
                    {
                        key = candidate;
                        items = null;
                        return true;
                    }

                    break;
                }
            }

            // 第二轮：单个对象 → 当作一行处理。
            foreach (var tagKey in tags)
            {
                var segments = tagKey.Split('.');
                if (segments.Length == 0) continue;

                object value;
                if (!resolver.TryResolve(segments[0], out value)) continue;
                if (!IsComplexObject(value)) continue;

                key = segments[0];
                items = new List<object> { value };
                return true;
            }

            return false;
        }

        private static bool IsNullCollectionKey(string candidate, List<string> tags)
        {
            if (candidate.IndexOf('.') < 0) return true;

            var count = 0;
            foreach (var tag in tags)
            {
                if (tag.Length == candidate.Length &&
                    string.Equals(tag, candidate, StringComparison.OrdinalIgnoreCase)) count++;
                else if (tag.Length > candidate.Length &&
                         tag.StartsWith(candidate + ".", StringComparison.OrdinalIgnoreCase)) count++;
            }
            return count > 1;
        }

        private static bool IsComplexObject(object value)
        {
            if (value == null) return false;
            if (value is string || value is byte[]) return false;
            if (value is IFormattable) return false;
            return !(value is IEnumerable);
        }

        private static string Join(string[] segments, int length)
        {
            var builder = new StringBuilder();
            for (var i = 0; i < length; i++)
            {
                if (i > 0) builder.Append('.');
                builder.Append(segments[i]);
            }
            return builder.ToString();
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
