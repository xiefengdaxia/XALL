using System;
using System.Collections;
using System.Collections.Generic;
using System.Text;
using System.Text.RegularExpressions;
using DocumentFormat.OpenXml;
using W = DocumentFormat.OpenXml.Wordprocessing;

namespace XAll.XWord
{
    /// <summary>
    /// 表格行循环：把含 {{Items.Prop}} / {{Obj.Items.Prop}} / {{Items}} 的行当作模板行，
    /// 按数据复制 N 行并填充。行高、底纹、边框、字体都由 CloneNode(true) 带过去；
    /// 列表为空时删掉模板行，成品里不会残留 {{...}}。
    /// 每个复制行都会：换图（逐行图片）→ 块级条件 → 文本（含段落内条件）→ 嵌套表格。
    /// </summary>
    internal static class TableFiller
    {
        private static readonly Regex AnyTag = new Regex(@"\{\{([^{}]+)\}\}", RegexOptions.Compiled);

        public static void Fill(OpenXmlElement root, ValueResolver resolver, FillContext context, bool topLevel)
        {
            if (root == null || resolver == null) return;

            foreach (var table in new List<W.Table>(root.Descendants<W.Table>()))
            {
                if (table.Parent == null) continue;
                if (topLevel && ElementScope.HasTableAncestor(table)) continue;

                FillTable(table, resolver, context);
            }
        }

        private static void FillTable(W.Table table, ValueResolver resolver, FillContext context)
        {
            var pending = new List<W.TableRow>();

            foreach (var row in new List<W.TableRow>(table.Elements<W.TableRow>()))
            {
                if (!ReferenceEquals(row.Parent, table)) continue;

                string listKey;
                List<object> items;
                if (!TryFindList(row, resolver, out listKey, out items))
                {
                    pending.Add(row);
                    continue;
                }

                if (items != null)
                {
                    foreach (var item in items)
                    {
                        var clone = (W.TableRow)row.CloneNode(true);
                        FillRow(clone, resolver.With(listKey, item), context);
                        table.InsertBefore(clone, row);
                    }
                }

                // 模板行本身永远不保留（空集合 / null 集合都是「删掉」）。
                row.Remove();
            }

            // 非模板行里的嵌套表格也要展开。
            foreach (var row in pending)
            {
                foreach (var cell in row.Elements<W.TableCell>())
                {
                    Fill(cell, resolver, context, false);
                }
            }
        }

        private static void FillRow(W.TableRow row, ValueResolver resolver, FillContext context)
        {
            // 1) 逐行图片：{{Items.Photo}} 用行作用域解析。
            PictureFiller.FillRow(row, resolver, context);

            // 2) 单元格里的块级条件（@if … @endif）用行作用域判断。
            foreach (var cell in row.Elements<W.TableCell>())
            {
                ConditionFiller.Fill(cell, resolver, false);
            }

            // 3) 整段一个标签的颜色 / 超链接（必须在普通文本填充之前）。
            RichTextFiller.Fill(row, resolver, context);

            // 4) 文本：段落内条件 + 普通标签。
            foreach (var paragraph in ElementScope.OwnParagraphs(row))
            {
                TextFiller.Fill(paragraph, resolver);
            }

            // 5) 嵌套表格。
            foreach (var cell in row.Elements<W.TableCell>())
            {
                Fill(cell, resolver, context, false);
            }
        }

        /// <summary>
        /// 找模板行引用的列表：支持 {{Items.Prop}}、{{Obj.Items.Prop}}、{{Items}}。
        /// items 为 null 表示「键存在但值是 null」，与空集合同样删除模板行。
        /// </summary>
        private static bool TryFindList(W.TableRow row, ValueResolver resolver, out string listKey, out List<object> items)
        {
            listKey = null;
            items = null;

            var text = GetRowText(row);
            if (text.IndexOf("{{", StringComparison.Ordinal) < 0) return false;

            var tags = new List<string>();
            foreach (Match match in AnyTag.Matches(text))
            {
                string key, format;
                TagFormat.Split(match.Groups[1].Value.Trim(), out key, out format);
                if (!string.IsNullOrEmpty(key)) tags.Add(key);
            }
            if (tags.Count == 0) return false;

            // 第一轮：真正的列表优先（避免 {{User.Name}} 抢在 {{Items.X}} 前面）。
            foreach (var key in tags)
            {
                var segments = key.Split('.');

                for (var length = segments.Length; length >= 1; length--)
                {
                    var candidate = Join(segments, length);

                    object value;
                    if (!resolver.TryResolve(candidate, out value)) continue;

                    var list = AsList(value);
                    if (list != null)
                    {
                        listKey = candidate;
                        items = list;
                        return true;
                    }

                    if (value == null && IsNullCollectionKey(candidate, tags))
                    {
                        listKey = candidate;
                        items = null;
                        return true;
                    }

                    break;
                }
            }

            // 第二轮：单个对象（不是列表）：按 Items.Prop 填一遍，不复制行。
            foreach (var key in tags)
            {
                var segments = key.Split('.');
                if (segments.Length == 0) continue;

                object value;
                if (!resolver.TryResolve(segments[0], out value)) continue;
                if (!IsComplexObject(value)) continue;

                listKey = segments[0];
                items = new List<object> { value };
                return true;
            }

            return false;
        }

        /// <summary>
        /// 值为 null 时是否应当当作「空列表」删掉模板行。
        /// 只在同一行里有多处引用同一个键（典型表格行），或标签本身就是裸键时才这么判定，
        /// 避免 {{User.Name}} 里 User 恰好为 null 时把整行删掉。
        /// </summary>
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

            // 这些是「值对象」，不是行循环的数据源；当成单对象会把整行克隆一遍并抢先按文本输出。
            if (value is XWordPicture || value is XWordColorText || value is XWordHyperLink) return false;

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

        private static string GetRowText(W.TableRow row)
        {
            var builder = new StringBuilder();
            foreach (var paragraph in ElementScope.OwnParagraphs(row))
            {
                foreach (var text in paragraph.Descendants<W.Text>()) builder.Append(text.Text);
            }
            return builder.ToString();
        }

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
}
