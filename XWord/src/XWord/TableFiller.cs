using System.Collections;
using System.Collections.Generic;
using System.Text;
using System.Text.RegularExpressions;
using DocumentFormat.OpenXml;
using W = DocumentFormat.OpenXml.Wordprocessing;

namespace XAll.XWord
{
    /// <summary>
    /// 表格行循环：把含 {{Items.Prop}} 的行当作模板行，按数据复制 N 行并填充。
    /// 行高、单元格底纹、边框、字体都由 CloneNode(true) 原样带过去；
    /// 列表为空时删掉模板行，成品里不会残留 {{...}}。
    /// </summary>
    internal static class TableFiller
    {
        private static readonly Regex ListTag =
            new Regex(@"\{\{\s*([A-Za-z_][A-Za-z0-9_]*)\.([^{}]+?)\s*\}\}", RegexOptions.Compiled);

        public static void Fill(OpenXmlElement root, ValueResolver resolver)
        {
            if (root == null || resolver == null) return;

            var tables = new List<W.Table>(root.Descendants<W.Table>());

            foreach (var table in tables)
            {
                // 只取直属行：嵌套表格的行由其自己的 Table 负责，不在这里重复处理。
                var rows = new List<W.TableRow>(table.Elements<W.TableRow>());

                foreach (var row in rows)
                {
                    if (!ReferenceEquals(row.Parent, table)) continue;

                    var match = ListTag.Match(GetRowText(row));
                    if (!match.Success) continue;

                    var listKey = match.Groups[1].Value;
                    var raw = resolver.Resolve(listKey);
                    if (raw == null) continue;

                    var list = raw as IEnumerable;
                    if (list == null)
                    {
                        // 单个对象：不复制行，直接按 Items.Prop 填一遍。
                        FillRow(row, resolver.With(listKey, raw));
                        continue;
                    }

                    foreach (var item in list)
                    {
                        var clone = (W.TableRow)row.CloneNode(true);
                        FillRow(clone, resolver.With(listKey, item));
                        table.InsertBefore(clone, row);
                    }

                    // 模板行本身永远不保留（列表为空时就是「删除」）。
                    row.Remove();
                }
            }
        }

        private static void FillRow(W.TableRow row, ValueResolver resolver)
        {
            foreach (var paragraph in row.Descendants<W.Paragraph>())
            {
                TextFiller.Fill(paragraph, resolver);
            }
        }

        private static string GetRowText(W.TableRow row)
        {
            var sb = new StringBuilder();
            foreach (var text in row.Descendants<W.Text>()) sb.Append(text.Text);
            return sb.ToString();
        }
    }
}
