using System.Collections;
using System.Collections.Generic;
using System.Text;
using System.Text.RegularExpressions;
using A = DocumentFormat.OpenXml.Drawing;
using P = DocumentFormat.OpenXml.Presentation;

namespace XAll.XSlide
{
    /// <summary>
    /// 表格行循环：把含 {{Items.Prop}} 的行当模板行，按数据复制 N 行并填充。
    /// 行内格式（填充色、边框、字号）由 CloneNode 原样保留。
    /// </summary>
    internal static class TableFiller
    {
        private static readonly Regex ListTag =
            new Regex(@"\{\{\s*([^{}\s.]+)\.([^{}]+?)\s*\}\}", RegexOptions.Compiled);

        public static void Fill(P.Slide slide, ValueResolver resolver, HyperlinkContext links = null)
        {
            if (slide == null) return;

            foreach (var table in slide.Descendants<A.Table>())
            {
                var rows = new List<A.TableRow>(table.Elements<A.TableRow>());

                foreach (var row in rows)
                {
                    if (row.Parent == null || row.Parent != table) continue;

                    var text = GetText(row);
                    var match = ListTag.Match(text);
                    if (!match.Success) continue;

                    var listKey = match.Groups[1].Value;
                    var raw = resolver.Resolve(listKey);
                    if (raw == null) continue;

                    var list = raw as IEnumerable;
                    if (list == null)
                    {
                        // 单对象：直接按 Items.Prop 填充，不复制行
                        FillRow(row, resolver.With(listKey, raw), links);
                        continue;
                    }

                    var any = false;
                    foreach (var item in list)
                    {
                        any = true;
                        var clone = (A.TableRow)row.CloneNode(true);
                        FillRow(clone, resolver.With(listKey, item), links);
                        table.InsertBefore(clone, row);
                    }

                    // 列表为空时删除模板行，避免把 {{...}} 留在成品里
                    if (any || row.Parent == table) row.Remove();
                }
            }
        }

        private static void FillRow(A.TableRow row, ValueResolver resolver, HyperlinkContext links)
        {
            foreach (var paragraph in row.Descendants<A.Paragraph>())
            {
                TextFiller.Fill(paragraph, resolver, links);
            }
        }

        private static string GetText(A.TableRow row)
        {
            var sb = new StringBuilder();
            foreach (var text in row.Descendants<A.Text>())
            {
                sb.Append(text.Text);
            }
            return sb.ToString();
        }
    }
}
