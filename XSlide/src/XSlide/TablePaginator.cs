using System;
using System.Collections;
using System.Collections.Generic;
using System.Text;
using System.Text.RegularExpressions;
using A = DocumentFormat.OpenXml.Drawing;
using P = DocumentFormat.OpenXml.Presentation;

namespace XAll.XSlide
{
    /// <summary>一页表格的数据切块。</summary>
    internal sealed class TablePagePlan
    {
        public string ListKey;
        public readonly List<List<object>> Chunks = new List<List<object>>();
    }

    /// <summary>
    /// 表格分页：找到页内第一张「带 {{List.X}} 标签且行数超过上限」的表格，
    /// 把数据按 RowsPerSlide 切块。表头由模板行以外的固定行保留，随页复制。
    /// </summary>
    internal static class TablePaginator
    {
        private static readonly Regex ListTag =
            new Regex(@"\{\{\s*([A-Za-z_][A-Za-z0-9_]*)\.[^{}]*\}\}", RegexOptions.Compiled);

        public static TablePagePlan Plan(P.Slide slide, ValueResolver resolver, int rowsPerSlide)
        {
            if (slide == null || resolver == null || rowsPerSlide <= 0) return null;

            foreach (var table in slide.Descendants<A.Table>())
            {
                foreach (var row in table.Elements<A.TableRow>())
                {
                    var text = GetText(row);
                    var match = ListTag.Match(text);
                    if (!match.Success) continue;

                    var key = match.Groups[1].Value;
                    var list = resolver.Resolve(key) as IEnumerable;
                    if (list == null) continue;

                    var items = new List<object>();
                    foreach (var item in list) items.Add(item);
                    if (items.Count <= rowsPerSlide) continue;   // 这一页装得下，继续找别的表

                    var plan = new TablePagePlan { ListKey = key };
                    for (var offset = 0; offset < items.Count; offset += rowsPerSlide)
                    {
                        var count = Math.Min(rowsPerSlide, items.Count - offset);
                        plan.Chunks.Add(items.GetRange(offset, count));
                    }
                    return plan;
                }
            }

            return null;
        }

        private static string GetText(A.TableRow row)
        {
            var sb = new StringBuilder();
            foreach (var text in row.Descendants<A.Text>()) sb.Append(text.Text);
            return sb.ToString();
        }
    }
}
