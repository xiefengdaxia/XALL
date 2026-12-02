using System;
using System.Collections.Generic;
using System.Text;
using System.Text.RegularExpressions;
using A = DocumentFormat.OpenXml.Drawing;

namespace XAll.XSlide
{
    /// <summary>
    /// 段落文本填充：处理 PowerPoint 把 {{tag}} 拆到多个 run 的情况。
    /// 只合并标签所在的 run，标签之外的格式保持原样。
    /// </summary>
    internal static class TextFiller
    {
        private static readonly Regex TagRegex = new Regex(@"\{\{([^{}]+)\}\}", RegexOptions.Compiled);

        public static bool Fill(A.Paragraph paragraph, ValueResolver resolver)
        {
            if (paragraph == null || resolver == null) return false;

            var changed = false;

            // 每次只替换「当前第一个标签」，替换后重新计算 run 布局；
            // 这样同一 run 里的多个标签、跨 run 的标签都不会错位。
            for (var guard = 0; guard < 1000; guard++)
            {
                List<A.Text> texts;
                List<int> starts;
                string full;

                if (!Layout(paragraph, out texts, out starts, out full)) break;

                var match = TagRegex.Match(full);
                if (!match.Success) break;

                var key = match.Groups[1].Value.Trim();
                var value = resolver.ResolveTag(key);

                if (!Replace(texts, starts, match.Index, match.Index + match.Length, value)) break;
                changed = true;
            }

            return changed;
        }

        private static bool Layout(A.Paragraph paragraph, out List<A.Text> texts, out List<int> starts, out string full)
        {
            texts = new List<A.Text>();
            starts = new List<int>();

            var sb = new StringBuilder();
            foreach (var run in paragraph.Elements<A.Run>())
            {
                var text = run.GetFirstChild<A.Text>();
                if (text == null) continue;
                texts.Add(text);
                starts.Add(sb.Length);
                sb.Append(text.Text ?? string.Empty);
            }

            full = sb.ToString();
            return texts.Count > 0 && full.IndexOf("{{", StringComparison.Ordinal) >= 0;
        }

        private static bool Replace(List<A.Text> texts, List<int> starts, int start, int end, string value)
        {
            var si = Find(texts, starts, start);
            var ei = Find(texts, starts, end - 1);
            if (si < 0 || ei < 0) return false;

            value = value ?? string.Empty;

            if (si == ei)
            {
                var text = texts[si].Text ?? string.Empty;
                var sOff = start - starts[si];
                var eOff = end - starts[si];
                if (sOff < 0 || eOff > text.Length || sOff > eOff) return false;

                texts[si].Text = text.Substring(0, sOff) + value + text.Substring(eOff);
                return true;
            }

            var startText = texts[si].Text ?? string.Empty;
            var startOffset = start - starts[si];
            if (startOffset < 0 || startOffset > startText.Length) return false;
            texts[si].Text = startText.Substring(0, startOffset) + value;

            for (var i = si + 1; i < ei; i++)
            {
                texts[i].Text = string.Empty;
            }

            var endText = texts[ei].Text ?? string.Empty;
            var endOffset = end - starts[ei];
            if (endOffset < 0) endOffset = 0;
            if (endOffset > endText.Length) endOffset = endText.Length;
            texts[ei].Text = endText.Substring(endOffset);

            return true;
        }

        private static int Find(List<A.Text> texts, List<int> starts, int position)
        {
            for (var i = 0; i < texts.Count; i++)
            {
                var length = (texts[i].Text ?? string.Empty).Length;
                if (position >= starts[i] && position < starts[i] + length) return i;
            }
            return -1;
        }
    }
}
