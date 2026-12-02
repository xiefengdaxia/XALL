using System;
using System.Collections.Generic;
using System.Text;
using System.Text.RegularExpressions;
using A = DocumentFormat.OpenXml.Drawing;

namespace XAll.XSlide
{
    /// <summary>
    /// 段落文本填充：处理 PowerPoint 把 {{tag}} 拆到多个 run 的情况。
    /// 普通值只合并标签所在 run；值是 XSlideHyperlink 时重建段落并挂 a:hlinkClick。
    /// </summary>
    internal static class TextFiller
    {
        private static readonly Regex TagRegex = new Regex(@"\{\{([^{}]+)\}\}", RegexOptions.Compiled);

        public static bool Fill(A.Paragraph paragraph, ValueResolver resolver)
        {
            return Fill(paragraph, resolver, null);
        }

        public static bool Fill(A.Paragraph paragraph, ValueResolver resolver, HyperlinkContext links)
        {
            if (paragraph == null || resolver == null) return false;

            if (links != null && HasHyperlink(paragraph, resolver))
            {
                var rebuilt = Rebuild(paragraph, resolver, links);
                if (rebuilt) return true;
                // 段落里有换行/域等特殊节点时退回普通替换（链接降级为文字）
            }

            return FillPlain(paragraph, resolver);
        }

        /// <summary>原来的「只合并标签所在 run」算法，保留格式最完整。</summary>
        private static bool FillPlain(A.Paragraph paragraph, ValueResolver resolver)
        {
            var changed = false;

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

        private static bool HasHyperlink(A.Paragraph paragraph, ValueResolver resolver)
        {
            List<A.Text> texts;
            List<int> starts;
            string full;
            if (!Layout(paragraph, out texts, out starts, out full)) return false;

            foreach (Match match in TagRegex.Matches(full))
            {
                var key = match.Groups[1].Value;
                string plain;
                string format;
                TagFormat.Split(key, out plain, out format);
                var value = resolver.Resolve(plain) as XSlideHyperlink;
                if (value != null && !string.IsNullOrEmpty(value.Url)) return true;
            }
            return false;
        }

        private static bool Rebuild(A.Paragraph paragraph, ValueResolver resolver, HyperlinkContext links)
        {
            // 段落里除了 pPr / run 还有 br、fld 等节点时不重建，避免丢内容
            foreach (var child in paragraph.ChildElements)
            {
                if (child is A.Run || child is A.ParagraphProperties) continue;
                return false;
            }

            List<A.Text> texts;
            List<int> starts;
            string full;
            if (!Layout(paragraph, out texts, out starts, out full)) return false;

            var runs = new List<A.Run>(paragraph.Elements<A.Run>());
            if (runs.Count == 0) return false;

            var segments = new List<Segment>();
            var cursor = 0;

            foreach (Match match in TagRegex.Matches(full))
            {
                if (match.Index > cursor)
                {
                    segments.Add(new Segment(full.Substring(cursor, match.Index - cursor), At(starts, match.Index)));
                }

                var key = match.Groups[1].Value;
                string plain;
                string format;
                TagFormat.Split(key, out plain, out format);
                var raw = resolver.Resolve(plain);
                var link = raw as XSlideHyperlink;

                if (link != null)
                {
                    var id = links.GetId(link.Url);
                    if (id != null)
                    {
                        segments.Add(new Segment(link.Text ?? link.Url, At(starts, match.Index), link, id));
                    }
                    else
                    {
                        segments.Add(new Segment(link.Text ?? string.Empty, At(starts, match.Index)));
                    }
                }
                else
                {
                    segments.Add(new Segment(TagFormat.Format(raw, format), At(starts, match.Index)));
                }

                cursor = match.Index + match.Length;
            }

            if (cursor < full.Length)
            {
                segments.Add(new Segment(full.Substring(cursor), At(starts, cursor)));
            }

            var first = runs[0];
            var parent = first.Parent;
            if (parent == null) return false;

            foreach (var segment in segments)
            {
                if (string.IsNullOrEmpty(segment.Text)) continue;

                var source = runs[Math.Min(segment.RunIndex, runs.Count - 1)];
                var run = new A.Run();

                if (source.RunProperties != null)
                {
                    run.Append(source.RunProperties.CloneNode(true));
                }

                if (segment.Link != null)
                {
                    if (run.RunProperties == null) run.Append(new A.RunProperties());
                    var click = new A.HyperlinkOnClick { Id = segment.RelationshipId };
                    if (!string.IsNullOrEmpty(segment.Link.Tooltip)) click.Tooltip = segment.Link.Tooltip;

                    var extensionList = run.RunProperties.GetFirstChild<A.ExtensionList>();
                    if (extensionList != null) run.RunProperties.InsertBefore(click, extensionList);
                    else run.RunProperties.Append(click);
                }

                run.Append(new A.Text(segment.Text));
                parent.InsertBefore(run, first);
            }

            foreach (var run in runs) run.Remove();
            return true;
        }

        private static int At(List<int> starts, int position)
        {
            // starts[i] <= position 的最后一个
            var index = 0;
            for (var i = 0; i < starts.Count; i++)
            {
                if (starts[i] <= position) index = i;
                else break;
            }
            return index;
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

        private sealed class Segment
        {
            public readonly string Text;
            public readonly int RunIndex;
            public readonly XSlideHyperlink Link;
            public readonly string RelationshipId;

            public Segment(string text, int runIndex)
            {
                Text = text;
                RunIndex = runIndex;
            }

            public Segment(string text, int runIndex, XSlideHyperlink link, string relationshipId)
            {
                Text = text;
                RunIndex = runIndex;
                Link = link;
                RelationshipId = relationshipId;
            }
        }
    }
}
