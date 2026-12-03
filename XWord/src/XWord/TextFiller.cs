using System;
using System.Collections.Generic;
using System.Text;
using System.Text.RegularExpressions;
using DocumentFormat.OpenXml;
using W = DocumentFormat.OpenXml.Wordprocessing;

namespace XAll.XWord
{
    /// <summary>
    /// 段落文本填充：处理 Word 把 {{tag}} 拆到多个 &lt;w:r&gt;/&lt;w:t&gt; 的情况。
    /// 做法是每次重新拼出整段文字、只替换命中的那一段区间，
    /// 因此标签以外的 run（加粗、字号、颜色）完全不受影响。
    /// 同一套「拼出整段再定点替换」的机制也用来展开段落内的 {{if}}…{{endif}}。
    /// </summary>
    internal static class TextFiller
    {
        private static readonly Regex TagRegex = new Regex(@"\{\{([^{}]+)\}\}", RegexOptions.Compiled);

        private static readonly Regex IfStartRegex =
            new Regex(@"\{\{\s*if\s+(.+?)\s*\}\}", RegexOptions.Compiled);

        private static readonly Regex IfTokenRegex =
            new Regex(@"\{\{\s*(if\b[^{}]*?|elseif\b[^{}]*?|else|endif)\s*\}\}", RegexOptions.Compiled);

        public static bool Fill(W.Paragraph paragraph, ValueResolver resolver)
        {
            if (paragraph == null || resolver == null) return false;

            var changed = FillConditions(paragraph, resolver);
            var location = Describe(paragraph);

            // 每轮只换掉「当前第一个」标签，换完重新计算布局，
            // 这样同一个 run 里的多个标签、跨 run 的标签都不会错位。
            for (var guard = 0; guard < 1000; guard++)
            {
                List<W.Text> texts;
                List<int> offsets;
                string full;

                if (!Layout(paragraph, out texts, out offsets, out full)) break;

                var match = TagRegex.Match(full);
                if (!match.Success) break;

                var value = resolver.ResolveTag(match.Groups[1].Value.Trim(), location);
                if (!Replace(texts, offsets, match.Index, match.Index + match.Length, value)) break;

                changed = true;
            }

            return changed;
        }

        /// <summary>展开段落内的 {{if x}}…{{elseif y}}…{{else}}…{{endif}}（支持嵌套）。</summary>
        public static bool FillConditions(W.Paragraph paragraph, ValueResolver resolver)
        {
            var changed = false;

            for (var guard = 0; guard < 200; guard++)
            {
                List<W.Text> texts;
                List<int> offsets;
                string full;
                if (!Layout(paragraph, out texts, out offsets, out full)) return changed;

                var start = IfStartRegex.Match(full);
                if (!start.Success) return changed;

                var depth = 1;
                var segmentStart = start.Index + start.Length;
                var segmentExpression = start.Groups[1].Value;
                var segmentAlways = false;
                var decided = false;
                var chosenStart = -1;
                var chosenLength = 0;
                var end = -1;

                var scan = segmentStart;
                while (true)
                {
                    var token = IfTokenRegex.Match(full, scan);
                    if (!token.Success) break;

                    var kind = TokenKind(token.Groups[1].Value);
                    var tokenEnd = token.Index + token.Length;

                    if (kind == "if")
                    {
                        depth++;
                        scan = tokenEnd;
                        continue;
                    }

                    if (kind == "endif")
                    {
                        depth--;
                        if (depth == 0)
                        {
                            if (!decided && (segmentAlways || ConditionEvaluator.Evaluate(segmentExpression, resolver)))
                            {
                                chosenStart = segmentStart;
                                chosenLength = token.Index - segmentStart;
                                decided = true;
                            }
                            end = tokenEnd;
                            break;
                        }
                        scan = tokenEnd;
                        continue;
                    }

                    if (depth == 1)
                    {
                        if (!decided && (segmentAlways || ConditionEvaluator.Evaluate(segmentExpression, resolver)))
                        {
                            chosenStart = segmentStart;
                            chosenLength = token.Index - segmentStart;
                            decided = true;
                        }

                        segmentStart = tokenEnd;
                        if (kind == "else")
                        {
                            segmentExpression = null;
                            segmentAlways = true;
                        }
                        else
                        {
                            segmentExpression = token.Groups[1].Value.Substring(6).Trim();
                            segmentAlways = false;
                        }
                    }

                    scan = tokenEnd;
                }

                if (end < 0) return changed;   // 没有配对的 {{endif}}，保持原样

                var replacement = chosenStart < 0 ? string.Empty : full.Substring(chosenStart, chosenLength);
                if (!Replace(texts, offsets, start.Index, end, replacement)) return changed;
                changed = true;
            }

            return changed;
        }

        private static string TokenKind(string token)
        {
            token = (token ?? string.Empty).Trim();
            if (token.StartsWith("elseif", StringComparison.OrdinalIgnoreCase)) return "elseif";
            if (token.StartsWith("if", StringComparison.OrdinalIgnoreCase)) return "if";
            if (token.StartsWith("endif", StringComparison.OrdinalIgnoreCase)) return "endif";
            return "else";
        }

        /// <summary>取段落自身的 &lt;w:t&gt;（不含段落内文本框里的子段落）。</summary>
        internal static List<W.Text> OwnTexts(W.Paragraph paragraph)
        {
            var result = new List<W.Text>();
            if (paragraph == null) return result;

            foreach (var text in paragraph.Descendants<W.Text>())
            {
                var parent = text.Parent;
                while (parent != null && !(parent is W.Paragraph)) parent = parent.Parent;

                if (ReferenceEquals(parent, paragraph)) result.Add(text);
            }
            return result;
        }

        /// <summary>段落纯文本（标签可能被拆开，所以必须拼起来看）。</summary>
        internal static string GetText(W.Paragraph paragraph)
        {
            var sb = new StringBuilder();
            foreach (var text in OwnTexts(paragraph)) sb.Append(text.Text);
            return sb.ToString();
        }

        /// <summary>整段只剩一个值：保留第一个 run 的格式，清掉其余 run。</summary>
        internal static void SetSingleRunText(W.Paragraph paragraph, string value)
        {
            var runs = new List<W.Run>(paragraph.Elements<W.Run>());
            W.Run keep = null;

            foreach (var run in runs)
            {
                if (keep == null && run.GetFirstChild<W.Text>() != null) keep = run;
            }

            foreach (var child in new List<OpenXmlElement>(paragraph.ChildElements))
            {
                if (child is W.ParagraphProperties) continue;
                if (ReferenceEquals(child, keep)) continue;
                child.Remove();
            }

            if (keep == null)
            {
                keep = new W.Run();
                paragraph.Append(keep);
            }

            foreach (var extra in new List<OpenXmlElement>(keep.ChildElements))
            {
                if (extra is W.Text) continue;
                if (extra is W.RunProperties) continue;
                extra.Remove();
            }

            var text = keep.GetFirstChild<W.Text>();
            if (text == null)
            {
                text = new W.Text();
                keep.Append(text);
            }
            SetText(text, value);
        }

        private static string Describe(W.Paragraph paragraph)
        {
            var text = GetText(paragraph);
            if (text.Length > 40) text = text.Substring(0, 40) + "…";
            return "段落「" + text + "」";
        }

        private static bool Layout(W.Paragraph paragraph, out List<W.Text> texts, out List<int> offsets, out string full)
        {
            texts = OwnTexts(paragraph);
            offsets = new List<int>(texts.Count);

            var sb = new StringBuilder();
            foreach (var text in texts)
            {
                offsets.Add(sb.Length);
                sb.Append(text.Text ?? string.Empty);
            }

            full = sb.ToString();
            return texts.Count > 0 && full.IndexOf("{{", StringComparison.Ordinal) >= 0;
        }

        private static bool Replace(List<W.Text> texts, List<int> offsets, int start, int end, string value)
        {
            var first = Locate(texts, offsets, start);
            var last = Locate(texts, offsets, end - 1);
            if (first < 0 || last < 0) return false;

            value = value ?? string.Empty;

            if (first == last)
            {
                var text = texts[first].Text ?? string.Empty;
                var from = start - offsets[first];
                var to = end - offsets[first];
                if (from < 0 || to > text.Length || from > to) return false;

                SetText(texts[first], text.Substring(0, from) + value + text.Substring(to));
                return true;
            }

            var head = texts[first].Text ?? string.Empty;
            var headOffset = start - offsets[first];
            if (headOffset < 0 || headOffset > head.Length) return false;
            SetText(texts[first], head.Substring(0, headOffset) + value);

            // 中间的 run 整体清空，但保留空 run，避免连带丢掉 run 上的格式定义。
            for (var i = first + 1; i < last; i++) SetText(texts[i], string.Empty);

            var tail = texts[last].Text ?? string.Empty;
            var tailOffset = end - offsets[last];
            if (tailOffset < 0) tailOffset = 0;
            if (tailOffset > tail.Length) tailOffset = tail.Length;
            SetText(texts[last], tail.Substring(tailOffset));

            return true;
        }

        private static int Locate(List<W.Text> texts, List<int> offsets, int position)
        {
            for (var i = 0; i < texts.Count; i++)
            {
                var length = (texts[i].Text ?? string.Empty).Length;
                if (position >= offsets[i] && position < offsets[i] + length) return i;
            }
            return -1;
        }

        /// <summary>写 &lt;w:t&gt;；首尾有空格时必须带 xml:space="preserve"，否则 Word 会吃掉。</summary>
        internal static void SetText(W.Text element, string value)
        {
            value = value ?? string.Empty;
            element.Text = value;

            if (NeedsPreserve(value))
                element.Space = SpaceProcessingModeValues.Preserve;
        }

        private static bool NeedsPreserve(string value)
        {
            if (string.IsNullOrEmpty(value)) return false;
            return char.IsWhiteSpace(value[0]) || char.IsWhiteSpace(value[value.Length - 1]);
        }
    }
}
