using System;
using System.Collections.Generic;
using System.Text;
using System.Text.RegularExpressions;
using DocumentFormat.OpenXml;
using W = DocumentFormat.OpenXml.Wordprocessing;

namespace XAll.XWord
{
    /// <summary>
    /// 块级条件：@if(表达式) … @elseif(表达式) … @else … @endif。
    /// 标记各自占一个段落（表格里也可以整行写 @if），条件不成立时整块删除。
    /// </summary>
    internal static class ConditionFiller
    {
        private static readonly Regex IfRegex =
            new Regex(@"^@(if|elseif)\s*\((.+)\)\s*$", RegexOptions.Compiled | RegexOptions.Singleline);

        private static readonly Regex ElseRegex = new Regex(@"^@else\s*$", RegexOptions.Compiled);
        private static readonly Regex EndIfRegex = new Regex(@"^@endif\s*$", RegexOptions.Compiled);

        public static void Fill(OpenXmlElement container, ValueResolver resolver, bool skipTables)
        {
            if (container == null || resolver == null) return;
            Process(container, resolver, skipTables);
        }

        private static void Process(OpenXmlElement container, ValueResolver resolver, bool skipTables)
        {
            var frames = new List<Frame>();
            var children = new List<OpenXmlElement>(container.ChildElements);

            foreach (var child in children)
            {
                if (child.Parent == null) continue;
                if (skipTables && child is W.Table) continue;

                string directive, expression;
                if (TryDirective(child, out directive, out expression))
                {
                    Apply(directive, expression, frames, resolver);
                    child.Remove();
                    continue;
                }

                if (!IsActive(frames))
                {
                    child.Remove();
                    continue;
                }

                if (IsContainer(child)) Process(child, resolver, skipTables);
            }

            // 单元格里所有内容都被删掉时补一个空段落，否则 Word 判定文档损坏。
            var cell = container as W.TableCell;
            if (cell != null && cell.GetFirstChild<W.Paragraph>() == null)
                cell.Append(new W.Paragraph());
        }

        private static bool IsContainer(OpenXmlElement element)
        {
            return element is W.Body || element is W.TableCell || element is W.Header ||
                   element is W.Footer || element is W.SdtContentBlock || element is W.SdtContentCell ||
                   element is W.Table || element is W.TableRow || element is W.TextBoxContent;
        }

        private static void Apply(string directive, string expression, List<Frame> frames, ValueResolver resolver)
        {
            if (directive == "if")
            {
                var parentActive = IsActive(frames);
                var frame = new Frame {
                    ParentActive = parentActive,
                    Active = parentActive && ConditionEvaluator.Evaluate(expression, resolver)
                };
                frame.Taken = frame.Active;
                frames.Add(frame);
                return;
            }

            if (frames.Count == 0) return;
            var current = frames[frames.Count - 1];

            if (directive == "elseif")
            {
                current.Active = current.ParentActive && !current.Taken &&
                                 ConditionEvaluator.Evaluate(expression, resolver);
                if (current.Active) current.Taken = true;
            }
            else if (directive == "else")
            {
                current.Active = current.ParentActive && !current.Taken;
                current.Taken = true;
            }
            else if (directive == "endif")
            {
                frames.RemoveAt(frames.Count - 1);
            }
        }

        private static bool IsActive(List<Frame> frames)
        {
            for (var i = 0; i < frames.Count; i++)
            {
                if (!frames[i].Active) return false;
            }
            return true;
        }

        private static bool TryDirective(OpenXmlElement element, out string directive, out string expression)
        {
            directive = null;
            expression = null;

            string text;
            var paragraph = element as W.Paragraph;
            if (paragraph != null)
            {
                text = TextFiller.GetText(paragraph);
            }
            else if (element is W.TableRow)
            {
                var builder = new StringBuilder();
                foreach (var run in element.Descendants<W.Text>()) builder.Append(run.Text);
                text = builder.ToString();
            }
            else
            {
                return false;
            }

            var trimmed = (text ?? string.Empty).Trim();
            if (trimmed.Length < 2 || trimmed[0] != '@') return false;

            var match = IfRegex.Match(trimmed);
            if (match.Success)
            {
                directive = match.Groups[1].Value;
                expression = match.Groups[2].Value;
                return true;
            }

            if (ElseRegex.IsMatch(trimmed))
            {
                directive = "else";
                return true;
            }

            if (EndIfRegex.IsMatch(trimmed))
            {
                directive = "endif";
                return true;
            }

            return false;
        }

        private sealed class Frame
        {
            public bool ParentActive;
            public bool Taken;
            public bool Active;
        }
    }
}
