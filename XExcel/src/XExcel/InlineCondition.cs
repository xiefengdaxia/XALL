using System;
using System.Text.RegularExpressions;

namespace XAll.XExcel
{
    /// <summary>
    /// 单元格内的条件：{{if 表达式}}…{{elseif 表达式}}…{{else}}…{{endif}}，
    /// 支持嵌套。返回展开后的纯文本（不处理普通 {{tag}}）。
    /// </summary>
    internal static class InlineCondition
    {
        private static readonly Regex IfStart =
            new Regex(@"\{\{\s*if\s+(.+?)\s*\}\}", RegexOptions.Compiled);

        private static readonly Regex Token =
            new Regex(@"\{\{\s*(if\b[^{}]*?|elseif\b[^{}]*?|else|endif)\s*\}\}", RegexOptions.Compiled);

        public static string Apply(string text, ValueResolver resolver)
        {
            if (string.IsNullOrEmpty(text) || resolver == null) return text;
            if (text.IndexOf("{{if", StringComparison.OrdinalIgnoreCase) < 0) return text;

            for (var guard = 0; guard < 200; guard++)
            {
                var start = IfStart.Match(text);
                if (!start.Success) return text;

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
                    var token = Token.Match(text, scan);
                    if (!token.Success) break;

                    var kind = Kind(token.Groups[1].Value);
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

                if (end < 0) return text;   // 没有配对的 {{endif}}，原样保留

                var replacement = chosenStart < 0 ? string.Empty : text.Substring(chosenStart, chosenLength);
                text = text.Substring(0, start.Index) + replacement + text.Substring(end);
            }

            return text;
        }

        private static string Kind(string token)
        {
            token = (token ?? string.Empty).Trim();
            if (token.StartsWith("elseif", StringComparison.OrdinalIgnoreCase)) return "elseif";
            if (token.StartsWith("if", StringComparison.OrdinalIgnoreCase)) return "if";
            if (token.StartsWith("endif", StringComparison.OrdinalIgnoreCase)) return "endif";
            return "else";
        }
    }
}
