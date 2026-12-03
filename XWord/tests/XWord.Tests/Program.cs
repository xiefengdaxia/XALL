using System;
using System.Collections.Generic;
using System.Globalization;
using System.Threading;
using XAll.XWord;

namespace XWord.Tests
{
    internal static class Program
    {
        private static int Main()
        {
            Thread.CurrentThread.CurrentCulture = new CultureInfo("zh-CN");
            Thread.CurrentThread.CurrentUICulture = new CultureInfo("zh-CN");

            var tests = new List<KeyValuePair<string, Action>>();
            tests.Add(new KeyValuePair<string, Action>("文本：跨 run + 嵌套键 + 格式后缀", TextTests.FillsAcrossRunsAndNestedKeys));
            tests.Add(new KeyValuePair<string, Action>("文本：保留标签外格式 + xml:space", TextTests.KeepsFormattingAndSpaces));
            tests.Add(new KeyValuePair<string, Action>("文本：POCO / 匿名对象", TextTests.AcceptsPocoAndAnonymous));
            tests.Add(new KeyValuePair<string, Action>("表格：按行循环 + 保留样式", TableTests.RepeatsRows));
            tests.Add(new KeyValuePair<string, Action>("表格：空列表删除模板行", TableTests.RemovesTemplateRowForEmptyList));
            tests.Add(new KeyValuePair<string, Action>("表格：普通单元格标签", TableTests.FillsPlainTableTags));
            tests.Add(new KeyValuePair<string, Action>("图片：段落替换为 Inline Drawing", PictureTests.ReplacesTagWithPicture));
            tests.Add(new KeyValuePair<string, Action>("页眉页脚：文本填充", HeaderFooterTests.FillsHeaderAndFooter));
            tests.Add(new KeyValuePair<string, Action>("文件：SaveAsByTemplate", FileTests.SavesToFile));
            tests.Add(new KeyValuePair<string, Action>("校验：输出可通过 Open XML schema 校验", ValidationTests.RendersValidDocument));
            tests.Add(new KeyValuePair<string, Action>("条件：段落内 {{if}}/{{elseif}}/{{else}}", ConditionTests.InlineIfElse));
            tests.Add(new KeyValuePair<string, Action>("条件：跨段落 @if/@endif", ConditionTests.BlockIfAcrossParagraphs));
            tests.Add(new KeyValuePair<string, Action>("条件：表格行内按行作用域判断", ConditionTests.ConditionInsideTableRowUsesRowScope));
            tests.Add(new KeyValuePair<string, Action>("列表：标量列表重复段落", ListTests.RepeatsParagraphForScalarList));
            tests.Add(new KeyValuePair<string, Action>("列表：标量列表重复表格行", ListTests.RepeatsTableRowForScalarList));
            tests.Add(new KeyValuePair<string, Action>("列表：嵌套路径列表键", ListTests.SupportsNestedListPath));
            tests.Add(new KeyValuePair<string, Action>("健壮性：null 集合等同空集合", RobustnessTests.NullListBehavesLikeEmptyList));
            tests.Add(new KeyValuePair<string, Action>("健壮性：ThrowOnMissingKey", RobustnessTests.ThrowsOnMissingKeyWhenAsked));
            tests.Add(new KeyValuePair<string, Action>("健壮性：非标量值报错", RobustnessTests.NonScalarValueThrowsInsteadOfTypeName));
            tests.Add(new KeyValuePair<string, Action>("图片：表格行内逐行图片", RichTextTests.TableRowImages));
            tests.Add(new KeyValuePair<string, Action>("图片：浮动图片", RichTextTests.FloatingPicture));
            tests.Add(new KeyValuePair<string, Action>("富文本：彩色文字 + 超链接", RichTextTests.ColorTextAndHyperlink));
            tests.Add(new KeyValuePair<string, Action>("富文本：表格单元格里的彩色文字", RichTextTests.ColorTextInsideTableCell));
            tests.Add(new KeyValuePair<string, Action>("流：Stream 重载", StreamTests.RendersFromAndToStreams));

            var failed = 0;
            foreach (var test in tests)
            {
                try
                {
                    test.Value();
                    Console.WriteLine("[PASS] " + test.Key);
                }
                catch (Exception ex)
                {
                    failed++;
                    Console.WriteLine("[FAIL] " + test.Key);
                    Console.WriteLine("       " + ex.GetType().Name + ": " + ex.Message);
                }
            }

            Console.WriteLine();
            Console.WriteLine(failed == 0
                ? "全部通过：" + tests.Count + " 项"
                : "失败 " + failed + " / " + tests.Count);
            return failed == 0 ? 0 : 1;
        }
    }

    internal static class Check
    {
        public static void True(bool condition, string message)
        {
            if (!condition) throw new Exception(message);
        }

        public static void Equal<T>(T expected, T actual, string message)
        {
            if (!EqualityComparer<T>.Default.Equals(expected, actual))
                throw new Exception(message + "（期望 " + expected + "，实际 " + actual + "）");
        }

        public static void Contains(string text, string expected, string message)
        {
            if (text == null || text.IndexOf(expected, StringComparison.Ordinal) < 0)
                throw new Exception(message + "（找不到「" + expected + "」，实际：「" + text + "」）");
        }

        public static void NotContains(string text, string unexpected, string message)
        {
            if (text != null && text.IndexOf(unexpected, StringComparison.Ordinal) >= 0)
                throw new Exception(message + "（仍有「" + unexpected + "」：「" + text + "」）");
        }
    }
}
