using System;
using System.Collections.Generic;
using System.Globalization;
using System.Threading;
using XAll.XSlide;

namespace XSlide.Tests
{
    internal static class Program
    {
        private static int Main()
        {
            Thread.CurrentThread.CurrentCulture = new CultureInfo("zh-CN");
            Thread.CurrentThread.CurrentUICulture = new CultureInfo("zh-CN");

            var tests = new List<KeyValuePair<string, Action>>();
            tests.Add(new KeyValuePair<string, Action>("文本：跨 run + 嵌套键 + 格式", TextTests.FillsAcrossRunsAndNestedKeys));
            tests.Add(new KeyValuePair<string, Action>("文本：POCO / 匿名对象", TextTests.AcceptsPocoAndAnonymous));
            tests.Add(new KeyValuePair<string, Action>("表格：按行循环", TableTests.RepeatsRows));
            tests.Add(new KeyValuePair<string, Action>("表格：空列表删除模板行", TableTests.RemovesTemplateRowForEmptyList));
            tests.Add(new KeyValuePair<string, Action>("图片：替换占位形状", PictureTests.ReplacesTextBoxWithPicture));
            tests.Add(new KeyValuePair<string, Action>("幻灯片：按数据复制页", SlideTests.RepeatsSlide));
            tests.Add(new KeyValuePair<string, Action>("文件：SaveAsByTemplate", FileTests.SavesToFile));
            tests.Add(new KeyValuePair<string, Action>("分页：表格按行数跨页", PaginationTests.SplitsRowsAcrossSlides));
            tests.Add(new KeyValuePair<string, Action>("分页：每页重复表头", PaginationTests.RepeatsHeaderOnEveryPage));
            tests.Add(new KeyValuePair<string, Action>("分页：插在原位置", PaginationTests.InsertsPagesInPlace));
            tests.Add(new KeyValuePair<string, Action>("分页：整除不多出空页", PaginationTests.ExactMultipleHasNoEmptyPage));
            tests.Add(new KeyValuePair<string, Action>("分页：装得下就不分", PaginationTests.FitsOnOnePageWhenBelowLimit));
            tests.Add(new KeyValuePair<string, Action>("分页：空数据留表头", PaginationTests.EmptyListKeepsHeaderOnly));
            tests.Add(new KeyValuePair<string, Action>("链接：文本 / 形状 / 表格单元格", HyperlinkTests.LinksTextShapeAndTableCell));
            tests.Add(new KeyValuePair<string, Action>("链接：无效 URL 保留文字", HyperlinkTests.KeepsTextWhenUrlInvalid));
            tests.Add(new KeyValuePair<string, Action>("附件：内嵌 OLE 包", AttachmentTests.EmbedsPackage));
            tests.Add(new KeyValuePair<string, Action>("附件：自定义 ProgId（原样嵌入复合文档）", AttachmentTests.SupportsCustomProgIdForCompoundDocument));
            tests.Add(new KeyValuePair<string, Action>("附件：zip 文件不允许自定义 ProgId", AttachmentTests.RejectsCustomProgIdForZipFile));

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
