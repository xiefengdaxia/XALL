using System;
using System.Collections.Generic;
using System.Globalization;
using System.Threading;
using XAll.XExcel;

namespace XExcel.Tests
{
    internal static class Program
    {
        private static int Main()
        {
            Thread.CurrentThread.CurrentCulture = new CultureInfo("zh-CN");
            Thread.CurrentThread.CurrentUICulture = new CultureInfo("zh-CN");

            var tests = new List<KeyValuePair<string, Action>>();
            tests.Add(new KeyValuePair<string, Action>("单元格：共享字符串 / 内联字符串替换并保留样式", CellTests.ReplacesSharedAndInlineStrings));
            tests.Add(new KeyValuePair<string, Action>("单元格：共享字符串表不残留标签", CellTests.CleansSharedStringTable));
            tests.Add(new KeyValuePair<string, Action>("文本：多级键（字典）", TextTests.ResolvesNestedKeys));
            tests.Add(new KeyValuePair<string, Action>("文本：POCO / 匿名对象", TextTests.AcceptsPocoAndAnonymous));
            tests.Add(new KeyValuePair<string, Action>("格式：N2 / 日期 / 混合文本", FormatTests.AppliesFormats));
            tests.Add(new KeyValuePair<string, Action>("行循环：复制模板行（行高、样式、行号）", RowTests.RepeatsRows));
            tests.Add(new KeyValuePair<string, Action>("行循环：同表两个列表互不干扰", RowTests.KeepsTwoListsIndependent));
            tests.Add(new KeyValuePair<string, Action>("行循环：空列表删除模板行", RowTests.RemovesTemplateRowForEmptyList));
            tests.Add(new KeyValuePair<string, Action>("工作表：多个表都处理", SheetTests.FillsEveryWorksheet));
            tests.Add(new KeyValuePair<string, Action>("合并单元格：随行复制与平移", MergeTests.KeepsMergedCellsAligned));
            tests.Add(new KeyValuePair<string, Action>("合并单元格：空列表删除模板行时一并清理", MergeTests.DropsMergeWhenTemplateRowIsRemoved));
            tests.Add(new KeyValuePair<string, Action>("文件：SaveAsByTemplate", FileTests.SavesToFile));
            tests.Add(new KeyValuePair<string, Action>("输出：通过 OpenXML 校验", ValidityTests.OutputPassesOpenXmlValidation));
            tests.Add(new KeyValuePair<string, Action>("类型：数字/日期/布尔按类型写入", TypedValueTests.WritesNumbersDatesAndBooleans));
            tests.Add(new KeyValuePair<string, Action>("类型：数字参与公式与 SUM", TypedValueTests.NumbersParticipateInFormula));
            tests.Add(new KeyValuePair<string, Action>("条件：@if/@else/@endif 行筛选", ConditionRowTests.FiltersRowsByIf));
            tests.Add(new KeyValuePair<string, Action>("条件：单元格内 {{if}} 展开", ConditionRowTests.ExpandsInlineIfInCell));
            tests.Add(new KeyValuePair<string, Action>("健壮性：null 集合等同空集合", RobustnessTests.NullListBehavesLikeEmptyList));
            tests.Add(new KeyValuePair<string, Action>("健壮性：ThrowOnMissingKey", RobustnessTests.ThrowsOnMissingKeyWhenAsked));
            tests.Add(new KeyValuePair<string, Action>("健壮性：非标量值报错", RobustnessTests.NonScalarValueThrows));
            tests.Add(new KeyValuePair<string, Action>("列表：嵌套路径列表键", NestedListTests.SupportsNestedListPath));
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
                    Console.WriteLine("       " + ex.StackTrace);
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
