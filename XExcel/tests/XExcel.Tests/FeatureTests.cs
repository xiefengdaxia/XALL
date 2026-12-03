using System;
using System.Collections.Generic;
using System.IO;
using XAll.XExcel;

namespace XExcel.Tests
{
    internal static class TypedValueTests
    {
        public static void WritesNumbersDatesAndBooleans()
        {
            var template = XlsxBuilder.Build(s => s
                .Row(1).Text("A1", "{{Decimal}}").Text("B1", "{{Int}}").Text("C1", "{{Date}}")
                .Row(2).Text("A2", "{{Flag}}").Text("B2", "{{Percent:P1}}").Text("C2", "{{Time:HH:mm:ss}}"));

            var output = ExcelTemplate.Render(template, new Dictionary<string, object>
            {
                { "Decimal", 1234.5m },
                { "Int", 42 },
                { "Date", new DateTime(2026, 12, 3) },
                { "Flag", true },
                { "Percent", 0.186 },
                { "Time", new DateTime(2026, 12, 3, 14, 30, 0) }
            });

            var sheet = XlsxReader.Sheet(output, 0);

            Check.True(sheet.Cell("A1").IsNumber, "decimal 应该写成数值");
            Check.Equal("1234.5", sheet.Cell("A1").Text, "decimal 值不对");
            Check.True(sheet.Cell("B1").IsNumber, "int 应该写成数值");
            Check.Equal("42", sheet.Cell("B1").Text, "int 值不对");
            Check.True(sheet.Cell("C1").IsNumber, "DateTime 应该写成数值");
            Check.Equal(new DateTime(2026, 12, 3).ToOADate(), double.Parse(sheet.Cell("C1").Text), "日期序列不对");

            Check.True(sheet.Cell("A2").IsBoolean, "bool 应该写成布尔单元格");
            Check.Equal("1", sheet.Cell("A2").Text, "true 应该写成 1");
            Check.Equal("0.0%", sheet.Cell("B2").NumberFormatCode, "P1 没有映射成百分比格式");
            Check.Equal("hh:mm:ss", sheet.Cell("C2").NumberFormatCode, "时间格式没有映射（冒号不能截断键）");
            Check.Equal("14:30:00", new DateTime(1899, 12, 30).AddDays(double.Parse(sheet.Cell("C2").Text)).ToString("HH:mm:ss"),
                "时间值不对");
        }

        public static void NumbersParticipateInFormula()
        {
            var template = XlsxBuilder.Build(s => s
                .Row(1).Text("A1", "名称").Text("B1", "数量")
                .Row(2).Text("A2", "{{Items.Name}}").Text("B2", "{{Items.Qty}}")
                .Row(3).Text("A3", "合计").Text("B3", "SUM(B2:B4)").Text("C3", "$=SUM(B{{$enumrowstart}}:B{{$enumrowend}})"));

            var items = new List<object>
            {
                new Dictionary<string, object> { { "Name", "甲" }, { "Qty", 3 } },
                new Dictionary<string, object> { { "Name", "乙" }, { "Qty", 5 } },
                new Dictionary<string, object> { { "Name", "丙" }, { "Qty", 7 } }
            };

            var output = ExcelTemplate.Render(template, new Dictionary<string, object> { { "Items", items } });
            var sheet = XlsxReader.Sheet(output, 0);

            Check.True(sheet.Cell("B2").IsNumber, "行循环里的数字应该写成数值");
            Check.Equal("7", sheet.Text("B4"), "第 3 行数值不对");
            Check.Equal("SUM(B2:B4)", sheet.Cell("C5").Formula, "$= 公式区间没有替换成实际行号");
            Check.NotContains(sheet.AllText(), "enumrowstart", "公式里残留了占位符");
        }
    }

    internal static class ConditionRowTests
    {
        public static void ExpandsInlineIfInCell()
        {
            var template = XlsxBuilder.Build(s => s
                .Row(1).Text("A1", "金额").Text("B1", "结论")
                .Row(2).Text("A2", "{{Amount}}")
                .Text("B2", "{{if Amount >= 1000}}大额{{elseif Amount >= 500}}中等{{else}}小额{{endif}}"));

            var big = XlsxReader.Sheet(ExcelTemplate.Render(template, new { Amount = 1200 }), 0);
            var mid = XlsxReader.Sheet(ExcelTemplate.Render(template, new { Amount = 600 }), 0);
            var small = XlsxReader.Sheet(ExcelTemplate.Render(template, new { Amount = 100 }), 0);

            Check.Equal("大额", big.Text("B2"), "if 分支不对");
            Check.Equal("中等", mid.Text("B2"), "elseif 分支不对");
            Check.Equal("小额", small.Text("B2"), "else 分支不对");
            Check.NotContains(small.AllText(), "endif", "残留了条件标记");
        }

        public static void FiltersRowsByIf()
        {
            var template = XlsxBuilder.Build(s => s
                .Row(1).Text("A1", "标题").Merge("A1:B1")
                .Row(2).Text("A2", "@if(ShowDetail)")
                .Row(3).Text("A3", "明细行").Text("B3", "{{Value}}")
                .Row(4).Text("A4", "@else")
                .Row(5).Text("A5", "隐藏提示")
                .Row(6).Text("A6", "@endif")
                .Row(7).Text("A7", "结尾"));

            var shown = ExcelTemplate.Render(template, new Dictionary<string, object>
            {
                { "ShowDetail", true },
                { "Value", 9 }
            });
            var hidden = ExcelTemplate.Render(template, new Dictionary<string, object> { { "ShowDetail", false } });

            var shownSheet = XlsxReader.Sheet(shown, 0);
            Check.Equal(3, shownSheet.Rows.Count, "true 分支的行数不对");
            Check.Equal("明细行", shownSheet.Text("A2"), "true 分支没有输出");
            Check.Equal("结尾", shownSheet.Text("A3"), "条件块之后的行没有顶上来");

            var hiddenSheet = XlsxReader.Sheet(hidden, 0);
            Check.Equal(3, hiddenSheet.Rows.Count, "false 分支的行数不对");
            Check.Equal("隐藏提示", hiddenSheet.Text("A2"), "else 分支没有输出");
            Check.NotContains(hiddenSheet.AllText(), "@if", "残留了条件标记");
        }
    }

    internal static class RobustnessTests
    {
        public static void NullListBehavesLikeEmptyList()
        {
            var template = XlsxBuilder.Build(s => s
                .Row(1).Text("A1", "名称")
                .Row(2).Text("A2", "{{Items.Name}}")
                .Row(3).Text("A3", "合计"));

            var withNull = XlsxReader.Sheet(ExcelTemplate.Render(template,
                new Dictionary<string, object> { { "Items", null } }), 0);
            var withEmpty = XlsxReader.Sheet(ExcelTemplate.Render(template,
                new Dictionary<string, object> { { "Items", new List<object>() } }), 0);

            Check.Equal(2, withNull.Rows.Count, "null 集合应该删掉模板行");
            Check.Equal(2, withEmpty.Rows.Count, "空集合应该删掉模板行");
        }

        public static void ThrowsOnMissingKeyWhenAsked()
        {
            var template = XlsxBuilder.Build(s => s.Row(1).Text("A1", "{{Title}}"));

            var thrown = false;
            try
            {
                ExcelTemplate.Render(template, new Dictionary<string, object>(),
                    new RenderOptions { ThrowOnMissingKey = true });
            }
            catch (TemplateKeyMissingException ex)
            {
                thrown = true;
                Check.Equal("Title", ex.Key, "异常里的 Key 不对");
                Check.Equal("A1", ex.Location, "异常里的位置不对");
            }

            Check.True(thrown, "ThrowOnMissingKey 没有抛异常");
            Check.Equal(string.Empty, XlsxReader.Sheet(ExcelTemplate.Render(template, new Dictionary<string, object>()), 0).Text("A1"),
                "默认行为变了");
        }

        public static void NonScalarValueThrows()
        {
            var template = XlsxBuilder.Build(s => s.Row(1).Text("A1", "{{Blob}}"));

            var thrown = false;
            try
            {
                ExcelTemplate.Render(template, new Dictionary<string, object> { { "Blob", new byte[] { 1, 2 } } });
            }
            catch (TemplateValueNotSupportedException ex)
            {
                thrown = true;
                Check.Equal("Blob", ex.Key, "异常里的 Key 不对");
            }

            Check.True(thrown, "非标量值没有报错");
        }
    }

    internal static class NestedListTests
    {
        public static void SupportsNestedListPath()
        {
            var template = XlsxBuilder.Build(s => s
                .Row(1).Text("A1", "名称").Text("B1", "数量")
                .Row(2).Text("A2", "{{Order.Items.Name}}").Text("B2", "{{Order.Items.Qty}}"));

            var data = new Dictionary<string, object>
            {
                {
                    "Order", new Dictionary<string, object>
                    {
                        {
                            "Items", new List<object>
                            {
                                new Dictionary<string, object> { { "Name", "苹果" }, { "Qty", 2 } },
                                new Dictionary<string, object> { { "Name", "香蕉" }, { "Qty", 5 } }
                            }
                        }
                    }
                }
            };

            var sheet = XlsxReader.Sheet(ExcelTemplate.Render(template, data), 0);
            Check.Equal(3, sheet.Rows.Count, "嵌套列表没有展开");
            Check.Equal("苹果", sheet.Text("A2"), "第 1 行不对");
            Check.Equal("5", sheet.Text("B3"), "第 2 行不对");
        }
    }

    internal static class StreamTests
    {
        public static void RendersFromAndToStreams()
        {
            var template = XlsxBuilder.Build(s => s.Row(1).Text("A1", "{{Title}}"));
            var expected = ExcelTemplate.Render(template, new { Title = "流" });

            using (var input = new MemoryStream(template))
            using (var output = new MemoryStream())
            {
                ExcelTemplate.Render(input, output, new { Title = "流" });

                Check.True(input.CanRead, "输入流被关闭了");
                Check.Equal("流", XlsxReader.Sheet(output.ToArray(), 0).Text("A1"), "流输出不对");
            }

            using (var input = new MemoryStream(template))
            {
                var bytes = ExcelTemplate.Render(input, new { Title = "流" });
                Check.Equal(new XlsxReaderProbe(expected).Title, new XlsxReaderProbe(bytes).Title, "Stream 重载结果不一致");
            }
        }

        private sealed class XlsxReaderProbe
        {
            public XlsxReaderProbe(byte[] bytes)
            {
                Title = XlsxReader.Sheet(bytes, 0).Text("A1");
            }

            public string Title { get; private set; }
        }
    }
}
