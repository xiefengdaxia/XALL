using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using XAll.XExcel;

namespace XExcel.Tests
{
    internal static class CellTests
    {
        public static void ReplacesSharedAndInlineStrings()
        {
            // A2 来自共享字符串表，A3 本身就是 InlineString，A4 带样式。
            var template = XlsxBuilder.Build(s => s
                .Row(1).Text("A1", "标题")
                .Row(2).Styled("A2", "{{Title}}", 1)
                .Row(3).Inline("A3", "前缀 {{Title}} 后缀")
                .Row(4).Styled("A4", "{{Count}}", 1));

            var output = ExcelTemplate.Render(template, new Dictionary<string, object>
            {
                { "Title", "季度报告" },
                { "Count", 42 }
            });

            var sheet = XlsxReader.Sheet(output, 0);

            Check.Equal("季度报告", sheet.Text("A2"), "共享字符串单元格没有替换");
            Check.Equal("前缀 季度报告 后缀", sheet.Text("A3"), "内联字符串单元格没有替换");
            Check.Equal("42", sheet.Text("A4"), "数字单元格没有替换");
            Check.NotContains(sheet.AllText(), "{{", "单元格里残留了模板标签");

            var a2 = sheet.Cell("A2");
            Check.True(a2.Inline, "替换后应该写成 InlineString");
            Check.Equal((uint?)1U, a2.StyleIndex, "样式（StyleIndex）被改掉了");
            Check.Equal((uint?)1U, sheet.Cell("A4").StyleIndex, "样式（StyleIndex）被改掉了");
        }

        public static void CleansSharedStringTable()
        {
            var template = XlsxBuilder.Build(s => s
                .Row(1).Text("A1", "{{Title}}")
                .Row(2).Text("A2", "{{User.Name}}"));

            var output = ExcelTemplate.Render(template, new Dictionary<string, object>
            {
                { "Title", "报表" },
                { "User", new Dictionary<string, object> { { "Name", "张三" } } }
            });

            foreach (var text in XlsxReader.SharedStrings(output))
            {
                Check.NotContains(text, "{{", "共享字符串表里还有模板标签");
            }
        }
    }

    internal static class TextTests
    {
        public static void ResolvesNestedKeys()
        {
            var template = XlsxBuilder.Build(s => s
                .Row(1).Text("A1", "{{User.Name}}")
                .Row(2).Text("A2", "{{User.Address.City}}"));

            var data = new Dictionary<string, object>
            {
                {
                    "User", new Dictionary<string, object>
                    {
                        { "Name", "张三" },
                        { "Address", new Dictionary<string, object> { { "City", "上海" } } }
                    }
                }
            };

            var output = ExcelTemplate.Render(template, data);
            var sheet = XlsxReader.Sheet(output, 0);

            Check.Equal("张三", sheet.Text("A1"), "多级键（字典）没有解析");
            Check.Equal("上海", sheet.Text("A2"), "三层键（字典）没有解析");
        }

        public static void AcceptsPocoAndAnonymous()
        {
            var template = XlsxBuilder.Build(s => s
                .Row(1).Text("A1", "{{Title}} / {{Count}}")
                .Row(2).Text("A2", "{{User.Name}}")
                .Row(3).Text("A3", "{{User.Address.City}}"));

            var data = new
            {
                Title = "POCO",
                Count = 3,
                User = new PocoUser
                {
                    Name = "李四",
                    Address = new PocoAddress { City = "北京" }
                }
            };

            var output = ExcelTemplate.Render(template, data);
            var sheet = XlsxReader.Sheet(output, 0);

            Check.Equal("POCO / 3", sheet.Text("A1"), "匿名对象没有解析");
            Check.Equal("李四", sheet.Text("A2"), "POCO 属性没有解析");
            Check.Equal("北京", sheet.Text("A3"), "嵌套 POCO 属性没有解析");
        }

        private sealed class PocoUser
        {
            public string Name { get; set; }

            public PocoAddress Address { get; set; }
        }

        private sealed class PocoAddress
        {
            public string City { get; set; }
        }
    }

    internal static class FormatTests
    {
        public static void AppliesFormats()
        {
            var template = XlsxBuilder.Build(s => s
                .Row(1).Text("A1", "{{Amount:N2}}")
                .Row(2).Text("A2", "{{Date:yyyy/MM/dd}}")
                .Row(3).Text("A3", "单价 {{Price:N1}} 元"));

            var output = ExcelTemplate.Render(template, new Dictionary<string, object>
            {
                { "Amount", 1234.5m },
                { "Date", new DateTime(2026, 12, 2) },
                { "Price", 9.87d }
            });

            var sheet = XlsxReader.Sheet(output, 0);

            var amount = sheet.Cell("A1");
            Check.Equal("1234.5", amount.Text, "金额的数值不对");
            Check.True(amount.IsNumber, "N2 金额应该写成数值单元格（可参与 SUM）");
            Check.Equal("#,##0.00", amount.NumberFormatCode, "N2 没有映射成 Excel 数字格式");

            var date = sheet.Cell("A2");
            Check.True(date.IsNumber, "日期应该写成数值单元格（Excel 日期序列）");
            Check.Equal("yyyy/mm/dd", date.NumberFormatCode, "日期格式没有映射");
            Check.Equal(new DateTime(2026, 12, 2).ToOADate(), double.Parse(date.Text), "日期序列值不对");

            Check.Equal("单价 9.9 元", sheet.Text("A3"), "标签夹在文本中间时格式没有生效");
            Check.True(sheet.Cell("A3").Inline, "混合文本应该保持文本单元格");
        }
    }

    internal static class RowTests
    {
        public static void RepeatsRows()
        {
            var template = XlsxBuilder.Build(s => s
                .Row(1).Text("A1", "名称").Text("B1", "数量")
                .Row(2, 36).Styled("A2", "{{Items.Name}}", 1).Text("B2", "{{Items.Qty}}")
                .Row(3).Text("A3", "合计").Text("B3", "{{Total}}"));

            var items = new List<object>
            {
                new Dictionary<string, object> { { "Name", "苹果" }, { "Qty", 3 } },
                new Dictionary<string, object> { { "Name", "香蕉" }, { "Qty", 5 } },
                new Dictionary<string, object> { { "Name", "橙子" }, { "Qty", 7 } }
            };

            var output = ExcelTemplate.Render(template, new Dictionary<string, object>
            {
                { "Items", items },
                { "Total", 15 }
            });

            var sheet = XlsxReader.Sheet(output, 0);

            Check.Equal(5, sheet.Rows.Count, "行数不对（表头 + 3 行数据 + 合计）");
            Check.Equal("苹果", sheet.Text("A2"), "第 1 行名称不对");
            Check.Equal("香蕉", sheet.Text("A3"), "第 2 行名称不对");
            Check.Equal("橙子", sheet.Text("A4"), "第 3 行名称不对");
            Check.Equal("7", sheet.Text("B4"), "第 3 行数值不对");
            Check.Equal("合计", sheet.Text("A5"), "合计行位置不对");
            Check.Equal("15", sheet.Text("B5"), "合计行没有填充");

            Check.Equal((double?)36D, sheet.Row(3).Height, "复制行没有保留行高");
            Check.Equal((uint?)1U, sheet.Cell("A4").StyleIndex, "复制行没有保留样式");

            for (var i = 1; i <= 5; i++)
            {
                Check.Equal((uint)i, sheet.Rows[i - 1].RowIndex, "RowIndex 不连续，Excel 会修复文件");
            }

            Check.NotContains(sheet.AllText(), "{{", "残留了模板标签");
        }

        public static void KeepsTwoListsIndependent()
        {
            var template = XlsxBuilder.Build(s => s
                .Row(1).Text("A1", "{{First.Name}}")
                .Row(2).Text("A2", "静态行")
                .Row(3).Text("A3", "{{Second.Name}}"));

            var data = new Dictionary<string, object>
            {
                {
                    "First", new List<object>
                    {
                        new Dictionary<string, object> { { "Name", "一甲" } },
                        new Dictionary<string, object> { { "Name", "一乙" } }
                    }
                },
                {
                    "Second", new List<object>
                    {
                        new Dictionary<string, object> { { "Name", "二甲" } },
                        new Dictionary<string, object> { { "Name", "二乙" } },
                        new Dictionary<string, object> { { "Name", "二丙" } }
                    }
                }
            };

            var output = ExcelTemplate.Render(template, data);
            var sheet = XlsxReader.Sheet(output, 0);

            Check.Equal(6, sheet.Rows.Count, "两个列表的行数不对");
            Check.Equal("一甲", sheet.Text("A1"), "第一个列表第 1 行不对");
            Check.Equal("一乙", sheet.Text("A2"), "第一个列表第 2 行不对");
            Check.Equal("静态行", sheet.Text("A3"), "中间的静态行被动了");
            Check.Equal("二甲", sheet.Text("A4"), "第二个列表第 1 行不对");
            Check.Equal("二丙", sheet.Text("A6"), "第二个列表第 3 行不对");

            for (var i = 1; i <= 6; i++)
            {
                Check.Equal((uint)i, sheet.Rows[i - 1].RowIndex, "RowIndex 不连续，Excel 会修复文件");
            }
        }

        public static void RemovesTemplateRowForEmptyList()
        {
            var template = XlsxBuilder.Build(s => s
                .Row(1).Text("A1", "名称")
                .Row(2).Text("A2", "{{Items.Name}}")
                .Row(3).Text("A3", "合计"));

            var output = ExcelTemplate.Render(template, new Dictionary<string, object>
            {
                { "Items", new List<object>() }
            });

            var sheet = XlsxReader.Sheet(output, 0);

            Check.Equal(2, sheet.Rows.Count, "空列表应该只留下表头和合计行");
            Check.Equal("名称", sheet.Text("A1"), "表头被动了");
            Check.Equal("合计", sheet.Text("A2"), "合计行没有顶上来");
        }
    }

    internal static class SheetTests
    {
        public static void FillsEveryWorksheet()
        {
            var template = XlsxBuilder.Build(
                s => s.Row(1).Text("A1", "{{Title}}"),
                s => s.Row(1).Text("A1", "{{Title}} / {{User.Name}}")
                    .Row(2).Text("A2", "{{Items.Name}}"));

            var output = ExcelTemplate.Render(template, new Dictionary<string, object>
            {
                { "Title", "多表" },
                { "User", new Dictionary<string, object> { { "Name", "王五" } } },
                {
                    "Items", new List<object>
                    {
                        new Dictionary<string, object> { { "Name", "甲" } },
                        new Dictionary<string, object> { { "Name", "乙" } }
                    }
                }
            });

            var sheets = XlsxReader.Read(output);
            Check.Equal(2, sheets.Count, "工作表数量不对");
            Check.Equal("多表", sheets[0].Text("A1"), "第 1 个工作表没有处理");
            Check.Equal("多表 / 王五", sheets[1].Text("A1"), "第 2 个工作表没有处理");
            Check.Equal("乙", sheets[1].Text("A3"), "第 2 个工作表的行循环没有生效");
        }
    }

    internal static class MergeTests
    {
        public static void KeepsMergedCellsAligned()
        {
            // 标题行合并、模板行整行合并、下方合计行合并。
            var template = XlsxBuilder.Build(s => s
                .Row(1).Text("A1", "清单").Merge("A1:C1")
                .Row(2).Text("A2", "{{Items.Name}}").Merge("A2:C2")
                .Row(3).Text("A3", "小计").Merge("A3:C3"));

            var items = new List<object>
            {
                new Dictionary<string, object> { { "Name", "甲" } },
                new Dictionary<string, object> { { "Name", "乙" } },
                new Dictionary<string, object> { { "Name", "丙" } }
            };

            var output = ExcelTemplate.Render(template, new Dictionary<string, object> { { "Items", items } });
            var sheet = XlsxReader.Sheet(output, 0);

            Check.Equal(5, sheet.Rows.Count, "行数不对");
            Check.Equal("甲", sheet.Text("A2"), "第 1 行不对");
            Check.Equal("丙", sheet.Text("A4"), "第 3 行不对");
            Check.Equal("小计", sheet.Text("A5"), "合计行没有下移");

            Check.Equal(5, sheet.Merges.Count, "合并区域数量不对");
            Check.Equal("A1:C1", sheet.Merges[0], "标题行的合并被破坏");
            Check.Equal("A2:C2", sheet.Merges[1], "模板行第 1 份合并没有生成");
            Check.Equal("A3:C3", sheet.Merges[2], "模板行第 2 份合并没有生成");
            Check.Equal("A4:C4", sheet.Merges[3], "模板行第 3 份合并没有生成");
            Check.Equal("A5:C5", sheet.Merges[4], "合计行的合并没有平移");
        }

        public static void DropsMergeWhenTemplateRowIsRemoved()
        {
            var template = XlsxBuilder.Build(s => s
                .Row(1).Text("A1", "清单").Merge("A1:C1")
                .Row(2).Text("A2", "{{Items.Name}}").Merge("A2:C2")
                .Row(3).Text("A3", "小计").Merge("A3:C3"));

            var output = ExcelTemplate.Render(template, new Dictionary<string, object>
            {
                { "Items", new List<object>() }
            });

            var sheet = XlsxReader.Sheet(output, 0);

            Check.Equal(2, sheet.Rows.Count, "空列表应该删掉模板行");
            Check.Equal("小计", sheet.Text("A2"), "合计行没有上移");
            Check.Equal(2, sheet.Merges.Count, "被删掉的模板行不应该留下合并区域");
            Check.Equal("A1:C1", sheet.Merges[0], "标题行的合并被破坏");
            Check.Equal("A2:C2", sheet.Merges[1], "合计行的合并没有上移");
        }
    }

    internal static class ValidityTests
    {
        public static void OutputPassesOpenXmlValidation()
        {
            var template = XlsxBuilder.Build(
                s => s.Row(1).Text("A1", "标题").Merge("A1:C1")
                    .Row(2).Text("A2", "{{Items.Name}}").Text("B2", "{{Items.Qty:N0}}").Merge("A2:C2")
                    .Row(3).Text("A3", "{{User.Name}}"),
                s => s.Row(1).Text("A1", "{{Title}}"));

            var output = ExcelTemplate.Render(template, new Dictionary<string, object>
            {
                { "Title", "校验" },
                { "User", new Dictionary<string, object> { { "Name", "张三" } } },
                {
                    "Items", new List<object>
                    {
                        new Dictionary<string, object> { { "Name", "甲" }, { "Qty", 12.6m } },
                        new Dictionary<string, object> { { "Name", "乙" }, { "Qty", 3m } }
                    }
                }
            });

            using (var stream = new MemoryStream(output))
            using (var document = DocumentFormat.OpenXml.Packaging.SpreadsheetDocument.Open(stream, false))
            {
                var validator = new DocumentFormat.OpenXml.Validation.OpenXmlValidator(
                    DocumentFormat.OpenXml.FileFormatVersions.Office2010);
                var errors = validator.Validate(document).ToList();

                Check.True(errors.Count == 0, "输出没通过 OpenXML 校验：" + string.Join("；",
                    errors.Take(3).Select(e => e.Description + " @" + e.Path.XPath).ToArray()));
            }
        }
    }

    internal static class FileTests
    {
        public static void SavesToFile()
        {
            var templatePath = Path.Combine(Path.GetTempPath(), "xexcel-template-" + Guid.NewGuid().ToString("N") + ".xlsx");
            var outputPath = Path.Combine(Path.GetTempPath(), "xexcel-output-" + Guid.NewGuid().ToString("N") + ".xlsx");

            try
            {
                File.WriteAllBytes(templatePath, XlsxBuilder.Build(s => s
                    .Row(1).Text("A1", "{{Title}}")
                    .Row(2).Text("A2", "{{Items.Name}}")));

                ExcelTemplate.SaveAsByTemplate(outputPath, templatePath, new
                {
                    Title = "文件输出",
                    Items = new List<object>
                    {
                        new { Name = "甲" },
                        new { Name = "乙" }
                    }
                });

                Check.True(File.Exists(outputPath), "输出文件不存在");

                var sheet = XlsxReader.Sheet(File.ReadAllBytes(outputPath), 0);
                Check.Equal("文件输出", sheet.Text("A1"), "写文件后标题不对");
                Check.Equal("乙", sheet.Text("A3"), "写文件后行循环不对");
            }
            finally
            {
                if (File.Exists(templatePath)) File.Delete(templatePath);
                if (File.Exists(outputPath)) File.Delete(outputPath);
            }
        }
    }
}
