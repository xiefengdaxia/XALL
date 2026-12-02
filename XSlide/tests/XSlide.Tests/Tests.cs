using System;
using System.Collections.Generic;
using System.IO;
using XAll.XSlide;

namespace XSlide.Tests
{
    internal static class TextTests
    {
        public static void FillsAcrossRunsAndNestedKeys()
        {
            var template = PptxBuilder.Build(tree =>
            {
                PptxBuilder.Text(tree, 2, "{{Ti", "tle}}");
                PptxBuilder.Text(tree, 3, "{{User.Name}}");
                PptxBuilder.Text(tree, 4, "{{Amount:N2}}");
                PptxBuilder.Text(tree, 5, "{{Date:yyyy/MM/dd}}");
            });

            var data = new Dictionary<string, object>
            {
                { "Title", "季度报告" },
                { "User", new Dictionary<string, object> { { "Name", "张三" } } },
                { "Amount", 1234.5m },
                { "Date", new DateTime(2026, 12, 2) }
            };

            var output = SlideTemplate.Render(template, data);
            var text = PptxReader.SlideText(output, 0);

            Check.Contains(text, "季度报告", "跨 run 的标签没有拼回来");
            Check.Contains(text, "张三", "嵌套键没有解析");
            Check.Contains(text, "1,234.50", "数字格式没有生效");
            Check.Contains(text, "2026/12/02", "日期格式没有生效");
            Check.NotContains(text, "{{", "残留了未替换的标签");
        }

        public static void AcceptsPocoAndAnonymous()
        {
            var template = PptxBuilder.Build(tree =>
            {
                PptxBuilder.Text(tree, 2, "{{Title}} / {{Count}}");
                PptxBuilder.Text(tree, 3, "{{User.Name}}");
            });

            var data = new
            {
                Title = "POCO",
                Count = 3,
                User = new PocoUser { Name = "李四" }
            };

            var output = SlideTemplate.Render(template, data);
            var text = PptxReader.SlideText(output, 0);

            Check.Contains(text, "POCO", "匿名对象未生效");
            Check.Contains(text, "3", "匿名对象数字未生效");
            Check.Contains(text, "李四", "POCO 属性未生效");
        }

        private sealed class PocoUser
        {
            public string Name { get; set; }
        }
    }

    internal static class TableTests
    {
        public static void RepeatsRows()
        {
            var template = PptxBuilder.Build(tree => PptxBuilder.Table(tree, 2,
                new[] { "名称", "数量" },
                new[] { "{{Items.Name}}", "{{Items.Qty}}" }));

            var items = new List<object>
            {
                new Dictionary<string, object> { { "Name", "苹果" }, { "Qty", 3 } },
                new Dictionary<string, object> { { "Name", "香蕉" }, { "Qty", 5 } },
                new Dictionary<string, object> { { "Name", "橙子" }, { "Qty", 7 } }
            };

            var output = SlideTemplate.Render(template, new Dictionary<string, object> { { "Items", items } });
            var rows = PptxReader.TableCells(output, 0);

            Check.Equal(4, rows.Count, "表格行数不对（表头 + 3 行数据）");
            Check.Equal("苹果", rows[1][0], "第 1 行名称不对");
            Check.Equal("5", rows[2][1], "第 2 行数量不对");
            Check.Equal("橙子", rows[3][0], "第 3 行名称不对");
            Check.NotContains(string.Join("|", rows[3]), "{{", "残留模板标签");
        }

        public static void RemovesTemplateRowForEmptyList()
        {
            var template = PptxBuilder.Build(tree => PptxBuilder.Table(tree, 2,
                new[] { "名称", "数量" },
                new[] { "{{Items.Name}}", "{{Items.Qty}}" }));

            var output = SlideTemplate.Render(template, new Dictionary<string, object>
            {
                { "Items", new List<object>() }
            });
            var rows = PptxReader.TableCells(output, 0);

            Check.Equal(1, rows.Count, "空列表应该只留下表头");
        }
    }

    internal static class PictureTests
    {
        private static readonly byte[] Png = Convert.FromBase64String(
            "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==");

        public static void ReplacesTextBoxWithPicture()
        {
            var template = PptxBuilder.Build(tree => PptxBuilder.Text(tree, 2, "{{Photo}}"));

            var output = SlideTemplate.Render(template, new Dictionary<string, object>
            {
                { "Photo", new XSlidePicture(Png) }
            });

            Check.Equal(1, PptxReader.PictureCount(output, 0), "没有生成图片形状");
            Check.Equal(0, PptxReader.ShapeCount(output, 0), "占位文本形状没有被移除");

            var images = PptxReader.Images(output, 0);
            Check.Equal(1, images.Count, "图片部件数量不对");
            Check.Equal(Png.Length, images[0].Length, "图片字节长度不一致");
            Check.Equal(Png[0], images[0][0], "图片内容不一致");
        }
    }

    internal static class SlideTests
    {
        public static void RepeatsSlide()
        {
            var template = PptxBuilder.Build(
                tree => PptxBuilder.Text(tree, 2, "封面 {{Title}}"),
                tree => PptxBuilder.Text(tree, 2, "{{item.Name}} / {{item.Qty}}"));

            var items = new List<object>
            {
                new Dictionary<string, object> { { "Name", "一月" }, { "Qty", 10 } },
                new Dictionary<string, object> { { "Name", "二月" }, { "Qty", 20 } },
                new Dictionary<string, object> { { "Name", "三月" }, { "Qty", 30 } }
            };

            var output = SlideTemplate.Render(
                template,
                new Dictionary<string, object> { { "Title", "年报" }, { "items", items } },
                new SlideRenderOptions { RepeatSlideIndex = 2, RepeatKey = "items" });

            Check.Equal(4, PptxReader.SlideCount(output), "复制后的页数不对（1 封面 + 3 数据页）");
            Check.Contains(PptxReader.SlideText(output, 0), "年报", "封面没有被填充");
            Check.Contains(PptxReader.SlideText(output, 1), "一月", "第 1 个复制页没有被填充");
            Check.Contains(PptxReader.SlideText(output, 3), "三月", "第 3 个复制页没有被填充");
            Check.NotContains(PptxReader.SlideText(output, 3), "{{", "复制页里残留标签");
        }
    }

    internal static class FileTests
    {
        public static void SavesToFile()
        {
            var templatePath = Path.Combine(Path.GetTempPath(), "xslide-template-" + Guid.NewGuid().ToString("N") + ".pptx");
            var outputPath = Path.Combine(Path.GetTempPath(), "xslide-output-" + Guid.NewGuid().ToString("N") + ".pptx");

            try
            {
                File.WriteAllBytes(templatePath, PptxBuilder.Build(tree => PptxBuilder.Text(tree, 2, "{{Title}}")));

                SlideTemplate.SaveAsByTemplate(outputPath, templatePath, new { Title = "文件输出" });

                Check.True(File.Exists(outputPath), "输出文件不存在");
                var text = PptxReader.SlideText(File.ReadAllBytes(outputPath), 0);
                Check.Contains(text, "文件输出", "写文件的结果不对");
            }
            finally
            {
                if (File.Exists(templatePath)) File.Delete(templatePath);
                if (File.Exists(outputPath)) File.Delete(outputPath);
            }
        }
    }

    internal static class PaginationTests
    {
        private static List<object> Items(int count)
        {
            var list = new List<object>();
            for (var i = 1; i <= count; i++)
            {
                list.Add(new Dictionary<string, object> { { "Name", "N" + i }, { "Qty", i } });
            }
            return list;
        }

        private static byte[] Template()
        {
            return PptxBuilder.Build(
                tree => PptxBuilder.Text(tree, 2, "封面"),
                tree => PptxBuilder.Table(tree, 2,
                    new[] { "名称", "数量" },
                    new[] { "{{Items.Name}}", "{{Items.Qty}}" }));
        }

        public static void SplitsRowsAcrossSlides()
        {
            var output = SlideTemplate.Render(
                Template(),
                new Dictionary<string, object> { { "Items", Items(7) } },
                new SlideRenderOptions { RowsPerSlide = 3 });

            Check.Equal(4, PptxReader.SlideCount(output), "页数不对（封面 + 3 页数据）");
            Check.Equal(4, PptxReader.TableCells(output, 1).Count, "第 1 页应为表头 + 3 行");
            Check.Equal(4, PptxReader.TableCells(output, 2).Count, "第 2 页应为表头 + 3 行");
            Check.Equal(2, PptxReader.TableCells(output, 3).Count, "第 3 页应为表头 + 1 行");
            Check.Equal("N7", PptxReader.TableCells(output, 3)[1][0], "最后一页数据不对");
        }

        public static void RepeatsHeaderOnEveryPage()
        {
            var output = SlideTemplate.Render(
                Template(),
                new Dictionary<string, object> { { "Items", Items(5) } },
                new SlideRenderOptions { RowsPerSlide = 2 });

            Check.Equal(4, PptxReader.SlideCount(output), "页数不对（封面 + 3 页）");
            Check.Equal("名称", PptxReader.TableCells(output, 1)[0][0], "第 1 页表头丢了");
            Check.Equal("名称", PptxReader.TableCells(output, 2)[0][0], "第 2 页表头丢了");
            Check.Equal("名称", PptxReader.TableCells(output, 3)[0][0], "第 3 页表头丢了");
        }

        public static void InsertsPagesInPlace()
        {
            var template = PptxBuilder.Build(
                tree => PptxBuilder.Text(tree, 2, "前"),
                tree => PptxBuilder.Table(tree, 2,
                    new[] { "名称", "数量" },
                    new[] { "{{Items.Name}}", "{{Items.Qty}}" }),
                tree => PptxBuilder.Text(tree, 2, "后"));

            var output = SlideTemplate.Render(
                template,
                new Dictionary<string, object> { { "Items", Items(4) } },
                new SlideRenderOptions { RowsPerSlide = 3 });

            Check.Equal(4, PptxReader.SlideCount(output), "页数不对（前 + 2 页 + 后）");
            Check.Contains(PptxReader.SlideText(output, 0), "前", "首页顺序不对");
            Check.Contains(PptxReader.SlideText(output, 3), "后", "尾页顺序不对");
            Check.Equal("N4", PptxReader.TableCells(output, 2)[1][0], "第二页数据不对");
        }

        public static void ExactMultipleHasNoEmptyPage()
        {
            var output = SlideTemplate.Render(
                Template(),
                new Dictionary<string, object> { { "Items", Items(6) } },
                new SlideRenderOptions { RowsPerSlide = 3 });

            Check.Equal(3, PptxReader.SlideCount(output), "6 条 / 每页 3 条应该正好 2 页数据");
            Check.Equal(4, PptxReader.TableCells(output, 2).Count, "最后一页应为表头 + 3 行");
            Check.Equal("N6", PptxReader.TableCells(output, 2)[3][0], "最后一页最后一行不对");
        }

        public static void FitsOnOnePageWhenBelowLimit()
        {
            var output = SlideTemplate.Render(
                Template(),
                new Dictionary<string, object> { { "Items", Items(2) } },
                new SlideRenderOptions { RowsPerSlide = 3 });

            Check.Equal(2, PptxReader.SlideCount(output), "装得下就不应该分页");
            Check.Equal(3, PptxReader.TableCells(output, 1).Count, "应为表头 + 2 行");
        }

        public static void EmptyListKeepsHeaderOnly()
        {
            var output = SlideTemplate.Render(
                Template(),
                new Dictionary<string, object> { { "Items", Items(0) } },
                new SlideRenderOptions { RowsPerSlide = 3 });

            Check.Equal(2, PptxReader.SlideCount(output), "空数据应保留一页");
            Check.Equal(1, PptxReader.TableCells(output, 1).Count, "空数据只应留下表头");
        }
    }
}
