using System;
using System.Collections.Generic;
using System.IO;
using XAll.XWord;

namespace XWord.Tests
{
    internal static class ConditionTests
    {
        public static void InlineIfElse()
        {
            var template = DocxBuilder.Build(body =>
            {
                DocxBuilder.Paragraph(body, "客户：{{if VIP}}VIP 客户{{else}}普通客户{{endif}}");
                DocxBuilder.Paragraph(body, "等级：{{if Amount >= 1000}}A{{elseif Amount >= 500}}B{{else}}C{{endif}}");
            });

            var vip = WordTemplate.Render(template, new Dictionary<string, object>
            {
                { "VIP", true },
                { "Amount", 1200 }
            });
            var normal = WordTemplate.Render(template, new Dictionary<string, object>
            {
                { "VIP", false },
                { "Amount", 600 }
            });
            var low = WordTemplate.Render(template, new Dictionary<string, object>
            {
                { "VIP", false },
                { "Amount", 100 }
            });

            Check.Contains(DocxReader.BodyText(vip), "VIP 客户", "true 分支没有输出");
            Check.NotContains(DocxReader.BodyText(vip), "普通客户", "else 分支不该出现");
            Check.Contains(DocxReader.BodyText(vip), "等级：A", ">= 比较失败");
            Check.Contains(DocxReader.BodyText(normal), "普通客户", "else 分支没有输出");
            Check.Contains(DocxReader.BodyText(normal), "等级：B", "elseif 分支没有输出");
            Check.Contains(DocxReader.BodyText(low), "等级：C", "else 分支没有输出");
            Check.NotContains(DocxReader.BodyText(vip), "{{", "残留了条件标记");
            Check.NotContains(DocxReader.BodyText(vip), "endif", "残留了条件标记");
        }

        public static void BlockIfAcrossParagraphs()
        {
            var template = DocxBuilder.Build(body =>
            {
                DocxBuilder.Paragraph(body, "结论");
                DocxBuilder.Paragraph(body, "@if(Amount > 1000)");
                DocxBuilder.Paragraph(body, "本季度为大额订单。");
                DocxBuilder.Paragraph(body, "@elseif(Amount > 500)");
                DocxBuilder.Paragraph(body, "本季度为中等订单。");
                DocxBuilder.Paragraph(body, "@else");
                DocxBuilder.Paragraph(body, "本季度为小额订单。");
                DocxBuilder.Paragraph(body, "@endif");
                DocxBuilder.Paragraph(body, "报告结束");
            });

            var big = WordTemplate.Render(template, new { Amount = 1500 });
            var small = WordTemplate.Render(template, new { Amount = 100 });

            Check.Contains(DocxReader.BodyText(big), "大额订单", "大额分支没有输出");
            Check.NotContains(DocxReader.BodyText(big), "小额订单", "不该保留其他分支");
            Check.Contains(DocxReader.BodyText(small), "小额订单", "小额分支没有输出");
            Check.NotContains(DocxReader.BodyText(small), "@if", "残留了块条件标记");
            Check.NotContains(DocxReader.BodyText(small), "@endif", "残留了块条件标记");
            Check.Contains(DocxReader.BodyText(small), "报告结束", "条件块之后的段落被误删");
        }

        public static void ConditionInsideTableRowUsesRowScope()
        {
            var template = DocxBuilder.Build(body => DocxBuilder.Table(body,
                new[] { "区域", "数量", "级别" },
                new[] { "{{Items.Name}}", "{{Items.Qty}}", "{{if Items.Qty > 100}}重点{{else}}一般{{endif}}" }));

            var items = new List<object>
            {
                new Dictionary<string, object> { { "Name", "华东" }, { "Qty", 120 } },
                new Dictionary<string, object> { { "Name", "华南" }, { "Qty", 98 } }
            };

            var output = WordTemplate.Render(template, new Dictionary<string, object> { { "Items", items } });
            var rows = DocxReader.TableCells(output, 0);

            Check.Equal(3, rows.Count, "表格行数不对");
            Check.Equal("重点", rows[1][2], "行作用域条件（第一行）失败");
            Check.Equal("一般", rows[2][2], "行作用域条件（第二行）失败");
        }
    }

    internal static class ListTests
    {
        public static void RepeatsParagraphForScalarList()
        {
            var template = DocxBuilder.Build(body =>
            {
                DocxBuilder.Paragraph(body, "清单：");
                DocxBuilder.Paragraph(body, "{{Tags}}");
            });

            var output = WordTemplate.Render(template, new Dictionary<string, object>
            {
                { "Tags", new[] { "甲", "乙", "丙" } }
            });

            var paragraphs = DocxReader.BodyParagraphs(output);
            Check.Equal("清单：", paragraphs[0], "前面的段落被动了");
            Check.Equal("甲", paragraphs[1], "第 1 个元素没有展开");
            Check.Equal("丙", paragraphs[3], "第 3 个元素没有展开");
            Check.Equal(4, paragraphs.Count, "段落数量不对");
        }

        public static void RepeatsTableRowForScalarList()
        {
            var template = DocxBuilder.Build(body => DocxBuilder.Table(body,
                new[] { "编号" },
                new[] { "{{Codes}}" }));

            var output = WordTemplate.Render(template, new Dictionary<string, object>
            {
                { "Codes", new[] { "A-01", "A-02" } }
            });

            var rows = DocxReader.TableCells(output, 0);
            Check.Equal(3, rows.Count, "标量列表没有展开成多行");
            Check.Equal("A-01", rows[1][0], "第 1 行不对");
            Check.Equal("A-02", rows[2][0], "第 2 行不对");
        }

        public static void SupportsNestedListPath()
        {
            var template = DocxBuilder.Build(body => DocxBuilder.Table(body,
                new[] { "名称", "数量" },
                new[] { "{{Order.Items.Name}}", "{{Order.Items.Qty}}" }));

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

            var output = WordTemplate.Render(template, data);
            var rows = DocxReader.TableCells(output, 0);

            Check.Equal(3, rows.Count, "嵌套列表没有展开");
            Check.Equal("苹果", rows[1][0], "嵌套列表第 1 行不对");
            Check.Equal("5", rows[2][1], "嵌套列表第 2 行不对");
        }
    }

    internal static class RobustnessTests
    {
        public static void NullListBehavesLikeEmptyList()
        {
            var template = DocxBuilder.Build(body => DocxBuilder.Table(body,
                new[] { "名称", "数量" },
                new[] { "{{Items.Name}}", "{{Items.Qty}}" }));

            var withNull = WordTemplate.Render(template, new Dictionary<string, object> { { "Items", null } });
            var withEmpty = WordTemplate.Render(template, new Dictionary<string, object>
            {
                { "Items", new List<object>() }
            });

            Check.Equal(1, DocxReader.TableCells(withNull, 0).Count, "null 集合应该删掉模板行");
            Check.Equal(1, DocxReader.TableCells(withEmpty, 0).Count, "空集合应该删掉模板行");
        }

        public static void ThrowsOnMissingKeyWhenAsked()
        {
            var template = DocxBuilder.Build(body => DocxBuilder.Paragraph(body, "标题：{{Title}}"));

            var thrown = false;
            try
            {
                WordTemplate.Render(template, new Dictionary<string, object>(), new RenderOptions { ThrowOnMissingKey = true });
            }
            catch (TemplateKeyMissingException ex)
            {
                thrown = true;
                Check.Equal("Title", ex.Key, "异常里的 Key 不对");
            }

            Check.True(thrown, "ThrowOnMissingKey 没有抛异常");

            // 默认仍然按空串处理。
            var output = WordTemplate.Render(template, new Dictionary<string, object>());
            Check.Equal("标题：", DocxReader.BodyText(output), "默认行为变了");
        }

        public static void NonScalarValueThrowsInsteadOfTypeName()
        {
            var template = DocxBuilder.Build(body => DocxBuilder.Paragraph(body, "{{Blob}}"));

            var thrown = false;
            try
            {
                WordTemplate.Render(template, new Dictionary<string, object> { { "Blob", new byte[] { 1, 2, 3 } } });
            }
            catch (TemplateValueNotSupportedException ex)
            {
                thrown = true;
                Check.Equal("Blob", ex.Key, "异常里的 Key 不对");
            }

            Check.True(thrown, "非标量值没有报错，而是输出了类型名");
        }
    }

    internal static class RichTextTests
    {
        private static readonly byte[] Png = Convert.FromBase64String(
            "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==");

        public static void TableRowImages()
        {
            var template = DocxBuilder.Build(body => DocxBuilder.Table(body,
                new[] { "商品", "图片" },
                new[] { "{{Items.Name}}", "{{Items.Photo}}" }));

            var items = new List<object>
            {
                new Dictionary<string, object> { { "Name", "A" }, { "Photo", new XWordPicture(Png) } },
                new Dictionary<string, object> { { "Name", "B" }, { "Photo", new XWordPicture(Png) } }
            };

            var output = WordTemplate.Render(template, new Dictionary<string, object> { { "Items", items } });

            Check.Equal(2, DocxReader.DrawingCount(output), "逐行图片数量不对");
            Check.Equal(2, DocxReader.Images(output).Count, "图片部件数量不对");
            Check.NotContains(DocxReader.BodyText(output), "XWordPicture", "图片变成了类型名");
            Check.NotContains(DocxReader.BodyText(output), "{{", "残留了图片标签");
        }

        public static void FloatingPicture()
        {
            var template = DocxBuilder.Build(body => DocxBuilder.Paragraph(body, "{{Logo}}"));

            var output = WordTemplate.Render(template, new Dictionary<string, object>
            {
                { "Logo", new XWordPicture(Png) { IsFloating = true } }
            });

            Check.Equal(1, DocxReader.AnchorCount(output), "没有生成浮动图片");
        }

        public static void ColorTextInsideTableCell()
        {
            var template = DocxBuilder.Build(body => DocxBuilder.Table(body,
                new[] { "结论", "{{Stamp}}" }));

            var output = WordTemplate.Render(template, new Dictionary<string, object>
            {
                { "Stamp", new XWordColorText("已验收", "#2E7D32", "#E8F5E9") }
            });

            var rows = DocxReader.TableCells(output, 0);
            Check.Equal("已验收", rows[0][1], "表格单元格里的彩色文字没有生效");
            Check.True(DocxReader.ColorValues(output).Contains("2E7D32"), "字体颜色没有写入");
            Check.NotContains(rows[0][1], "XWordColorText", "输出了类型名");
        }

        public static void ColorTextAndHyperlink()        {
            var template = DocxBuilder.Build(body =>
            {
                DocxBuilder.Paragraph(body, "{{Name}}");
                DocxBuilder.Paragraph(body, "{{Site}}");
            });

            var output = WordTemplate.Render(template, new Dictionary<string, object>
            {
                { "Name", new XWordColorText("张三", "#EB70AB", "#A56ABE") },
                { "Site", new XWordHyperLink("官网", "https://example.com") }
            });

            Check.True(DocxReader.ColorValues(output).Contains("EB70AB"), "字体颜色没有写入");
            Check.True(DocxReader.ShadingFills(output).Contains("A56ABE"), "高亮底色没有写入");
            Check.Equal(1, DocxReader.HyperlinkCount(output), "没有生成超链接");
            Check.True(DocxReader.HyperlinkTargets(output).Exists(t => t.Contains("example.com")), "超链接地址不对");
        }
    }

    internal static class StreamTests
    {
        public static void RendersFromAndToStreams()
        {
            var template = DocxBuilder.Build(body => DocxBuilder.Paragraph(body, "{{Title}}"));
            var expected = WordTemplate.Render(template, new { Title = "流" });

            using (var input = new MemoryStream(template))
            using (var output = new MemoryStream())
            {
                WordTemplate.Render(input, output, new { Title = "流" });

                Check.True(input.CanRead, "输入流被关闭了");
                Check.True(Same(expected, output.ToArray()), "流输出与 byte[] 输出不一致");
            }

            using (var input = new MemoryStream(template))
            {
                var bytes = WordTemplate.Render(input, new { Title = "流" });
                Check.True(Same(expected, bytes), "Stream 重载结果不一致");
            }
        }

        private static bool Same(byte[] a, byte[] b)
        {
            if (a.Length != b.Length) return false;
            for (var i = 0; i < a.Length; i++) if (a[i] != b[i]) return false;
            return true;
        }
    }
}
