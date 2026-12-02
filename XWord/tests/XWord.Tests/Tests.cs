using System;
using System.Collections.Generic;
using System.IO;
using XAll.XWord;

namespace XWord.Tests
{
    internal static class TextTests
    {
        public static void FillsAcrossRunsAndNestedKeys()
        {
            var template = DocxBuilder.Build(body =>
            {
                // Word 常把一个标签拆到多个 run 里，这里故意拆开
                DocxBuilder.Paragraph(body, "{{Ti", "tle}}");
                DocxBuilder.Paragraph(body, "{{User.Name}}");
                DocxBuilder.Paragraph(body, "{{Amount:N2}}");
                DocxBuilder.Paragraph(body, "{{Date:yyyy/MM/dd}}");
            });

            var data = new Dictionary<string, object>
            {
                { "Title", "季度报告" },
                { "User", new Dictionary<string, object> { { "Name", "张三" } } },
                { "Amount", 1234.5m },
                { "Date", new DateTime(2026, 12, 2) }
            };

            var output = WordTemplate.Render(template, data);
            var text = DocxReader.BodyText(output);

            Check.Contains(text, "季度报告", "跨 run 的标签没有拼回来");
            Check.Contains(text, "张三", "嵌套键没有解析");
            Check.Contains(text, "1,234.50", "数字格式没有生效");
            Check.Contains(text, "2026/12/02", "日期格式没有生效");
            Check.NotContains(text, "{{", "残留了未替换的标签");
        }

        public static void KeepsFormattingAndSpaces()
        {
            var template = DocxBuilder.Build(body =>
            {
                DocxBuilder.BoldParagraph(body, "合计：", "{{Total}}", " 元");
                DocxBuilder.Paragraph(body, "{{Name}}");
            });

            var output = WordTemplate.Render(template, new Dictionary<string, object>
            {
                { "Total", 1024 },
                { "Name", " 张三 " }
            });

            var paragraphs = DocxReader.BodyParagraphs(output);
            Check.Equal("合计：1024 元", paragraphs[0], "标签外的文字被破坏");
            Check.True(DocxReader.FirstRunBold(output, 0), "标签外的加粗格式丢了");
            Check.Equal(" 张三 ", paragraphs[1], "首尾空格没有保留");
            Check.True(DocxReader.TextSpaceValues(output).Contains("preserve"), "缺少 xml:space=\"preserve\"");
        }

        public static void AcceptsPocoAndAnonymous()
        {
            var template = DocxBuilder.Build(body =>
            {
                DocxBuilder.Paragraph(body, "{{Title}} / {{Count}}");
                DocxBuilder.Paragraph(body, "{{User.Name}}");
            });

            var data = new
            {
                Title = "POCO",
                Count = 3,
                User = new PocoUser { Name = "李四" }
            };

            var output = WordTemplate.Render(template, data);
            var text = DocxReader.BodyText(output);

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
            var template = DocxBuilder.Build(body => DocxBuilder.Table(body,
                new[] { "名称", "数量" },
                new[] { "{{Items.Name}}", "{{Items.Qty}}" }));

            var items = new List<object>
            {
                new Dictionary<string, object> { { "Name", "苹果" }, { "Qty", 3 } },
                new Dictionary<string, object> { { "Name", "香蕉" }, { "Qty", 5 } },
                new Dictionary<string, object> { { "Name", "橙子" }, { "Qty", 7 } }
            };

            var output = WordTemplate.Render(template, new Dictionary<string, object> { { "Items", items } });
            var rows = DocxReader.TableCells(output, 0);

            Check.Equal(4, rows.Count, "表格行数不对（表头 + 3 行数据）");
            Check.Equal("苹果", rows[1][0], "第 1 行名称不对");
            Check.Equal("5", rows[2][1], "第 2 行数量不对");
            Check.Equal("橙子", rows[3][0], "第 3 行名称不对");
            Check.NotContains(string.Join("|", rows[3]), "{{", "残留模板标签");

            var shading = DocxReader.TableShading(output, 0);
            Check.Equal("D9D9D9", shading[1], "克隆行丢了单元格底纹");
            Check.Equal("D9D9D9", shading[3], "克隆行丢了单元格底纹");
        }

        public static void RemovesTemplateRowForEmptyList()
        {
            var template = DocxBuilder.Build(body => DocxBuilder.Table(body,
                new[] { "名称", "数量" },
                new[] { "{{Items.Name}}", "{{Items.Qty}}" }));

            var output = WordTemplate.Render(template, new Dictionary<string, object>
            {
                { "Items", new List<object>() }
            });
            var rows = DocxReader.TableCells(output, 0);

            Check.Equal(1, rows.Count, "空列表应该只留下表头");
            Check.Equal(1, DocxReader.TableCount(output), "表格本身不应该被删掉");
        }

        public static void FillsPlainTableTags()
        {
            var template = DocxBuilder.Build(body => DocxBuilder.Table(body,
                new[] { "合计", "{{Total:N0}}" }));

            var output = WordTemplate.Render(template, new Dictionary<string, object> { { "Total", 12345 } });
            var rows = DocxReader.TableCells(output, 0);

            Check.Equal("12,345", rows[0][1], "表格里的普通标签没有填充");
        }
    }

    internal static class PictureTests
    {
        private static readonly byte[] Png = Convert.FromBase64String(
            "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==");

        public static void ReplacesTagWithPicture()
        {
            var template = DocxBuilder.Build(body =>
            {
                DocxBuilder.Paragraph(body, "{{Ph", "oto}}"); // 标签同样可能被拆开
                DocxBuilder.Paragraph(body, "后面的正文");
            });

            var output = WordTemplate.Render(template, new Dictionary<string, object>
            {
                { "Photo", new XWordPicture(Png) }
            });

            Check.Equal(1, DocxReader.DrawingCount(output), "没有生成 Inline Drawing");
            Check.NotContains(DocxReader.BodyText(output), "{{", "图片占位标签没有被移除");

            var images = DocxReader.Images(output);
            Check.Equal(1, images.Count, "图片部件数量不对");
            Check.Equal(Png.Length, images[0].Length, "图片字节长度不一致");
            Check.Equal(Png[0], images[0][0], "图片内容不一致");
        }
    }

    internal static class HeaderFooterTests
    {
        public static void FillsHeaderAndFooter()
        {
            var template = DocxBuilder.Build(
                body => DocxBuilder.Paragraph(body, "正文 {{Title}}"),
                header => DocxBuilder.Paragraph(header, "页眉：{{Company}}"),
                footer => DocxBuilder.Paragraph(footer, "第 {{Page}} 页"));

            var output = WordTemplate.Render(template, new Dictionary<string, object>
            {
                { "Title", "报告" },
                { "Company", "XALL" },
                { "Page", 3 }
            });

            Check.Contains(DocxReader.BodyText(output), "正文 报告", "正文没有填充");
            Check.Contains(DocxReader.HeaderText(output), "页眉：XALL", "页眉没有填充");
            Check.Contains(DocxReader.FooterText(output), "第 3 页", "页脚没有填充");
        }
    }

    internal static class FileTests
    {
        public static void SavesToFile()
        {
            var templatePath = Path.Combine(Path.GetTempPath(), "xword-template-" + Guid.NewGuid().ToString("N") + ".docx");
            var outputPath = Path.Combine(Path.GetTempPath(), "xword-output-" + Guid.NewGuid().ToString("N") + ".docx");

            try
            {
                File.WriteAllBytes(templatePath, DocxBuilder.Build(body => DocxBuilder.Paragraph(body, "{{Title}}")));

                WordTemplate.SaveAsByTemplate(outputPath, templatePath, new { Title = "文件输出" });

                Check.True(File.Exists(outputPath), "输出文件不存在");
                Check.Contains(DocxReader.BodyText(File.ReadAllBytes(outputPath)), "文件输出", "写文件的结果不对");
            }
            finally
            {
                if (File.Exists(templatePath)) File.Delete(templatePath);
                if (File.Exists(outputPath)) File.Delete(outputPath);
            }
        }
    }
}
