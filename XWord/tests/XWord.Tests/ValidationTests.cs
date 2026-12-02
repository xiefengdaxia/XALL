using System;
using System.Collections.Generic;
using System.IO;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using XAll.XWord;

namespace XWord.Tests
{
    internal static class ValidationTests
    {
        private static readonly byte[] Png = Convert.FromBase64String(
            "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==");

        /// <summary>渲染结果必须能通过 Open XML SDK 的 schema 校验（否则 Word 可能报“内容有问题”）。</summary>
        public static void RendersValidDocument()
        {
            var template = DocxBuilder.Build(
                body =>
                {
                    DocxBuilder.Paragraph(body, "{{Ti", "tle}}");
                    DocxBuilder.Table(body, new[] { "名称", "数量" }, new[] { "{{Items.Name}}", "{{Items.Qty}}" });
                    DocxBuilder.Paragraph(body, "{{Photo}}");
                },
                header => DocxBuilder.Paragraph(header, "页眉 {{Title}}"),
                footer => DocxBuilder.Paragraph(footer, "第 {{Page}} 页"));

            var data = new Dictionary<string, object>
            {
                { "Title", "校验" },
                { "Page", 1 },
                { "Photo", new XWordPicture(Png) },
                {
                    "Items", new List<object>
                    {
                        new Dictionary<string, object> { { "Name", "苹果" }, { "Qty", 1 } },
                        new Dictionary<string, object> { { "Name", "香蕉" }, { "Qty", 2 } }
                    }
                }
            };

            var output = WordTemplate.Render(template, data);

            using (var stream = new MemoryStream(output))
            using (var document = WordprocessingDocument.Open(stream, false))
            {
                var validator = new OpenXmlValidator(FileFormatVersions.Office2019);
                var errors = new List<ValidationErrorInfo>(validator.Validate(document));

                if (errors.Count > 0)
                {
                    var first = errors[0];
                    throw new Exception("校验失败 " + errors.Count + " 处，例如：" +
                        first.Part.Uri + " / " + first.Path + " / " + first.Description);
                }
            }
        }
    }
}
