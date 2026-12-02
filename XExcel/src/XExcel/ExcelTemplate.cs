using System;
using System.Collections.Generic;
using System.IO;
using DocumentFormat.OpenXml.Packaging;

namespace XAll.XExcel
{
    /// <summary>
    /// XExcel 入口：读 xlsx 模板，按数据填充，输出新的 xlsx。
    /// 不依赖 Office / COM，跨平台。
    /// </summary>
    public static class ExcelTemplate
    {
        public static byte[] Render(byte[] template, object data)
        {
            return Render(template, ValueResolver.ToDictionary(data));
        }

        /// <summary>
        /// 渲染模板。data 可以是 IDictionary&lt;string,object&gt;、匿名对象或 POCO。
        /// </summary>
        public static byte[] Render(byte[] template, IDictionary<string, object> data)
        {
            if (template == null) throw new ArgumentNullException("template");
            if (template.Length == 0) throw new ArgumentException("模板为空。", "template");

            var resolver = new ValueResolver(data);

            using (var stream = new MemoryStream())
            {
                stream.Write(template, 0, template.Length);
                stream.Position = 0;

                using (var document = SpreadsheetDocument.Open(stream, true))
                {
                    var workbookPart = document.WorkbookPart;
                    if (workbookPart == null)
                        throw new InvalidOperationException("不是有效的 xlsx：缺少 workbook part。");

                    var sharedStrings = SharedStringLookup.Create(workbookPart);

                    SheetRenderer.RenderAll(workbookPart, resolver, sharedStrings);
                    SharedStringCleaner.Clean(workbookPart, resolver);
                }

                return stream.ToArray();
            }
        }

        public static void SaveAsByTemplate(string outputPath, string templatePath, object data)
        {
            if (string.IsNullOrEmpty(outputPath)) throw new ArgumentNullException("outputPath");
            if (string.IsNullOrEmpty(templatePath)) throw new ArgumentNullException("templatePath");

            var bytes = File.ReadAllBytes(templatePath);
            var result = Render(bytes, data);
            File.WriteAllBytes(outputPath, result);
        }
    }
}
