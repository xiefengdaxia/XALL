using System;
using System.Collections.Generic;
using System.IO;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using W = DocumentFormat.OpenXml.Wordprocessing;

namespace XAll.XWord
{
    /// <summary>
    /// XWord 入口：读 docx 模板，按数据填充，输出新的 docx。
    /// 不依赖 Office / COM，可在服务端或 Linux 上跑。
    /// </summary>
    public static class WordTemplate
    {
        /// <summary>渲染模板。data 可以是 IDictionary&lt;string,object&gt;、匿名对象或 POCO。</summary>
        public static byte[] Render(byte[] template, object data)
        {
            return Render(template, ValueResolver.ToDictionary(data));
        }

        /// <summary>渲染模板。键名大小写不敏感，多级键写 {{User.Name}}。</summary>
        public static byte[] Render(byte[] template, IDictionary<string, object> data)
        {
            if (template == null) throw new ArgumentNullException("template");
            if (template.Length == 0) throw new ArgumentException("模板为空。", "template");

            var resolver = new ValueResolver(data);

            using (var stream = new MemoryStream())
            {
                stream.Write(template, 0, template.Length);
                stream.Position = 0;

                using (var document = WordprocessingDocument.Open(stream, true))
                {
                    var mainPart = document.MainDocumentPart;
                    if (mainPart == null || mainPart.Document == null)
                        throw new InvalidOperationException("不是有效的 docx：缺少 main document part。");

                    FillPart(mainPart, mainPart.Document, resolver);

                    // 页眉页脚是独立 part，要单独扫一遍。
                    foreach (var headerPart in mainPart.HeaderParts)
                    {
                        if (headerPart.Header != null) FillPart(headerPart, headerPart.Header, resolver);
                    }

                    foreach (var footerPart in mainPart.FooterParts)
                    {
                        if (footerPart.Footer != null) FillPart(footerPart, footerPart.Footer, resolver);
                    }
                }

                return stream.ToArray();
            }
        }

        /// <summary>读模板文件、渲染、写到输出文件。</summary>
        public static void SaveAsByTemplate(string outputPath, string templatePath, object data)
        {
            if (string.IsNullOrEmpty(outputPath)) throw new ArgumentNullException("outputPath");
            if (string.IsNullOrEmpty(templatePath)) throw new ArgumentNullException("templatePath");

            var result = Render(File.ReadAllBytes(templatePath), data);

            var directory = Path.GetDirectoryName(outputPath);
            if (!string.IsNullOrEmpty(directory) && !Directory.Exists(directory)) Directory.CreateDirectory(directory);

            File.WriteAllBytes(outputPath, result);
        }

        private static void FillPart(OpenXmlPart part, OpenXmlElement root, ValueResolver resolver)
        {
            // 顺序有讲究：先换图（占位文字会被整段替换掉），
            // 再复制表格行，最后统一扫文本标签。
            PictureFiller.Fill(part, p => AddImage(part, p), root, resolver);
            TableFiller.Fill(root, resolver);

            var paragraphs = new List<W.Paragraph>(root.Descendants<W.Paragraph>());
            foreach (var paragraph in paragraphs)
            {
                TextFiller.Fill(paragraph, resolver);
            }
        }

        /// <summary>
        /// AddImagePart 是泛型扩展方法（只在支持图片的部件上可用），
        /// 这里按部件类型分派，正文/页眉/页脚都能插图片。
        /// </summary>
        private static ImagePart AddImage(OpenXmlPart part, PartTypeInfo type)
        {
            var mainPart = part as MainDocumentPart;
            if (mainPart != null) return mainPart.AddImagePart(type);

            var headerPart = part as HeaderPart;
            if (headerPart != null) return headerPart.AddImagePart(type);

            var footerPart = part as FooterPart;
            if (footerPart != null) return footerPart.AddImagePart(type);

            throw new NotSupportedException("不支持的图片宿主部件：" + part.GetType().Name);
        }
    }
}
