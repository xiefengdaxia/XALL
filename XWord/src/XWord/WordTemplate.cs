using System;
using System.Collections.Generic;
using System.IO;
using System.Threading;
using System.Threading.Tasks;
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
            return Render(template, data, null);
        }

        public static byte[] Render(byte[] template, object data, RenderOptions options)
        {
            return Render(template, ValueResolver.ToDictionary(data), options);
        }

        /// <summary>渲染模板。键名大小写不敏感，多级键写 {{User.Name}}。</summary>
        public static byte[] Render(byte[] template, IDictionary<string, object> data)
        {
            return Render(template, data, null);
        }

        public static byte[] Render(byte[] template, IDictionary<string, object> data, RenderOptions options)
        {
            if (template == null) throw new ArgumentNullException("template");
            if (template.Length == 0) throw new ArgumentException("模板为空。", "template");

            using (var stream = new MemoryStream())
            {
                stream.Write(template, 0, template.Length);
                stream.Position = 0;
                Fill(stream, data, options);
                return stream.ToArray();
            }
        }

        /// <summary>从流读模板，返回渲染后的字节（不关闭输入流）。</summary>
        public static byte[] Render(Stream template, object data)
        {
            return Render(template, data, null);
        }

        public static byte[] Render(Stream template, object data, RenderOptions options)
        {
            if (template == null) throw new ArgumentNullException("template");

            using (var output = new MemoryStream())
            {
                RenderTo(template, output, data, options);
                return output.ToArray();
            }
        }

        /// <summary>从流读模板，写到输出流（输入/输出流都不会被关闭）。</summary>
        public static void Render(Stream template, Stream output, object data)
        {
            RenderTo(template, output, data, null);
        }

        public static void Render(Stream template, Stream output, object data, RenderOptions options)
        {
            RenderTo(template, output, data, options);
        }

        /// <summary>读模板文件、渲染、写到输出文件。</summary>
        public static void SaveAsByTemplate(string outputPath, string templatePath, object data)
        {
            SaveAsByTemplate(outputPath, templatePath, data, null);
        }

        public static void SaveAsByTemplate(string outputPath, string templatePath, object data, RenderOptions options)
        {
            if (string.IsNullOrEmpty(outputPath)) throw new ArgumentNullException("outputPath");
            if (string.IsNullOrEmpty(templatePath)) throw new ArgumentNullException("templatePath");

            var result = Render(File.ReadAllBytes(templatePath), data, options);
            WriteFile(outputPath, result);
        }

        /// <summary>模板来自流、结果写到文件。</summary>
        public static void SaveAsByTemplate(string outputPath, Stream template, object data, RenderOptions options = null)
        {
            if (string.IsNullOrEmpty(outputPath)) throw new ArgumentNullException("outputPath");

            var result = Render(template, data, options);
            WriteFile(outputPath, result);
        }

        /// <summary>异步版本：只把文件 I/O 放到异步，渲染本身仍是同步 CPU 工作。</summary>
        public static async Task SaveAsByTemplateAsync(string outputPath, string templatePath, object data,
            RenderOptions options = null, CancellationToken cancellationToken = default(CancellationToken))
        {
            if (string.IsNullOrEmpty(outputPath)) throw new ArgumentNullException("outputPath");
            if (string.IsNullOrEmpty(templatePath)) throw new ArgumentNullException("templatePath");

            cancellationToken.ThrowIfCancellationRequested();

            byte[] template;
            using (var input = new FileStream(templatePath, FileMode.Open, FileAccess.Read, FileShare.Read, 4096, true))
            {
                template = await ReadAllAsync(input, cancellationToken).ConfigureAwait(false);
            }

            var result = Render(template, data, options);
            cancellationToken.ThrowIfCancellationRequested();

            var directory = Path.GetDirectoryName(outputPath);
            if (!string.IsNullOrEmpty(directory) && !Directory.Exists(directory)) Directory.CreateDirectory(directory);

            using (var output = new FileStream(outputPath, FileMode.Create, FileAccess.Write, FileShare.None, 4096, true))
            {
                await output.WriteAsync(result, 0, result.Length, cancellationToken).ConfigureAwait(false);
            }
        }

        private static void RenderTo(Stream template, Stream output, object data, RenderOptions options)
        {
            if (template == null) throw new ArgumentNullException("template");
            if (output == null) throw new ArgumentNullException("output");

            var bytes = ReadAll(template);
            var result = Render(bytes, data, options);
            output.Write(result, 0, result.Length);
            output.Flush();
        }

        private static void Fill(Stream stream, IDictionary<string, object> data, RenderOptions options)
        {
            options = options ?? RenderOptions.Default;
            var resolver = new ValueResolver(data);
            if (options.ThrowOnMissingKey) resolver.MissingKey = ThrowMissingKey;

            using (var document = WordprocessingDocument.Open(stream, true))
            {
                var mainPart = document.MainDocumentPart;
                if (mainPart == null || mainPart.Document == null)
                    throw new InvalidOperationException("不是有效的 docx：缺少 main document part。");

                FillPart(mainPart, mainPart.Document, resolver, options);

                // 页眉页脚是独立 part，要单独扫一遍。
                foreach (var headerPart in mainPart.HeaderParts)
                {
                    if (headerPart.Header != null) FillPart(headerPart, headerPart.Header, resolver, options);
                }

                foreach (var footerPart in mainPart.FooterParts)
                {
                    if (footerPart.Footer != null) FillPart(footerPart, footerPart.Footer, resolver, options);
                }
            }
        }

        private static void FillPart(OpenXmlPart part, OpenXmlElement root, ValueResolver resolver, RenderOptions options)
        {
            var context = new FillContext(part, p => AddImage(part, p), root, options);

            // 1) 正文级块条件：先把不成立的分支整段删掉，后续不再处理。
            ConditionFiller.Fill(root, resolver, true);

            // 2) 表格行循环（每行内部再处理图片/条件/文本）。
            TableFiller.Fill(root, resolver, context, true);

            // 3) 标量列表的段落重复（{{Items}} + string[]）。
            ParagraphRepeater.Fill(root, resolver);

            // 4) 图片（表格行里的已在第 2 步换掉）。
            PictureFiller.Fill(root, resolver, context);

            // 5) 整段一个标签的颜色 / 超链接。
            RichTextFiller.Fill(root, resolver, context);

            // 6) 非模板表格单元格里的块条件。
            ConditionFiller.Fill(root, resolver, false);

            // 7) 最后统一扫文本标签（含段落内 {{if}}）。
            foreach (var paragraph in new List<W.Paragraph>(root.Descendants<W.Paragraph>()))
            {
                TextFiller.Fill(paragraph, resolver);
            }
        }

        private static void ThrowMissingKey(string key, string location)
        {
            throw new TemplateKeyMissingException(key, location);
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

        private static void WriteFile(string outputPath, byte[] result)
        {
            var directory = Path.GetDirectoryName(outputPath);
            if (!string.IsNullOrEmpty(directory) && !Directory.Exists(directory)) Directory.CreateDirectory(directory);

            File.WriteAllBytes(outputPath, result);
        }

        private static byte[] ReadAll(Stream stream)
        {
            if (stream.CanSeek) stream.Position = 0;

            using (var buffer = new MemoryStream())
            {
                stream.CopyTo(buffer);
                return buffer.ToArray();
            }
        }

        private static async Task<byte[]> ReadAllAsync(Stream stream, CancellationToken cancellationToken)
        {
            using (var buffer = new MemoryStream())
            {
                await stream.CopyToAsync(buffer, 81920, cancellationToken).ConfigureAwait(false);
                return buffer.ToArray();
            }
        }
    }
}
