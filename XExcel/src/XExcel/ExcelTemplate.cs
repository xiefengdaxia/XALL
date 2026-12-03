using System;
using System.Collections.Generic;
using System.IO;
using System.Threading;
using System.Threading.Tasks;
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
            return Render(template, data, null);
        }

        public static byte[] Render(byte[] template, object data, RenderOptions options)
        {
            return Render(template, ValueResolver.ToDictionary(data), options);
        }

        /// <summary>
        /// 渲染模板。data 可以是 IDictionary&lt;string,object&gt;、匿名对象或 POCO。
        /// </summary>
        public static byte[] Render(byte[] template, IDictionary<string, object> data)
        {
            return Render(template, data, null);
        }

        public static byte[] Render(byte[] template, IDictionary<string, object> data, RenderOptions options)
        {
            if (template == null) throw new ArgumentNullException("template");
            if (template.Length == 0) throw new ArgumentException("模板为空。", "template");

            options = options ?? RenderOptions.Default;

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

        public static void SaveAsByTemplate(string outputPath, string templatePath, object data)
        {
            SaveAsByTemplate(outputPath, templatePath, data, null);
        }

        public static void SaveAsByTemplate(string outputPath, string templatePath, object data, RenderOptions options)
        {
            if (string.IsNullOrEmpty(outputPath)) throw new ArgumentNullException("outputPath");
            if (string.IsNullOrEmpty(templatePath)) throw new ArgumentNullException("templatePath");

            var bytes = File.ReadAllBytes(templatePath);
            var result = Render(bytes, data, options);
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
                using (var buffer = new MemoryStream())
                {
                    await input.CopyToAsync(buffer, 81920, cancellationToken).ConfigureAwait(false);
                    template = buffer.ToArray();
                }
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
            var resolver = new ValueResolver(data);
            if (options.ThrowOnMissingKey) resolver.MissingKey = ThrowMissingKey;

            using (var document = SpreadsheetDocument.Open(stream, true))
            {
                var workbookPart = document.WorkbookPart;
                if (workbookPart == null)
                    throw new InvalidOperationException("不是有效的 xlsx：缺少 workbook part。");

                var sharedStrings = SharedStringLookup.Create(workbookPart);
                var formats = new NumberFormatRegistry(workbookPart);

                SheetRenderer.RenderAll(workbookPart, resolver, sharedStrings, formats);
                SharedStringCleaner.Clean(workbookPart, resolver);
            }
        }

        private static void ThrowMissingKey(string key, string location)
        {
            throw new TemplateKeyMissingException(key, location);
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
    }
}
