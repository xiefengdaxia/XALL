using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Imaging;
using System.IO;
using XAll.XSlide;

namespace XSlide.Samples
{
    internal static class Program
    {
        private static int Main(string[] args)
        {
            var root = Path.GetFullPath(Path.Combine(AppDomain.CurrentDomain.BaseDirectory,
                @"..\..\..\..\..\"));

            var templatePath = Path.Combine(root, "samples", "templates", "template.pptx");
            if (!File.Exists(templatePath))
            {
                Console.WriteLine("找不到模板：" + templatePath);
                Console.WriteLine("请先运行 samples\\make-template.ps1（需要本机 PowerPoint）。");
                return 1;
            }

            var output = args.Length > 0 ? args[0] : Path.Combine(root, "samples", "output");
            Directory.CreateDirectory(output);

            var logo = CreateLogo();
            var logoPath = Path.Combine(output, "logo.png");
            File.WriteAllBytes(logoPath, logo);

            var data = BuildData(logo);
            var options = new SlideRenderOptions
            {
                RepeatSlideIndex = 4,   // 第 4 页是一页一条数据的模板
                RepeatKey = "months"
            };

            var template = File.ReadAllBytes(templatePath);
            var result = SlideTemplate.Render(template, data, options);

            var outputPath = Path.Combine(output, "report.pptx");
            File.WriteAllBytes(outputPath, result);

            Console.WriteLine("模板：" + templatePath + "  (" + template.Length + " bytes)");
            Console.WriteLine("成品：" + outputPath + "  (" + result.Length + " bytes)");
            Console.WriteLine("内容：封面 + 表格 3 行 + 图片页 + 复制页 3 页");
            return 0;
        }

        private static Dictionary<string, object> BuildData(byte[] logo)
        {
            var regions = new[]
            {
                new { Region = "华东", Revenue = 1234.5m, Growth = 0.186 },
                new { Region = "华南", Revenue = 987.2m, Growth = 0.091 },
                new { Region = "华北", Revenue = 765.8m, Growth = -0.032 }
            };

            var months = new[]
            {
                new { Name = "一月", Qty = 120, Amount = 1234567 },
                new { Name = "二月", Qty = 98, Amount = 987654 },
                new { Name = "三月", Qty = 143, Amount = 1567890 }
            };

            return new Dictionary<string, object>
            {
                { "Title", "2026 年度经营报告" },
                { "Subtitle", "XALL · 自动生成，样式完全来自模板" },
                { "Date", new DateTime(2026, 12, 2) },
                { "Company", "XALL Software" },
                { "Photo", new XSlidePicture(logo) },
                { "Items", regions },
                { "months", months }
            };
        }

        private static byte[] CreateLogo()
        {
            using (var bitmap = new Bitmap(480, 320))
            using (var stream = new MemoryStream())
            {
                using (var graphics = Graphics.FromImage(bitmap))
                {
                    graphics.Clear(Color.FromArgb(47, 85, 151));
                    using (var font = new System.Drawing.Font("Arial", 64, FontStyle.Bold))
                    using (var brush = new SolidBrush(Color.White))
                    {
                        graphics.DrawString("XALL", font, brush, 70, 100);
                    }
                }
                bitmap.Save(stream, ImageFormat.Png);
                return stream.ToArray();
            }
        }
    }
}
