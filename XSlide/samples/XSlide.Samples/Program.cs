using System;
using System.Collections.Generic;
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
            var output = args.Length > 0 ? args[0] : Path.Combine(root, "samples", "output");
            Directory.CreateDirectory(output);

            var logoPath = Path.Combine(output, "logo.png");
            var templatePath = Path.Combine(output, "template.pptx");
            var outputPath = Path.Combine(output, "report.pptx");

            File.WriteAllBytes(logoPath, TemplateBuilder.CreateLogo());
            var template = TemplateBuilder.Create(logoPath);
            File.WriteAllBytes(templatePath, template);

            var data = BuildData(File.ReadAllBytes(logoPath));
            var options = new SlideRenderOptions
            {
                RepeatSlideIndex = 4,   // 第 4 页是一页一条数据的模板
                RepeatKey = "months"
            };

            var result = SlideTemplate.Render(template, data, options);
            File.WriteAllBytes(outputPath, result);

            Console.WriteLine("模板：" + templatePath + "  (" + template.Length + " bytes)");
            Console.WriteLine("成品：" + outputPath + "  (" + result.Length + " bytes)");
            Console.WriteLine("数据：表格 3 行 + 复制页 3 页");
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
    }
}
