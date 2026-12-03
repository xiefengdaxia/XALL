using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text;
using DocumentFormat.OpenXml.Packaging;
using XAll.XSlide;

namespace XSlide.Samples
{
    /// <summary>
    /// 示例：用一份「2026 年度经营分析汇报」模板，演示 XSlide 的全部能力：
    /// 文本/数字格式、多级键、图片、表格行循环、表格跨页、形状超链接、
    /// 整页复制（每页一条数据）、OLE 内嵌附件（可双击打开）。
    /// 模板由 samples\make-template.ps1 用 PowerPoint 生成（运行时不需要 Office）。
    /// </summary>
    internal static class Program
    {
        private static int Main(string[] args)
        {
            try { return Run(args); }
            catch (Exception ex)
            {
                Console.WriteLine("FAIL " + ex.GetType().FullName);
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
                return 2;
            }
        }

        private static int Run(string[] args)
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

            // 运行期生成素材：图片和附件都从代码产出，示例不依赖外部素材文件。
            var logo = CreateLogo();
            var productPhoto = CreateProductPhoto();
            var csv = BuildCsv();
            var scope = BuildScopeText();
            var zip = BuildZip(logo, productPhoto);

            File.WriteAllBytes(Path.Combine(output, "logo.png"), logo);
            File.WriteAllBytes(Path.Combine(output, "product.png"), productPhoto);
            File.WriteAllBytes(Path.Combine(output, "区域明细.csv"), csv);
            File.WriteAllBytes(Path.Combine(output, "数据口径说明.txt"), scope);
            File.WriteAllBytes(Path.Combine(output, "现场照片.zip"), zip);

            var data = BuildData(logo, productPhoto, csv, scope, zip);

            var options = new SlideRenderOptions
            {
                RepeatSlideIndex = 5,     // 第 5 页是「一页一个月」的复制模板
                RepeatKey = "Months",
                RowsPerSlide = 4           // 区域表格每页 4 行，7 行数据 → 2 页
            };

            var template = File.ReadAllBytes(templatePath);
            var result = SlideTemplate.Render(template, data, options);

            var outputPath = Path.Combine(output, "report.pptx");
            File.WriteAllBytes(outputPath, result);

            Console.WriteLine("模板：" + templatePath + "  (" + template.Length + " bytes)");
            Console.WriteLine("成品：" + outputPath + "  (" + result.Length + " bytes)");
            Console.WriteLine();
            Console.WriteLine("演示的能力：");
            Console.WriteLine("  · 文本 / 多级键 / 数字格式（N0 N1 P0 P1）/ 日期格式");
            Console.WriteLine("  · 图片占位（logo、产品图）");
            Console.WriteLine("  · 表格行循环 + 每页 4 行跨页续排（7 条区域数据 → 2 页）");
            Console.WriteLine("  · 形状级超链接（在线看板、产品白皮书）");
            Console.WriteLine("  · 整页复制（三个月 → 3 页）");
            Console.WriteLine("  · OLE 内嵌附件 ×3（CSV / TXT / ZIP，图标取 Windows 文件类型图标）");
            Console.WriteLine();

            Report(result);
            return 0;
        }

        private static Dictionary<string, object> BuildData(byte[] logo, byte[] productPhoto,
            byte[] csv, byte[] scope, byte[] zip)
        {
            var regions = new[]
            {
                new { Region = "华东", Revenue = 5123.4m, Growth = 0.186, Rate = 0.92 },
                new { Region = "华南", Revenue = 3287.6m, Growth = 0.091, Rate = 0.81 },
                new { Region = "华北", Revenue = 2654.2m, Growth = -0.032, Rate = 0.74 },
                new { Region = "西南", Revenue = 1876.5m, Growth = 0.215, Rate = 0.88 },
                new { Region = "华中", Revenue = 1543.8m, Growth = 0.064, Rate = 0.79 },
                new { Region = "东北", Revenue = 987.3m, Growth = -0.118, Rate = 0.62 },
                new { Region = "西北", Revenue = 642.1m, Growth = 0.042, Rate = 0.71 }
            };

            var months = new[]
            {
                new
                {
                    Name = "一月", Summary = "春节前备货拉动，渠道回款节奏良好。",
                    Qty = 412, Amount = 3860000m, Rate = 0.92,
                    Note = "重点客户 A 完成年度框架签约；华东新增 2 个城市代理。"
                },
                new
                {
                    Name = "二月", Summary = "淡季不淡，线上渠道同比翻倍。",
                    Qty = 358, Amount = 3120000m, Rate = 0.85,
                    Note = "电商大促投入产出比 1:4.6；退货率维持在 1.8% 的低位。"
                },
                new
                {
                    Name = "三月", Summary = "新品上市，客单价与复购率同步提升。",
                    Qty = 486, Amount = 4720000m, Rate = 1.06,
                    Note = "新品首月出货 1.2 万件；老客复购率提升到 23%。"
                }
            };

            var kpi = new Dictionary<string, object>
            {
                { "Revenue", 16114.9m },
                { "Growth", 0.186 },
                { "Orders", 1287 },
                { "Satisfaction", 4.7 },
                { "Comment", "全年目标完成 92%，华东与西南是主要增长来源。" },
                { "Bullet1", "区域结构持续优化：华东收入占比 31.8%，同比提升 4.2 个百分点。" },
                { "Bullet2", "新品贡献增量：上市三个月贡献收入 1,120 万元，占全年增量 37%。" },
                { "Bullet3", "风险提示：东北区域同比下滑 11.8%，需要在下半年调整渠道政策。" }
            };

            var product = new Dictionary<string, object>
            {
                { "Adoption", 0.634 },
                { "Days", 18 },
                { "Repurchase", 0.231 }
            };

            var user = new Dictionary<string, object>
            {
                { "Name", "张三" },
                { "Dept", "经营分析部" },
                { "Email", "zhangsan@example.com" }
            };

            return new Dictionary<string, object>
            {
                { "Title", "2026 年度经营分析" },
                { "Subtitle", "收入结构 · 区域表现 · 产品亮点" },
                { "Period", "2026-01-01 至 2026-12-31" },
                { "Date", new DateTime(2026, 12, 3, 14, 30, 0) },
                { "Company", "XALL Software" },
                { "Footer", "XALL Software · 经营分析部 · 内部资料" },
                { "User", user },
                { "Kpi", kpi },
                { "Items", regions },
                { "TableNote", "按区域汇总的确认收入，含税口径。" },
                { "PageLabel", "内部资料 · 请勿外传" },
                { "Months", months },

                { "Logo", new XSlidePicture(logo) },
                { "ProductPhoto", new XSlidePicture(productPhoto) },
                { "ProductName", "XALL 智能报表平台 3.0" },
                { "ProductDesc", "面向业务人员的模板化报表工具：Word / Excel / PPT / PDF 全链路自动生成，" +
                                 "无需 Office，支持服务端批量出报告。" },
                { "Product", product },

                {
                    "SiteLink",
                    new XSlideHyperlink("在线看板：https://github.com/xiefengdaxia/XALL",
                        "https://github.com/xiefengdaxia/XALL") { Tooltip = "打开在线看板" }
                },
                {
                    "ProductLink",
                    new XSlideHyperlink("查看产品白皮书 →", "https://github.com/xiefengdaxia/XALL")
                    {
                        Tooltip = "产品白皮书"
                    }
                },

                {
                    "Attach",
                    new XSlideAttachment(csv, "区域明细.csv")
                    {
                        IconBytes = ShellIcons.ForExtension(".csv")
                    }
                },
                {
                    "Attach2",
                    new XSlideAttachment(scope, "数据口径说明.txt")
                    {
                        IconBytes = ShellIcons.ForExtension(".txt")
                    }
                },
                {
                    "Attach3",
                    new XSlideAttachment(zip, "现场照片.zip")
                    {
                        IconBytes = ShellIcons.ForExtension(".zip")
                    }
                },
                { "AttachName", "区域明细.csv" },
                { "AttachName2", "数据口径说明.txt" },
                { "AttachName3", "现场照片.zip" },
                { "AttachScope", "确认收入（含税），按区域/月份汇总" }
            };
        }

        /// <summary>把生成结果再读一遍，确认页数、图片、附件、超链接都在。</summary>
        private static void Report(byte[] pptx)
        {
            using (var stream = new MemoryStream(pptx))
            using (var document = PresentationDocument.Open(stream, false))
            {
                var presentationPart = document.PresentationPart;
                var slideCount = presentationPart.SlideParts.Count();
                var imageCount = presentationPart.SlideParts.SelectMany(p => p.ImageParts).Count();
                var oleCount = presentationPart.SlideParts.SelectMany(p => p.EmbeddedObjectParts).Count();
                var linkCount = presentationPart.SlideParts.SelectMany(p => p.HyperlinkRelationships).Count();

                Console.WriteLine("自检：");
                Console.WriteLine("  幻灯片：" + slideCount + " 页");
                Console.WriteLine("  图片部件：" + imageCount + " 个");
                Console.WriteLine("  OLE 附件：" + oleCount + " 个");
                Console.WriteLine("  外部超链接：" + linkCount + " 个");
            }
        }

        private static byte[] CreateLogo()
        {
            using (var bitmap = new Bitmap(480, 320))
            using (var stream = new MemoryStream())
            {
                using (var graphics = Graphics.FromImage(bitmap))
                {
                    graphics.SmoothingMode = SmoothingMode.AntiAlias;
                    graphics.Clear(Color.FromArgb(31, 56, 100));
                    using (var brush = new LinearGradientBrush(new Rectangle(0, 0, 480, 320),
                        Color.FromArgb(47, 85, 151), Color.FromArgb(31, 56, 100), 35f))
                    {
                        graphics.FillRectangle(brush, 0, 0, 480, 320);
                    }
                    using (var font = new Font("Arial", 76, FontStyle.Bold))
                    using (var brush = new SolidBrush(Color.White))
                    {
                        graphics.DrawString("XALL", font, brush, 56, 92);
                    }
                    using (var font = new Font("Arial", 22, FontStyle.Regular))
                    using (var brush = new SolidBrush(Color.FromArgb(198, 155, 79)))
                    {
                        graphics.DrawString("DOCUMENT AUTOMATION", font, brush, 60, 196);
                    }
                }
                bitmap.Save(stream, ImageFormat.Png);
                return stream.ToArray();
            }
        }

        private static byte[] CreateProductPhoto()
        {
            using (var bitmap = new Bitmap(860, 600))
            using (var stream = new MemoryStream())
            {
                using (var graphics = Graphics.FromImage(bitmap))
                {
                    graphics.SmoothingMode = SmoothingMode.AntiAlias;
                    graphics.Clear(Color.White);
                    using (var header = new SolidBrush(Color.FromArgb(31, 56, 100)))
                    {
                        graphics.FillRectangle(header, 0, 0, 860, 84);
                    }
                    using (var font = new Font("Microsoft YaHei", 26, FontStyle.Bold))
                    using (var brush = new SolidBrush(Color.White))
                    {
                        graphics.DrawString("区域收入趋势", font, brush, 32, 22);
                    }

                    var values = new[] { 0.42f, 0.61f, 0.53f, 0.78f, 0.66f, 0.89f, 0.74f, 0.95f };
                    var colors = new[]
                    {
                        Color.FromArgb(47, 85, 151), Color.FromArgb(47, 85, 151), Color.FromArgb(47, 85, 151),
                        Color.FromArgb(47, 85, 151), Color.FromArgb(198, 155, 79), Color.FromArgb(198, 155, 79),
                        Color.FromArgb(198, 155, 79), Color.FromArgb(198, 155, 79)
                    };

                    var barWidth = 72;
                    for (var i = 0; i < values.Length; i++)
                    {
                        var height = (int)(values[i] * 380);
                        var x = 56 + i * (barWidth + 34);
                        using (var brush = new SolidBrush(colors[i]))
                        {
                            graphics.FillRectangle(brush, x, 500 - height, barWidth, height);
                        }
                    }

                    using (var pen = new Pen(Color.FromArgb(230, 230, 230), 2))
                    {
                        graphics.DrawLine(pen, 40, 500, 820, 500);
                    }
                    using (var font = new Font("Microsoft YaHei", 14))
                    using (var brush = new SolidBrush(Color.FromArgb(89, 89, 89)))
                    {
                        for (var i = 0; i < 8; i++)
                        {
                            graphics.DrawString((i + 1) + "月", font, brush, 66 + i * (barWidth + 34), 512);
                        }
                    }
                }
                bitmap.Save(stream, ImageFormat.Png);
                return stream.ToArray();
            }
        }

        private static byte[] BuildCsv()
        {
            var builder = new StringBuilder();
            builder.AppendLine("区域,收入(万元),同比,达成率");
            builder.AppendLine("华东,5123.4,18.6%,92%");
            builder.AppendLine("华南,3287.6,9.1%,81%");
            builder.AppendLine("华北,2654.2,-3.2%,74%");
            builder.AppendLine("西南,1876.5,21.5%,88%");
            builder.AppendLine("华中,1543.8,6.4%,79%");
            builder.AppendLine("东北,987.3,-11.8%,62%");
            builder.AppendLine("西北,642.1,4.2%,71%");
            builder.AppendLine("合计,16114.9,18.6%,86%");

            // 带 BOM，Excel 双击打开时中文不乱码。
            return Utf8Bom(builder.ToString());
        }

        /// <summary>真实 zip：里面放 logo、产品图和一份清单，双击后由资源管理器打开。</summary>
        private static byte[] BuildZip(byte[] logo, byte[] productPhoto)
        {
            using (var stream = new MemoryStream())
            {
                using (var archive = new ZipArchive(stream, ZipArchiveMode.Create, true))
                {
                    AddEntry(archive, "logo.png", logo);
                    AddEntry(archive, "product.png", productPhoto);
                    AddEntry(archive, "readme.txt", Utf8Bom(
                        "XALL 示例附件\r\n================\r\n" +
                        "logo.png    —— 封面 Logo\r\n" +
                        "product.png —— 产品页配图\r\n"));
                }
                return stream.ToArray();
            }
        }

        /// <summary>UTF-8 带 BOM：GetBytes 不会输出 BOM，必须手动拼 GetPreamble()。</summary>
        private static byte[] Utf8Bom(string text)
        {
            var encoding = new UTF8Encoding(true);
            var preamble = encoding.GetPreamble();
            var body = encoding.GetBytes(text);
            var result = new byte[preamble.Length + body.Length];
            Buffer.BlockCopy(preamble, 0, result, 0, preamble.Length);
            Buffer.BlockCopy(body, 0, result, preamble.Length, body.Length);
            return result;
        }

        private static void AddEntry(ZipArchive archive, string name, byte[] data)
        {
            using (var entry = archive.CreateEntry(name).Open())
            {
                entry.Write(data, 0, data.Length);
            }
        }

        private static byte[] BuildScopeText()        {
            var text =
                "数据口径说明\r\n" +
                "================\r\n" +
                "1. 收入：确认收入（含税），按财务系统过账日期归集。\r\n" +
                "2. 同比：与 2025 年同期对比。\r\n" +
                "3. 达成率：实际确认收入 / 年度目标。\r\n" +
                "4. 区域：按客户注册地归属，跨区域集团客户按签约主体拆分。\r\n" +
                "5. 币种：人民币，单位万元，保留一位小数。\r\n\r\n" +
                "生成时间：" + DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss") + "\r\n" +
                "生成工具：XALL · XSlide（模板驱动，无 Office 运行时依赖）\r\n";

            return Utf8Bom(text);
        }
    }
}
