using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Text;

namespace XAll.XPdf
{
    /// <summary>文字样式：粗体 / 斜体 / 下划线 / 颜色（0xRRGGBB）。</summary>
    public sealed class PdfTextStyle
    {
        public PdfTextStyle() { }

        public PdfTextStyle(bool bold)
        {
            Bold = bold;
        }

        public PdfTextStyle(bool bold, bool italic, int? color)
        {
            Bold = bold;
            Italic = italic;
            Color = color;
        }

        public bool Bold { get; set; }

        public bool Italic { get; set; }

        public bool Underline { get; set; }

        /// <summary>文字颜色，例如 0x1F3864；null 表示黑色。</summary>
        public int? Color { get; set; }

        internal PdfTextStyle Clone()
        {
            return new PdfTextStyle
            {
                Bold = Bold,
                Italic = Italic,
                Underline = Underline,
                Color = Color
            };
        }
    }

    /// <summary>图片在给定框内的缩放方式。</summary>
    public enum PdfImageFit
    {
        /// <summary>拉伸到刚好填满（默认，保持旧行为）。</summary>
        Stretch,
        /// <summary>等比缩放，完整放进框内。</summary>
        Contain,
        /// <summary>等比缩放，填满框并裁掉超出部分。</summary>
        Cover
    }

    /// <summary>
    /// 极简 PDF 生成器：A4、自动换行、表格、图片（JPEG/PNG）、页码、页眉页脚、
    /// 粗体/斜体/颜色/下划线、内容流压缩、TrueType 子集化。
    /// 不依赖任何第三方库。
    /// </summary>
    public sealed class PdfDocument
    {
        public const double A4Width = 595.28;
        public const double A4Height = 841.89;

        private readonly double _width;
        private readonly double _height;
        private readonly List<PdfPage> _pages = new List<PdfPage>();
        private readonly List<PdfFont> _fonts = new List<PdfFont>();
        private readonly Dictionary<string, PdfFont> _standardVariants =
            new Dictionary<string, PdfFont>(StringComparer.Ordinal);

        private PdfPage _current;
        private double _y;
        private int _imageCounter;

        public PdfDocument() : this(A4Width, A4Height) { }

        public PdfDocument(double width, double height)
        {
            if (width <= 0 || height <= 0) throw new ArgumentOutOfRangeException("width");
            _width = width;
            _height = height;
            MarginLeft = 56.7;
            MarginRight = 56.7;
            MarginTop = 56.7;
            MarginBottom = 56.7;
            Font = new StandardPdfFont();
            ShowPageNumbers = true;
            Compress = false;
            HeaderFontSize = 8;
            FooterFontSize = 8;
            AddPage();
        }

        public double MarginLeft { get; set; }
        public double MarginRight { get; set; }
        public double MarginTop { get; set; }
        public double MarginBottom { get; set; }
        public PdfFont Font { get; set; }
        public bool ShowPageNumbers { get; set; }

        /// <summary>内容流 / 字体流是否用 FlateDecode 压缩。</summary>
        public bool Compress { get; set; }

        public string HeaderLeft { get; set; }
        public string HeaderCenter { get; set; }
        public string HeaderRight { get; set; }
        public string FooterLeft { get; set; }
        public string FooterCenter { get; set; }
        public string FooterRight { get; set; }
        public double HeaderFontSize { get; set; }
        public double FooterFontSize { get; set; }
        public int? HeaderColor { get; set; }
        public int? FooterColor { get; set; }

        public double ContentWidth
        {
            get { return _width - MarginLeft - MarginRight; }
        }

        public int PageCount
        {
            get { return _pages.Count; }
        }

        public void AddPage()
        {
            _current = new PdfPage();
            _pages.Add(_current);
            _y = _height - MarginTop;
        }

        public void Space(double height)
        {
            EnsureSpace(height);
            _y -= height;
        }

        public void Heading(string text, int level)
        {
            var size = level <= 1 ? 20.0 : level == 2 ? 16.0 : 13.0;
            Space(level <= 1 ? 10 : 8);
            Paragraph(text, size, 1.35, PdfTextAlignment.Left, new PdfTextStyle(true, false, 0x1F3864));
            Space(level <= 1 ? 6 : 3);
        }

        public void Paragraph(string text, double fontSize)
        {
            Paragraph(text, fontSize, 1.5);
        }

        public void Paragraph(string text, double fontSize, double lineHeightRatio)
        {
            Paragraph(text, fontSize, lineHeightRatio, PdfTextAlignment.Left);
        }

        public void Paragraph(string text, double fontSize, double lineHeightRatio, PdfTextAlignment alignment)
        {
            Paragraph(text, fontSize, lineHeightRatio, alignment, null);
        }

        public void Paragraph(string text, double fontSize, PdfTextStyle style)
        {
            Paragraph(text, fontSize, 1.5, PdfTextAlignment.Left, style);
        }

        public void Paragraph(string text, double fontSize, double lineHeightRatio, PdfTextAlignment alignment,
            PdfTextStyle style)
        {
            if (string.IsNullOrEmpty(text)) return;

            var leading = fontSize * lineHeightRatio;
            foreach (var raw in text.Replace("\r\n", "\n").Split('\n'))
            {
                if (raw.Length == 0)
                {
                    Space(leading * 0.6);
                    continue;
                }

                foreach (var line in Wrap(raw, fontSize))
                {
                    EnsureSpace(leading);
                    var x = MarginLeft;
                    var width = Font.Measure(line, fontSize);
                    if (alignment == PdfTextAlignment.Center) x += (ContentWidth - width) / 2.0;
                    else if (alignment == PdfTextAlignment.Right) x += ContentWidth - width;
                    DrawText(line, x, _y, fontSize, style);
                    _y -= leading;
                }
            }
        }

        public void WriteLine(string text, double fontSize)
        {
            var leading = fontSize * 1.5;
            EnsureSpace(leading);
            DrawText(text, MarginLeft, _y, fontSize, null);
            _y -= leading;
        }

        public void Table(string[] headers, IEnumerable<string[]> rows, double[] widths)
        {
            var columns = headers != null ? headers.Length : 0;
            if (rows != null)
            {
                foreach (var row in rows)
                {
                    if (row != null && row.Length > columns) columns = row.Length;
                }
            }
            if (columns == 0) return;

            var colWidths = widths != null && widths.Length == columns
                ? widths
                : EvenWidths(columns);

            var fontSize = 9.5;
            var leading = fontSize * 1.35;
            var padding = 5.0;

            if (headers != null)
                DrawRow(headers, colWidths, fontSize, leading, padding, true);

            if (rows != null)
            {
                foreach (var row in rows)
                {
                    DrawRow(row, colWidths, fontSize, leading, padding, false);
                }
            }

            Space(8);
        }

        public void Image(byte[] image, double width, double height)
        {
            Image(image, width, height, PdfImageFit.Stretch);
        }

        public void Image(byte[] image, double width, double height, PdfImageFit fit)
        {
            if (image == null || image.Length == 0) throw new ArgumentException("图片为空。", "image");
            if (width <= 0 || height <= 0) throw new ArgumentOutOfRangeException("width");

            var data = PdfImageDecoder.Decode(image);
            var drawWidth = width;
            var drawHeight = height;

            if (fit != PdfImageFit.Stretch && data.Width > 0 && data.Height > 0)
            {
                var scale = fit == PdfImageFit.Cover
                    ? Math.Max(width / data.Width, height / data.Height)
                    : Math.Min(width / data.Width, height / data.Height);
                drawWidth = data.Width * scale;
                drawHeight = data.Height * scale;
            }

            EnsureSpace(height + 6);
            var name = "Im" + (++_imageCounter);
            _current.Images.Add(new PdfImage { Name = name, Data = data });

            var x = MarginLeft + (width - drawWidth) / 2.0;
            var y = _y - height + (height - drawHeight) / 2.0;

            if (fit == PdfImageFit.Cover)
            {
                Append(string.Format(CultureInfo.InvariantCulture,
                    "q {0:0.###} {1:0.###} {2:0.###} {3:0.###} re W n\n",
                    MarginLeft, _y - height, width, height));
            }

            Append(string.Format(CultureInfo.InvariantCulture, "q {0:0.###} 0 0 {1:0.###} {2:0.###} {3:0.###} cm /{4} Do Q\n",
                drawWidth, drawHeight, x, y, name));

            if (fit == PdfImageFit.Cover) Append("Q\n");

            _y -= height + 6;
        }

        public byte[] ToArray()
        {
            if (_pages.Count == 0) AddPage();

            var writer = new PdfObjectWriter();
            var pagesId = writer.Reserve();
            var catalogId = writer.Reserve();

            // 页眉页脚先排版：它们也会用到字形，必须在写字体对象（子集化）之前登记。
            var decorations = new string[_pages.Count];
            for (var i = 0; i < _pages.Count; i++) decorations[i] = Decorate(i, _pages.Count);

            var fontIds = new List<KeyValuePair<PdfFont, int>>();
            foreach (var font in _fonts)
            {
                fontIds.Add(new KeyValuePair<PdfFont, int>(font, font.WriteFontObject(writer, Compress)));
            }
            if (fontIds.Count == 0)
            {
                var fallback = Font ?? new StandardPdfFont();
                _fonts.Add(fallback);
                fontIds.Add(new KeyValuePair<PdfFont, int>(fallback, fallback.WriteFontObject(writer, Compress)));
            }

            var kids = new List<int>();
            for (var index = 0; index < _pages.Count; index++)
            {
                var page = _pages[index];
                var content = page.Content.ToString();
                content += decorations[index];

                var contentBytes = Encoding.ASCII.GetBytes(content);
                if (Compress) contentBytes = PdfZlib.Compress(contentBytes);
                var contentId = writer.AddStream(contentBytes, Compress ? " /Filter /FlateDecode" : null);

                var resources = new StringBuilder();
                resources.Append("<< /Font <<");
                for (var i = 0; i < fontIds.Count; i++)
                {
                    resources.Append(" /F").Append(i + 1).Append(' ').Append(fontIds[i].Value).Append(" 0 R");
                }
                resources.Append(" >>");

                if (page.Images.Count > 0)
                {
                    resources.Append(" /XObject <<");
                    foreach (var image in page.Images)
                    {
                        var extra = image.Data.Dictionary;
                        byte[] alpha = null;
                        if (image.Data.Alpha != null)
                        {
                            alpha = PdfZlib.Compress(image.Data.Alpha);
                        }

                        var imageId = writer.AddStream(image.Data.Data, extra);
                        if (alpha != null)
                        {
                            var alphaId = writer.AddStream(alpha, " /Filter /FlateDecode /Type /XObject /Subtype /Image /Width " +
                                image.Data.Width.ToString(CultureInfo.InvariantCulture) + " /Height " +
                                image.Data.Height.ToString(CultureInfo.InvariantCulture) +
                                " /ColorSpace /DeviceGray /BitsPerComponent 8");
                            image.Data.Dictionary += " /SMask " + alphaId + " 0 R";
                        }

                        image.ObjectId = imageId;
                        resources.Append(" /").Append(image.Name).Append(' ').Append(imageId).Append(" 0 R");
                    }
                    resources.Append(" >>");
                }
                resources.Append(" >>");

                var pageId = writer.Add(string.Format(CultureInfo.InvariantCulture,
                    "<< /Type /Page /Parent {0} 0 R /MediaBox [0 0 {1:0.###} {2:0.###}] /Resources {3} /Contents {4} 0 R >>",
                    pagesId, _width, _height, resources, contentId));
                kids.Add(pageId);
            }

            writer.Replace(pagesId, "<< /Type /Pages /Kids [" + string.Join(" ", kids.ConvertAll(k => k + " 0 R").ToArray()) + "] /Count " + kids.Count + " >>");
            writer.Replace(catalogId, "<< /Type /Catalog /Pages " + pagesId + " 0 R >>");

            return writer.Build(catalogId);
        }

        public void Save(string path)
        {
            File.WriteAllBytes(path, ToArray());
        }

        private string Decorate(int index, int total)
        {
            var page = (index + 1).ToString(CultureInfo.InvariantCulture);
            var pages = total.ToString(CultureInfo.InvariantCulture);
            var builder = new StringBuilder();

            var headerStyle = new PdfTextStyle(false) { Color = HeaderColor ?? 0x595959 };
            var footerStyle = new PdfTextStyle(false) { Color = FooterColor ?? 0x595959 };
            var headerY = _height - Math.Min(MarginTop, 42.0) + 8;
            var footerY = Math.Min(MarginBottom, 42.0) - 20;

            AppendThree(builder, Replace(HeaderLeft, page, pages), Replace(HeaderCenter, page, pages),
                Replace(HeaderRight, page, pages), headerY, HeaderFontSize, headerStyle);

            if (!string.IsNullOrEmpty(FooterLeft) || !string.IsNullOrEmpty(FooterCenter) || !string.IsNullOrEmpty(FooterRight))
            {
                AppendThree(builder, Replace(FooterLeft, page, pages), Replace(FooterCenter, page, pages),
                    Replace(FooterRight, page, pages), footerY, FooterFontSize, footerStyle);
            }
            else if (ShowPageNumbers)
            {
                var label = "第 " + page + " 页 / 共 " + pages + " 页";
                var x = (_width - Font.Measure(label, FooterFontSize)) / 2.0;
                builder.Append(TextCommand(label, x, footerY, FooterFontSize, footerStyle));
            }

            return builder.ToString();
        }

        private static string Replace(string text, string page, string pages)
        {
            if (string.IsNullOrEmpty(text)) return text;
            return text.Replace("{page}", page).Replace("{pages}", pages);
        }

        private void AppendThree(StringBuilder builder, string left, string center, string right,
            double y, double size, PdfTextStyle style)
        {
            if (!string.IsNullOrEmpty(left))
                builder.Append(TextCommand(left, MarginLeft, y, size, style));

            if (!string.IsNullOrEmpty(center))
                builder.Append(TextCommand(center, (_width - Font.Measure(center, size)) / 2.0, y, size, style));

            if (!string.IsNullOrEmpty(right))
                builder.Append(TextCommand(right, _width - MarginRight - Font.Measure(right, size), y, size, style));
        }

        private void DrawRow(string[] row, double[] widths, double fontSize, double leading, double padding, bool header)
        {
            var cellLines = new List<List<string>>();
            var maxLines = 1;

            for (var i = 0; i < widths.Length; i++)
            {
                var text = row != null && i < row.Length ? row[i] : string.Empty;
                var lines = Wrap(text ?? string.Empty, fontSize, widths[i] - padding * 2);
                cellLines.Add(lines);
                if (lines.Count > maxLines) maxLines = lines.Count;
            }

            var rowHeight = maxLines * leading + padding * 2;
            EnsureSpace(rowHeight);

            var top = _y;
            var bottom = top - rowHeight;

            var tableWidth = 0.0;
            foreach (var width in widths) tableWidth += width;

            Append(string.Format(CultureInfo.InvariantCulture, "0.85 0.85 0.85 RG 0.6 w {0:0.###} {1:0.###} m {2:0.###} {1:0.###} l S\n",
                MarginLeft, bottom, MarginLeft + tableWidth));
            Append(string.Format(CultureInfo.InvariantCulture, "0.85 0.85 0.85 RG 0.6 w {0:0.###} {1:0.###} m {0:0.###} {2:0.###} l S\n",
                MarginLeft, bottom, top));

            var x = MarginLeft;
            var style = header ? new PdfTextStyle(true, false, 0x1F3864) : new PdfTextStyle(false);
            for (var i = 0; i < widths.Length; i++)
            {
                Append(string.Format(CultureInfo.InvariantCulture, "0.85 0.85 0.85 RG 0.6 w {0:0.###} {1:0.###} m {0:0.###} {2:0.###} l S\n",
                    x, bottom, top));

                var textY = top - padding - fontSize;
                foreach (var line in cellLines[i])
                {
                    DrawText(line, x + padding, textY, fontSize, style);
                    textY -= leading;
                }

                x += widths[i];
            }

            Append(string.Format(CultureInfo.InvariantCulture, "0.85 0.85 0.85 RG 0.6 w {0:0.###} {1:0.###} m {0:0.###} {2:0.###} l S\n",
                x, bottom, x, top));

            _y = bottom;
        }

        private double[] EvenWidths(int columns)
        {
            var result = new double[columns];
            for (var i = 0; i < columns; i++) result[i] = ContentWidth / columns;
            return result;
        }

        private List<string> Wrap(string text, double fontSize)
        {
            return Wrap(text, fontSize, ContentWidth);
        }

        private List<string> Wrap(string text, double fontSize, double maxWidth)
        {
            var lines = new List<string>();
            if (string.IsNullOrEmpty(text))
            {
                lines.Add(string.Empty);
                return lines;
            }

            var current = new StringBuilder();
            var currentWidth = 0.0;
            var lastSpace = -1;

            foreach (var ch in text)
            {
                var chText = ch.ToString();
                var chWidth = Font.Measure(chText, fontSize);

                if (currentWidth + chWidth > maxWidth && current.Length > 0)
                {
                    if (lastSpace > 0 && ContainsAsciiSpace(current.ToString()))
                    {
                        var all = current.ToString();
                        lines.Add(all.Substring(0, lastSpace).TrimEnd());
                        var rest = all.Substring(lastSpace + 1);
                        current.Clear();
                        current.Append(rest);
                        currentWidth = Font.Measure(rest, fontSize);
                    }
                    else
                    {
                        lines.Add(current.ToString());
                        current.Clear();
                        currentWidth = 0;
                    }
                    lastSpace = -1;
                }

                current.Append(ch);
                currentWidth += chWidth;
                if (ch == ' ') lastSpace = current.Length - 1;
            }

            if (current.Length > 0) lines.Add(current.ToString());
            return lines;
        }

        private static bool ContainsAsciiSpace(string value)
        {
            return value.IndexOf(' ') >= 0;
        }

        private void DrawText(string text, double x, double y, double size, PdfTextStyle style)
        {
            if (string.IsNullOrEmpty(text)) return;
            Append(TextCommand(text, x, y, size, style));
        }

        private string TextCommand(string text, double x, double y, double size, PdfTextStyle style)
        {
            if (string.IsNullOrEmpty(text)) return string.Empty;
            style = style ?? new PdfTextStyle();

            var font = ResolveFont(style);
            var name = EnsureFontName(font);
            var color = style.Color.HasValue ? style.Color.Value : 0;
            var r = ((color >> 16) & 0xFF) / 255.0;
            var g = ((color >> 8) & 0xFF) / 255.0;
            var b = (color & 0xFF) / 255.0;

            var sb = new StringBuilder();
            sb.Append("BT /").Append(name).Append(' ')
              .Append(size.ToString("0.###", CultureInfo.InvariantCulture)).Append(" Tf ")
              .Append(r.ToString("0.###", CultureInfo.InvariantCulture)).Append(' ')
              .Append(g.ToString("0.###", CultureInfo.InvariantCulture)).Append(' ')
              .Append(b.ToString("0.###", CultureInfo.InvariantCulture)).Append(" rg ");

            var italic = style.Italic && !(font is StandardPdfFont);
            var shear = italic ? "0.25" : "0";
            sb.Append("1 0 ").Append(shear).Append(" 1 ")
              .Append(x.ToString("0.###", CultureInfo.InvariantCulture)).Append(' ')
              .Append(y.ToString("0.###", CultureInfo.InvariantCulture)).Append(" Tm ");

            var encoded = font.Encode(text);
            // TrueType 没有粗体变体：用「描边+填充」模拟加粗，避免重复绘制导致复制文本翻倍。
            if (style.Bold && !(font is StandardPdfFont)) sb.Append("2 Tr 0.35 w ");
            sb.Append(encoded).Append(" Tj ");
            if (style.Bold && !(font is StandardPdfFont)) sb.Append("0 Tr ");

            sb.Append("ET\n");

            if (style.Underline)
            {
                var width = font.Measure(text, size);
                sb.Append(string.Format(CultureInfo.InvariantCulture,
                    "{0:0.###} {1:0.###} {2:0.###} RG 0.6 w {3:0.###} {4:0.###} m {5:0.###} {4:0.###} l S\n",
                    r, g, b, x, y - 1.6, x + width));
            }

            return sb.ToString();
        }

        private PdfFont ResolveFont(PdfTextStyle style)
        {
            var baseFont = Font ?? new StandardPdfFont();
            var standard = baseFont as StandardPdfFont;
            if (standard == null) return baseFont;

            var bold = standard.IsBold || style.Bold;
            var italic = standard.IsItalic || style.Italic;
            if (!bold && !italic) return baseFont;

            var key = (bold ? "b" : string.Empty) + (italic ? "i" : string.Empty);
            PdfFont variant;
            if (!_standardVariants.TryGetValue(key, out variant))
            {
                variant = new StandardPdfFont(bold, italic);
                _standardVariants[key] = variant;
            }
            return variant;
        }

        private string EnsureFontName(PdfFont font)
        {
            for (var i = 0; i < _fonts.Count; i++)
            {
                if (ReferenceEquals(_fonts[i], font)) return "F" + (i + 1).ToString(CultureInfo.InvariantCulture);
            }

            _fonts.Add(font);
            return "F" + _fonts.Count.ToString(CultureInfo.InvariantCulture);
        }

        private void EnsureSpace(double needed)
        {
            if (_current == null) AddPage();
            if (_y - needed < MarginBottom) AddPage();
        }

        private void Append(string content)
        {
            _current.Content.Append(content);
        }

        private sealed class PdfPage
        {
            public readonly StringBuilder Content = new StringBuilder();
            public readonly List<PdfImage> Images = new List<PdfImage>();
        }

        private sealed class PdfImage
        {
            public string Name;
            public PdfImageData Data;
            public int ObjectId;
        }
    }

    /// <summary>待写入 PDF 的图片：编码后的字节 + 字典片段（可选 Alpha）。</summary>
    internal sealed class PdfImageData
    {
        public int Width;
        public int Height;
        public byte[] Data;
        public string Dictionary;
        public byte[] Alpha;
    }

    internal static class PdfImageDecoder
    {        public static PdfImageData Decode(byte[] bytes)
        {
            if (PngImage.IsPng(bytes)) return DecodePng(bytes);

            // JPEG 直接透传（DCTDecode）。
            if (bytes.Length > 3 && bytes[0] == 0xFF && bytes[1] == 0xD8) return DecodeJpeg(bytes);

            throw new NotSupportedException("只支持 JPEG 和 PNG 图片。");
        }

        private static PdfImageData DecodeJpeg(byte[] bytes)
        {
            var info = JpegInfo.Parse(bytes);
            return new PdfImageData
            {
                Width = info.Width,
                Height = info.Height,
                Data = bytes,
                Dictionary = string.Format(CultureInfo.InvariantCulture,
                    " /Type /XObject /Subtype /Image /Width {0} /Height {1} /ColorSpace {2} /BitsPerComponent 8 /Filter /DCTDecode",
                    info.Width, info.Height, info.Components == 1 ? "/DeviceGray" : "/DeviceRGB")
            };
        }

        private static PdfImageData DecodePng(byte[] bytes)
        {
            var png = PngImage.Load(bytes);
            return new PdfImageData
            {
                Width = png.Width,
                Height = png.Height,
                Data = PdfZlib.Compress(png.Pixels),
                Alpha = png.Alpha,
                Dictionary = string.Format(CultureInfo.InvariantCulture,
                    " /Type /XObject /Subtype /Image /Width {0} /Height {1} /ColorSpace {2} /BitsPerComponent 8 /Filter /FlateDecode",
                    png.Width, png.Height, png.Channels == 1 ? "/DeviceGray" : "/DeviceRGB")
            };
        }
    }

    /// <summary>从 JPEG 的 SOF 段读尺寸与通道数。</summary>
    internal sealed class JpegInfo
    {
        public int Width;
        public int Height;
        public int Components;

        public static JpegInfo Parse(byte[] data)
        {
            var result = new JpegInfo { Width = 1, Height = 1, Components = 3 };
            var i = 2;

            while (i + 9 < data.Length)
            {
                if (data[i] != 0xFF) { i++; continue; }
                var marker = data[i + 1];
                i += 2;

                if (marker == 0xD8 || marker == 0xD9) continue;
                if (marker >= 0xD0 && marker <= 0xD7) continue;

                var length = (data[i] << 8) | data[i + 1];
                if (length < 2) break;

                if ((marker >= 0xC0 && marker <= 0xC3) ||
                    (marker >= 0xC5 && marker <= 0xC7) ||
                    (marker >= 0xC9 && marker <= 0xCB) ||
                    (marker >= 0xCD && marker <= 0xCF))
                {
                    result.Components = data[i + 7];
                    result.Height = (data[i + 3] << 8) | data[i + 4];
                    result.Width = (data[i + 5] << 8) | data[i + 6];
                    return result;
                }

                i += length;
            }
            return result;
        }
    }
}
