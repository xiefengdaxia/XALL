using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Text;

namespace XAll.XPdf
{
    /// <summary>
    /// 极简 PDF 生成器：A4、自动换行、表格、JPEG 图片、页码。
    /// 不依赖任何第三方库；中文需要嵌入 TrueType 字体（PdfFont.FromFile）。
    /// </summary>
    public sealed class PdfDocument
    {
        public const double A4Width = 595.28;
        public const double A4Height = 841.89;

        private readonly double _width;
        private readonly double _height;
        private readonly List<PdfPage> _pages = new List<PdfPage>();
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
            AddPage();
        }

        public double MarginLeft { get; set; }
        public double MarginRight { get; set; }
        public double MarginTop { get; set; }
        public double MarginBottom { get; set; }
        public PdfFont Font { get; set; }
        public bool ShowPageNumbers { get; set; }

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
            Space(level <= 1 ? 8 : 4);
            Paragraph(text, size, 1.35);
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
                    DrawText(line, x, _y, fontSize);
                    _y -= leading;
                }
            }
        }

        public void WriteLine(string text, double fontSize)
        {
            var leading = fontSize * 1.5;
            EnsureSpace(leading);
            DrawText(text, MarginLeft, _y, fontSize);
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

            if (headers != null) DrawRow(headers, colWidths, fontSize, leading, padding, true);

            if (rows != null)
            {
                foreach (var row in rows)
                {
                    DrawRow(row, colWidths, fontSize, leading, padding, false);
                }
            }

            Space(8);
        }

        public void Image(byte[] jpeg, double width, double height)
        {
            if (jpeg == null || jpeg.Length == 0) throw new ArgumentException("图片为空。", "jpeg");
            if (width <= 0 || height <= 0) throw new ArgumentOutOfRangeException("width");

            EnsureSpace(height + 6);
            var name = "Im" + (++_imageCounter);
            _current.Images.Add(new PdfImage { Name = name, Data = jpeg });

            Append(string.Format(CultureInfo.InvariantCulture, "q {0:0.###} 0 0 {1:0.###} {2:0.###} {3:0.###} cm /{4} Do Q\n",
                width, height, MarginLeft, _y - height, name));
            _y -= height + 6;
        }

        public byte[] ToArray()
        {
            if (_pages.Count == 0) AddPage();

            var writer = new PdfObjectWriter();
            var pagesId = writer.Reserve();
            var catalogId = writer.Reserve();
            var fontId = Font.WriteFontObject(writer);

            var kids = new List<int>();
            for (var index = 0; index < _pages.Count; index++)
            {
                var page = _pages[index];
                var content = page.Content.ToString();

                if (ShowPageNumbers)
                {
                    var label = "第 " + (index + 1) + " 页 / 共 " + _pages.Count + " 页";
                    content += string.Format(CultureInfo.InvariantCulture,
                        "BT /F1 8 Tf 1 0 0 1 {0:0.##} 28 Td {1} Tj ET\n",
                        (_width - Font.Measure(label, 8)) / 2.0, Font.Encode(label));
                }

                var contentId = writer.AddStream(Encoding.ASCII.GetBytes(content), null);

                var resources = new StringBuilder();
                resources.Append("<< /Font << /F1 ").Append(fontId).Append(" 0 R >>");

                if (page.Images.Count > 0)
                {
                    resources.Append(" /XObject <<");
                    foreach (var image in page.Images)
                    {
                        var imageId = writer.AddStream(image.Data, BuildImageDictionary(image.Data));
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

            Append(string.Format(CultureInfo.InvariantCulture, "0.85 0.85 0.85 RG 0.6 w {0:0.###} {1:0.###} m {2:0.###} {1:0.###} l S\n",
                MarginLeft, bottom, MarginLeft + ContentWidth));
            Append(string.Format(CultureInfo.InvariantCulture, "0.85 0.85 0.85 RG 0.6 w {0:0.###} {1:0.###} m {0:0.###} {2:0.###} l S\n",
                MarginLeft, bottom, top));

            var x = MarginLeft;
            for (var i = 0; i < widths.Length; i++)
            {
                Append(string.Format(CultureInfo.InvariantCulture, "0.85 0.85 0.85 RG 0.6 w {0:0.###} {1:0.###} m {0:0.###} {2:0.###} l S\n",
                    x, bottom, top));

                var textY = top - padding - fontSize;
                foreach (var line in cellLines[i])
                {
                    DrawText(line, x + padding, textY, fontSize);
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

        private void DrawText(string text, double x, double y, double size)
        {
            if (string.IsNullOrEmpty(text)) return;
            Append(string.Format(CultureInfo.InvariantCulture,
                "BT /F1 {0:0.###} Tf 1 0 0 1 {1:0.###} {2:0.###} Tm {3} Tj ET\n",
                size, x, y, Font.Encode(text)));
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

        private static string BuildImageDictionary(byte[] jpeg)
        {
            var info = JpegInfo.Parse(jpeg);
            return string.Format(CultureInfo.InvariantCulture,
                " /Type /XObject /Subtype /Image /Width {0} /Height {1} /ColorSpace {2} /BitsPerComponent 8 /Filter /DCTDecode",
                info.Width, info.Height, info.Components == 1 ? "/DeviceGray" : "/DeviceRGB");
        }

        private sealed class PdfPage
        {
            public readonly StringBuilder Content = new StringBuilder();
            public readonly List<PdfImage> Images = new List<PdfImage>();
        }

        private sealed class PdfImage
        {
            public string Name;
            public byte[] Data;
            public int ObjectId;
        }
    }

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
