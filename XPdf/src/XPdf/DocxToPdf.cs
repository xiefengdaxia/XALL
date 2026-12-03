using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using A = DocumentFormat.OpenXml.Drawing;
using DW = DocumentFormat.OpenXml.Drawing.Wordprocessing;
using W = DocumentFormat.OpenXml.Wordprocessing;

namespace XAll.XPdf
{
    /// <summary>
    /// DOCX → PDF：用 Word 模板（可由 XWord 先填充）走一遍流式排版，再输出 PDF。
    /// 支持：段落（字号/对齐/段后距/粗体/斜体/颜色）、表格、分页符、图片、
    /// 页眉页脚文本、页码。复杂版式（浮动对象、目录、脚注）仍是「流式近似」。
    /// </summary>
    public static class DocxToPdf
    {
        public static byte[] Convert(byte[] docx, PdfFont font)
        {
            return Convert(docx, font, PdfDocument.A4Width, PdfDocument.A4Height, true);
        }

        public static byte[] Convert(byte[] docx, PdfFont font, double width, double height)
        {
            return Convert(docx, font, width, height, true);
        }

        public static byte[] Convert(byte[] docx, PdfFont font, double width, double height, bool compress)
        {
            if (docx == null) throw new ArgumentNullException("docx");

            var document = new PdfDocument(width, height);
            document.Font = font ?? new StandardPdfFont();
            document.Compress = compress;

            using (var stream = new MemoryStream())
            {
                stream.Write(docx, 0, docx.Length);
                stream.Position = 0;

                using (var word = WordprocessingDocument.Open(stream, false))
                {
                    var mainPart = word.MainDocumentPart;
                    if (mainPart == null) return document.ToArray();

                    ApplyHeaderFooter(document, mainPart);

                    var body = mainPart.Document == null ? null : mainPart.Document.Body;
                    if (body == null) return document.ToArray();

                    foreach (var element in body.ChildElements)
                    {
                        var paragraph = element as W.Paragraph;
                        if (paragraph != null)
                        {
                            RenderParagraph(document, paragraph, mainPart);
                            continue;
                        }

                        var table = element as W.Table;
                        if (table != null)
                        {
                            RenderTable(document, table);
                        }
                    }
                }
            }

            return document.ToArray();
        }

        public static void Save(string outputPath, byte[] docx, PdfFont font)
        {
            File.WriteAllBytes(outputPath, Convert(docx, font));
        }

        private static void ApplyHeaderFooter(PdfDocument document, MainDocumentPart mainPart)
        {
            var header = JoinText(mainPart.HeaderParts.Select(p => p.Header));
            var footer = JoinText(mainPart.FooterParts.Select(p => p.Footer));

            if (!string.IsNullOrEmpty(header)) document.HeaderLeft = header;
            if (!string.IsNullOrEmpty(footer)) document.FooterLeft = footer;

            // 有自定义页脚时仍保留右侧页码。
            if (!string.IsNullOrEmpty(footer)) document.FooterRight = "第 {page} 页 / 共 {pages} 页";
        }

        private static string JoinText(IEnumerable<OpenXmlElement> roots)
        {
            var builder = new StringBuilder();
            foreach (var root in roots)
            {
                if (root == null) continue;
                var text = string.Join(" ", root.Descendants<W.Text>().Select(t => t.Text).ToArray()).Trim();
                if (text.Length > 0)
                {
                    if (builder.Length > 0) builder.Append("  ·  ");
                    builder.Append(text);
                }
            }
            return builder.ToString();
        }

        private static void RenderParagraph(PdfDocument document, W.Paragraph paragraph, MainDocumentPart mainPart)
        {
            // 行内图片：按 wp:extent 的尺寸嵌入。
            var blip = paragraph.Descendants<A.Blip>().FirstOrDefault();
            if (blip != null && blip.Embed != null && !string.IsNullOrEmpty(blip.Embed.Value))
            {
                RenderDrawing(document, paragraph, mainPart, blip);
                return;
            }

            var text = new StringBuilder();
            var pageBreak = false;

            foreach (var child in paragraph.Descendants())
            {
                var run = child as W.Text;
                if (run != null)
                {
                    text.Append(run.Text);
                    continue;
                }

                var br = child as W.Break;
                if (br != null && br.Type != null && br.Type.Value == BreakValues.Page) pageBreak = true;
            }

            if (pageBreak)
            {
                document.AddPage();
                if (text.Length == 0) return;
            }

            var content = text.ToString().TrimEnd();
            if (content.Length == 0)
            {
                document.Space(6);
                return;
            }

            var size = RunSize(paragraph);
            var alignment = ParagraphAlignment(paragraph);
            var after = ParagraphSpaceAfter(paragraph);
            var style = ParagraphStyle(paragraph);

            document.Paragraph(content, size, 1.5, alignment, style);
            if (after > 0) document.Space(after);
        }

        private static void RenderDrawing(PdfDocument document, W.Paragraph paragraph, MainDocumentPart mainPart,
            A.Blip blip)
        {
            OpenXmlPart part;
            try
            {
                part = mainPart.GetPartById(blip.Embed.Value);
            }
            catch (ArgumentOutOfRangeException)
            {
                return;
            }

            var imagePart = part as ImagePart;
            if (imagePart == null) return;

            byte[] bytes;
            using (var stream = imagePart.GetStream())
            using (var buffer = new MemoryStream())
            {
                stream.CopyTo(buffer);
                bytes = buffer.ToArray();
            }

            double width = 240, height = 160;
            var extent = paragraph.Descendants<DW.Extent>().FirstOrDefault();
            if (extent != null && extent.Cx != null && extent.Cy != null)
            {
                width = extent.Cx.Value / 12700.0;
                height = extent.Cy.Value / 12700.0;
            }

            // 图片不能超过版心宽度。
            if (width > document.ContentWidth)
            {
                height = height * document.ContentWidth / width;
                width = document.ContentWidth;
            }

            document.Image(bytes, width, height, PdfImageFit.Contain);
        }

        private static PdfTextStyle ParagraphStyle(W.Paragraph paragraph)
        {
            var style = new PdfTextStyle();

            var runProperties = paragraph.Descendants<RunProperties>().FirstOrDefault();
            if (runProperties == null) return style;

            if (runProperties.Bold != null &&
                (runProperties.Bold.Val == null || runProperties.Bold.Val.Value)) style.Bold = true;
            if (runProperties.Italic != null &&
                (runProperties.Italic.Val == null || runProperties.Italic.Val.Value)) style.Italic = true;
            if (runProperties.Underline != null &&
                runProperties.Underline.Val != null &&
                runProperties.Underline.Val.Value != UnderlineValues.None) style.Underline = true;

            var color = runProperties.Color;
            if (color != null && color.Val != null && !string.IsNullOrEmpty(color.Val.Value))
            {
                int rgb;
                if (int.TryParse(color.Val.Value, System.Globalization.NumberStyles.HexNumber,
                    System.Globalization.CultureInfo.InvariantCulture, out rgb)) style.Color = rgb;
            }

            return style;
        }

        private static double RunSize(W.Paragraph paragraph)
        {
            var properties = paragraph.ParagraphProperties;
            if (properties != null)
            {
                var style = properties.ParagraphStyleId;
                if (style != null && style.Val != null)
                {
                    var id = style.Val.Value ?? string.Empty;
                    if (id.StartsWith("Heading1", StringComparison.OrdinalIgnoreCase)) return 20;
                    if (id.StartsWith("Heading2", StringComparison.OrdinalIgnoreCase)) return 16;
                    if (id.StartsWith("Heading3", StringComparison.OrdinalIgnoreCase)) return 13;
                }
            }

            var runProperties = paragraph.Descendants<RunProperties>().FirstOrDefault();
            if (runProperties != null && runProperties.FontSize != null && runProperties.FontSize.Val != null)
            {
                double halfPoints;
                if (double.TryParse(runProperties.FontSize.Val.Value, out halfPoints) && halfPoints > 0)
                    return halfPoints / 2.0;
            }

            return 11;
        }

        private static PdfTextAlignment ParagraphAlignment(W.Paragraph paragraph)
        {
            var properties = paragraph.ParagraphProperties;
            if (properties == null || properties.Justification == null || properties.Justification.Val == null)
                return PdfTextAlignment.Left;

            var value = properties.Justification.Val.Value;
            if (value.Equals(JustificationValues.Center)) return PdfTextAlignment.Center;
            if (value.Equals(JustificationValues.Right)) return PdfTextAlignment.Right;
            if (value.Equals(JustificationValues.Both)) return PdfTextAlignment.Left;
            return PdfTextAlignment.Left;
        }

        private static double ParagraphSpaceAfter(W.Paragraph paragraph)
        {
            var properties = paragraph.ParagraphProperties;
            if (properties == null || properties.SpacingBetweenLines == null) return 0;
            var after = properties.SpacingBetweenLines.After;
            if (after == null) return 0;

            double twips;
            return double.TryParse(after.Value, out twips) ? twips / 20.0 : 0;
        }

        private static void RenderTable(PdfDocument document, W.Table table)
        {
            var rows = new List<string[]>();
            foreach (var row in table.Elements<W.TableRow>())
            {
                var cells = new List<string>();
                foreach (var cell in row.Elements<W.TableCell>())
                {
                    cells.Add(string.Join(" ", cell.Descendants<W.Text>().Select(t => t.Text).ToArray()).Trim());
                }
                rows.Add(cells.ToArray());
            }

            if (rows.Count == 0) return;

            var columns = rows.Max(r => r.Length);
            var headers = rows[0];
            var body = rows.Skip(1).ToList();

            document.Table(headers, body, Even(columns));
            document.Space(8);
        }

        private static double[] Even(int count)
        {
            var widths = new double[count];
            for (var i = 0; i < count; i++) widths[i] = 160;
            return widths;
        }
    }
}
