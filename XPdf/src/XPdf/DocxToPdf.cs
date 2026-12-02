using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using W = DocumentFormat.OpenXml.Wordprocessing;

namespace XAll.XPdf
{
    /// <summary>
    /// DOCX → PDF：用 Word 模板（可由 XWord 先填充）走一遍流式排版，再输出 PDF。
    /// 支持：段落（字号/对齐/段后距）、表格、分页符；图片/页眉页脚/样式表暂不支持。
    /// </summary>
    public static class DocxToPdf
    {
        public static byte[] Convert(byte[] docx, PdfFont font)
        {
            return Convert(docx, font, PdfDocument.A4Width, PdfDocument.A4Height);
        }

        public static byte[] Convert(byte[] docx, PdfFont font, double width, double height)
        {
            if (docx == null) throw new ArgumentNullException("docx");

            var document = new PdfDocument(width, height);
            document.Font = font ?? new StandardPdfFont();

            using (var stream = new MemoryStream())
            {
                stream.Write(docx, 0, docx.Length);
                stream.Position = 0;

                using (var word = WordprocessingDocument.Open(stream, false))
                {
                    var body = word.MainDocumentPart.Document.Body;
                    if (body == null) return document.ToArray();

                    foreach (var element in body.ChildElements)
                    {
                        var paragraph = element as W.Paragraph;
                        if (paragraph != null)
                        {
                            RenderParagraph(document, paragraph);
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

        private static void RenderParagraph(PdfDocument document, W.Paragraph paragraph)
        {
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

            document.Paragraph(content, size, 1.5, alignment);
            if (after > 0) document.Space(after);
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
