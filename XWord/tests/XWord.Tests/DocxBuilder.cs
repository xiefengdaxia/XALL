using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using W = DocumentFormat.OpenXml.Wordprocessing;

namespace XWord.Tests
{
    /// <summary>测试用最小 docx 生成器（不依赖 Word）。</summary>
    internal static class DocxBuilder
    {
        public static byte[] Build(Action<W.Body> body, Action<W.Header> header = null, Action<W.Footer> footer = null)
        {
            var stream = new MemoryStream();

            using (var document = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
            {
                var mainPart = document.AddMainDocumentPart();
                mainPart.Document = new W.Document();
                var root = new W.Body();
                mainPart.Document.Append(root);

                if (body != null) body(root);

                var section = new W.SectionProperties();
                W.HeaderReference headerReference = null;
                W.FooterReference footerReference = null;

                if (header != null)
                {
                    var headerPart = mainPart.AddNewPart<HeaderPart>();
                    var element = new W.Header();
                    header(element);
                    headerPart.Header = element;

                    headerReference = new W.HeaderReference
                    {
                        Type = W.HeaderFooterValues.Default,
                        Id = mainPart.GetIdOfPart(headerPart)
                    };
                }

                if (footer != null)
                {
                    var footerPart = mainPart.AddNewPart<FooterPart>();
                    var element = new W.Footer();
                    footer(element);
                    footerPart.Footer = element;

                    footerReference = new W.FooterReference
                    {
                        Type = W.HeaderFooterValues.Default,
                        Id = mainPart.GetIdOfPart(footerPart)
                    };
                }

                if (headerReference != null) section.Append(headerReference);
                if (footerReference != null) section.Append(footerReference);
                section.Append(new W.PageSize { Width = 11906U, Height = 16838U });

                root.Append(section);
            }

            return stream.ToArray();
        }

        /// <summary>追加一个段落；每个字符串是一个 run，用来模拟 Word 拆标签的行为。</summary>
        public static void Paragraph(OpenXmlElement container, params string[] runs)
        {
            var paragraph = new W.Paragraph();

            foreach (var run in runs)
            {
                paragraph.Append(new W.Run(new W.Text(run) { Space = SpaceProcessingModeValues.Preserve }));
            }

            container.Append(paragraph);
        }

        /// <summary>加粗 run 的段落，用于验证「标签外的格式不被破坏」。</summary>
        public static void BoldParagraph(OpenXmlElement container, params string[] runs)
        {
            var paragraph = new W.Paragraph();

            foreach (var run in runs)
            {
                paragraph.Append(new W.Run(
                    new W.RunProperties(new W.Bold()),
                    new W.Text(run) { Space = SpaceProcessingModeValues.Preserve }));
            }

            container.Append(paragraph);
        }

        /// <summary>带边框、行高、单元格底纹的表格，用来验证克隆行保留样式。</summary>
        public static void Table(OpenXmlElement container, params string[][] rows)
        {
            var columns = 0;
            foreach (var row in rows) columns = Math.Max(columns, row.Length);

            var table = new W.Table();

            table.Append(new W.TableProperties(
                new W.TableWidth { Width = "4800", Type = W.TableWidthUnitValues.Dxa },
                new W.TableBorders(
                    new W.TopBorder { Val = W.BorderValues.Single, Size = 4U, Color = "000000" },
                    new W.LeftBorder { Val = W.BorderValues.Single, Size = 4U, Color = "000000" },
                    new W.BottomBorder { Val = W.BorderValues.Single, Size = 4U, Color = "000000" },
                    new W.RightBorder { Val = W.BorderValues.Single, Size = 4U, Color = "000000" },
                    new W.InsideHorizontalBorder { Val = W.BorderValues.Single, Size = 4U, Color = "000000" },
                    new W.InsideVerticalBorder { Val = W.BorderValues.Single, Size = 4U, Color = "000000" })));

            var grid = new W.TableGrid();
            for (var i = 0; i < columns; i++) grid.Append(new W.GridColumn { Width = "2400" });
            table.Append(grid);

            foreach (var row in rows)
            {
                var tableRow = new W.TableRow(new W.TableRowProperties(
                    new W.TableRowHeight { Val = 400U, HeightType = W.HeightRuleValues.AtLeast }));

                for (var i = 0; i < columns; i++)
                {
                    var value = i < row.Length ? row[i] : string.Empty;

                    tableRow.Append(new W.TableCell(
                        new W.TableCellProperties(
                            new W.TableCellWidth { Width = "2400", Type = W.TableWidthUnitValues.Dxa },
                            new W.Shading { Val = W.ShadingPatternValues.Clear, Fill = "D9D9D9" }),
                        new W.Paragraph(new W.Run(new W.Text(value) { Space = SpaceProcessingModeValues.Preserve }))));
                }

                table.Append(tableRow);
            }

            container.Append(table);
        }
    }

    /// <summary>读回输出，做断言用。</summary>
    internal static class DocxReader
    {
        public static string BodyText(byte[] docx)
        {
            return string.Join("\n", BodyParagraphs(docx));
        }

        public static List<string> BodyParagraphs(byte[] docx)
        {
            using (var stream = new MemoryStream(docx))
            using (var document = WordprocessingDocument.Open(stream, false))
            {
                return ParagraphTexts(document.MainDocumentPart.Document.Body);
            }
        }

        public static string HeaderText(byte[] docx)
        {
            using (var stream = new MemoryStream(docx))
            using (var document = WordprocessingDocument.Open(stream, false))
            {
                var part = document.MainDocumentPart.HeaderParts.FirstOrDefault();
                return part == null ? string.Empty : string.Join("\n", ParagraphTexts(part.Header));
            }
        }

        public static string FooterText(byte[] docx)
        {
            using (var stream = new MemoryStream(docx))
            using (var document = WordprocessingDocument.Open(stream, false))
            {
                var part = document.MainDocumentPart.FooterParts.FirstOrDefault();
                return part == null ? string.Empty : string.Join("\n", ParagraphTexts(part.Footer));
            }
        }

        public static int TableCount(byte[] docx)
        {
            using (var stream = new MemoryStream(docx))
            using (var document = WordprocessingDocument.Open(stream, false))
            {
                return document.MainDocumentPart.Document.Body.Descendants<W.Table>().Count();
            }
        }

        public static List<string[]> TableCells(byte[] docx, int tableIndex)
        {
            using (var stream = new MemoryStream(docx))
            using (var document = WordprocessingDocument.Open(stream, false))
            {
                var table = document.MainDocumentPart.Document.Body.Descendants<W.Table>().ElementAt(tableIndex);
                var rows = new List<string[]>();

                foreach (var row in table.Elements<W.TableRow>())
                {
                    var cells = new List<string>();
                    foreach (var cell in row.Elements<W.TableCell>())
                    {
                        var sb = new StringBuilder();
                        foreach (var text in cell.Descendants<W.Text>()) sb.Append(text.Text);
                        cells.Add(sb.ToString());
                    }
                    rows.Add(cells.ToArray());
                }
                return rows;
            }
        }

        /// <summary>每行第一个单元格的底纹填充色，用于确认克隆行保留了样式。</summary>
        public static List<string> TableShading(byte[] docx, int tableIndex)
        {
            using (var stream = new MemoryStream(docx))
            using (var document = WordprocessingDocument.Open(stream, false))
            {
                var table = document.MainDocumentPart.Document.Body.Descendants<W.Table>().ElementAt(tableIndex);
                var result = new List<string>();

                foreach (var row in table.Elements<W.TableRow>())
                {
                    var shading = row.Elements<W.TableCell>()
                        .First()
                        .TableCellProperties
                        .GetFirstChild<W.Shading>();
                    result.Add(shading == null ? null : shading.Fill.Value);
                }
                return result;
            }
        }

        public static int DrawingCount(byte[] docx)
        {
            using (var stream = new MemoryStream(docx))
            using (var document = WordprocessingDocument.Open(stream, false))
            {
                return document.MainDocumentPart.Document.Descendants<W.Drawing>().Count();
            }
        }

        public static int AnchorCount(byte[] docx)
        {
            using (var stream = new MemoryStream(docx))
            using (var document = WordprocessingDocument.Open(stream, false))
            {
                return document.MainDocumentPart.Document
                    .Descendants<DocumentFormat.OpenXml.Drawing.Wordprocessing.Anchor>().Count();
            }
        }

        public static List<string> ColorValues(byte[] docx)
        {
            var result = new List<string>();
            using (var stream = new MemoryStream(docx))
            using (var document = WordprocessingDocument.Open(stream, false))
            {
                foreach (var color in document.MainDocumentPart.Document.Descendants<W.Color>())
                {
                    result.Add(color.Val == null ? null : color.Val.Value);
                }
            }
            return result;
        }

        public static List<string> ShadingFills(byte[] docx)
        {
            var result = new List<string>();
            using (var stream = new MemoryStream(docx))
            using (var document = WordprocessingDocument.Open(stream, false))
            {
                foreach (var shading in document.MainDocumentPart.Document.Descendants<W.Shading>())
                {
                    result.Add(shading.Fill == null ? null : shading.Fill.Value);
                }
            }
            return result;
        }

        public static int HyperlinkCount(byte[] docx)
        {
            using (var stream = new MemoryStream(docx))
            using (var document = WordprocessingDocument.Open(stream, false))
            {
                return document.MainDocumentPart.Document.Descendants<W.Hyperlink>().Count();
            }
        }

        public static List<string> HyperlinkTargets(byte[] docx)
        {
            var result = new List<string>();
            using (var stream = new MemoryStream(docx))
            using (var document = WordprocessingDocument.Open(stream, false))
            {
                foreach (var link in document.MainDocumentPart.HyperlinkRelationships)
                {
                    result.Add(link.Uri == null ? null : link.Uri.ToString());
                }
            }
            return result;
        }

        public static int ParagraphCount(byte[] docx)
        {
            using (var stream = new MemoryStream(docx))
            using (var document = WordprocessingDocument.Open(stream, false))
            {
                return document.MainDocumentPart.Document.Body.Descendants<W.Paragraph>().Count();
            }
        }

        public static List<byte[]> Images(byte[] docx)
        {
            var result = new List<byte[]>();

            using (var stream = new MemoryStream(docx))
            using (var document = WordprocessingDocument.Open(stream, false))
            {
                foreach (var part in document.MainDocumentPart.ImageParts)
                {
                    using (var image = part.GetStream())
                    using (var buffer = new MemoryStream())
                    {
                        image.CopyTo(buffer);
                        result.Add(buffer.ToArray());
                    }
                }
            }
            return result;
        }

        /// <summary>段落里第一个 run 是否加粗，用于确认标签外的格式没被破坏。</summary>
        public static bool FirstRunBold(byte[] docx, int paragraphIndex)
        {
            using (var stream = new MemoryStream(docx))
            using (var document = WordprocessingDocument.Open(stream, false))
            {
                var paragraph = document.MainDocumentPart.Document.Body
                    .Descendants<W.Paragraph>().ElementAt(paragraphIndex);

                var run = paragraph.Elements<W.Run>().First();
                var properties = run.RunProperties;

                return properties != null && properties.Bold != null &&
                       (properties.Bold.Val == null || properties.Bold.Val.Value);
            }
        }

        /// <summary>所有 &lt;w:t&gt; 的 xml:space 状态（"preserve" 或 null），用于确认首尾空格被保留。</summary>
        public static List<string> TextSpaceValues(byte[] docx)
        {
            var result = new List<string>();

            using (var stream = new MemoryStream(docx))
            using (var document = WordprocessingDocument.Open(stream, false))
            {
                foreach (var text in document.MainDocumentPart.Document.Descendants<W.Text>())
                {
                    result.Add(text.Space != null && text.Space.Value == SpaceProcessingModeValues.Preserve
                        ? "preserve"
                        : null);
                }
            }
            return result;
        }

        private static List<string> ParagraphTexts(OpenXmlElement root)
        {
            var result = new List<string>();

            foreach (var paragraph in root.Descendants<W.Paragraph>())
            {
                var sb = new StringBuilder();
                foreach (var text in paragraph.Descendants<W.Text>()) sb.Append(text.Text);
                result.Add(sb.ToString());
            }
            return result;
        }
    }
}
