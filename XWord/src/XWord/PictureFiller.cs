using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using W = DocumentFormat.OpenXml.Wordprocessing;

namespace XAll.XWord
{
    /// <summary>
    /// 图片填充：模板段落里只写一个 {{Photo}}，渲染时把这段文字换成一张图片。
    /// 段落自己的对齐/缩进（w:pPr）会保留；表格行里可以逐行给不同图片。
    /// </summary>
    internal static class PictureFiller
    {
        // 默认 2in x 1.5in（EMU）
        private const long DefaultWidth = 1828800L;
        private const long DefaultHeight = 1371600L;

        /// <summary>扫描整篇（正文/页眉/页脚）；已经处理过的行不会重复命中。</summary>
        public static void Fill(OpenXmlElement root, ValueResolver resolver, FillContext context)
        {
            if (root == null || resolver == null || context == null) return;

            foreach (var paragraph in new List<W.Paragraph>(root.Descendants<W.Paragraph>()))
            {
                Process(paragraph, resolver, context);
            }
        }

        /// <summary>只处理直属该表格行的段落（行作用域解析 {{Items.Photo}}）。</summary>
        public static void FillRow(W.TableRow row, ValueResolver resolver, FillContext context)
        {
            if (row == null || resolver == null || context == null) return;

            foreach (var paragraph in ElementScope.OwnParagraphs(row))
            {
                Process(paragraph, resolver, context);
            }
        }

        private static void Process(W.Paragraph paragraph, ValueResolver resolver, FillContext context)
        {
            var text = TextFiller.GetText(paragraph).Trim();
            if (!IsSingleTag(text)) return;

            var key = text.Substring(2, text.Length - 4).Trim();
            var picture = resolver.Resolve(key) as XWordPicture;
            if (picture == null) return;

            Replace(paragraph, picture, context);
        }

        private static void Replace(W.Paragraph paragraph, XWordPicture picture, FillContext context)
        {
            var bytes = picture.GetBytes();
            if (bytes == null || bytes.Length == 0) return;

            var imagePart = context.AddImage(DetectType(bytes));
            using (var stream = new MemoryStream(bytes))
            {
                imagePart.FeedData(stream);
            }

            var relationshipId = context.Host.GetIdOfPart(imagePart);
            var id = context.TakeDrawingId();
            var width = picture.WidthEmu > 0 ? picture.WidthEmu : DefaultWidth;
            var height = picture.HeightEmu > 0 ? picture.HeightEmu : DefaultHeight;

            var run = new W.Run(BuildRunXml(id, relationshipId, width, height, picture.IsFloating));

            // 先清掉占位文字（保留 w:pPr），再把图片放进去。
            foreach (var child in new List<OpenXmlElement>(paragraph.ChildElements))
            {
                if (child is W.ParagraphProperties) continue;
                child.Remove();
            }
            paragraph.Append(run);
        }

        private static string BuildRunXml(uint id, string relationshipId, long cx, long cy, bool floating)
        {
            var numeric = id.ToString(CultureInfo.InvariantCulture);
            var extent = "<wp:extent cx=\"" + cx.ToString(CultureInfo.InvariantCulture) +
                         "\" cy=\"" + cy.ToString(CultureInfo.InvariantCulture) + "\"/>";
            var docPr = "<wp:docPr id=\"" + numeric + "\" name=\"Picture " + numeric + "\"/>";
            var framePr = "<wp:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect=\"1\"/></wp:cNvGraphicFramePr>";

            var graphic =
                "<a:graphic><a:graphicData uri=\"http://schemas.openxmlformats.org/drawingml/2006/picture\">" +
                "<pic:pic><pic:nvPicPr>" +
                "<pic:cNvPr id=\"" + numeric + "\" name=\"Picture " + numeric + "\"/>" +
                "<pic:cNvPicPr><a:picLocks noChangeAspect=\"1\"/></pic:cNvPicPr></pic:nvPicPr>" +
                "<pic:blipFill><a:blip r:embed=\"" + relationshipId + "\"/>" +
                "<a:stretch><a:fillRect/></a:stretch></pic:blipFill>" +
                "<pic:spPr><a:xfrm><a:off x=\"0\" y=\"0\"/>" +
                "<a:ext cx=\"" + cx.ToString(CultureInfo.InvariantCulture) +
                "\" cy=\"" + cy.ToString(CultureInfo.InvariantCulture) + "\"/></a:xfrm>" +
                "<a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom></pic:spPr>" +
                "</pic:pic></a:graphicData></a:graphic>";

            string drawing;
            if (floating)
            {
                drawing = "<w:drawing><wp:anchor distT=\"0\" distB=\"0\" distL=\"114300\" distR=\"114300\"" +
                          " simplePos=\"0\" relativeHeight=\"251658240\" behindDoc=\"0\" locked=\"0\"" +
                          " layoutInCell=\"1\" allowOverlap=\"1\">" +
                          "<wp:simplePos x=\"0\" y=\"0\"/>" +
                          "<wp:positionH relativeFrom=\"column\"><wp:posOffset>0</wp:posOffset></wp:positionH>" +
                          "<wp:positionV relativeFrom=\"paragraph\"><wp:posOffset>0</wp:posOffset></wp:positionV>" +
                          extent + "<wp:effectExtent l=\"0\" t=\"0\" r=\"0\" b=\"0\"/>" +
                          "<wp:wrapSquare wrapText=\"bothSides\"/>" + docPr + framePr + graphic +
                          "</wp:anchor></w:drawing>";
            }
            else
            {
                drawing = "<w:drawing><wp:inline distT=\"0\" distB=\"0\" distL=\"0\" distR=\"0\">" +
                          extent + "<wp:effectExtent l=\"0\" t=\"0\" r=\"0\" b=\"0\"/>" +
                          docPr + framePr + graphic + "</wp:inline></w:drawing>";
            }

            return
                "<w:r xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"" +
                " xmlns:wp=\"http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing\"" +
                " xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\"" +
                " xmlns:pic=\"http://schemas.openxmlformats.org/drawingml/2006/picture\"" +
                " xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">" +
                drawing + "</w:r>";
        }

        private static PartTypeInfo DetectType(byte[] bytes)
        {
            if (bytes != null && bytes.Length >= 4)
            {
                if (bytes[0] == 0x89 && bytes[1] == 0x50 && bytes[2] == 0x4E && bytes[3] == 0x47) return ImagePartType.Png;
                if (bytes[0] == 0x47 && bytes[1] == 0x49 && bytes[2] == 0x46) return ImagePartType.Gif;
                if (bytes[0] == 0x42 && bytes[1] == 0x4D) return ImagePartType.Bmp;
                if (bytes[0] == 0xFF && bytes[1] == 0xD8) return ImagePartType.Jpeg;
            }
            return ImagePartType.Jpeg;
        }

        private static bool IsSingleTag(string text)
        {
            return text.Length > 4 &&
                   text.StartsWith("{{", StringComparison.Ordinal) &&
                   text.EndsWith("}}", StringComparison.Ordinal) &&
                   text.IndexOf("}}", 2, StringComparison.Ordinal) == text.Length - 2;
        }
    }
}
