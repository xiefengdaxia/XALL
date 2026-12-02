using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DW = DocumentFormat.OpenXml.Drawing.Wordprocessing;
using W = DocumentFormat.OpenXml.Wordprocessing;

namespace XAll.XWord
{
    /// <summary>
    /// 图片填充：模板段落里只写一个 {{Photo}}，渲染时把这段文字换成一张内联图片（Inline Drawing）。
    /// 段落自己的对齐/缩进（w:pPr）会保留，方便模板排版。
    /// </summary>
    internal static class PictureFiller
    {
        // 默认 2in x 1.5in（EMU）
        private const long DefaultWidth = 1828800L;
        private const long DefaultHeight = 1371600L;

        public static void Fill(OpenXmlPart host, Func<PartTypeInfo, ImagePart> addImage,
            OpenXmlElement root, ValueResolver resolver)
        {
            if (host == null || addImage == null || root == null || resolver == null) return;

            var paragraphs = new List<W.Paragraph>(root.Descendants<W.Paragraph>());

            foreach (var paragraph in paragraphs)
            {
                var text = TextFiller.GetText(paragraph).Trim();
                if (!IsSingleTag(text)) continue;

                var key = text.Substring(2, text.Length - 4).Trim();
                var picture = resolver.Resolve(key) as XWordPicture;
                if (picture == null) continue;

                Replace(host, addImage, root, paragraph, picture);
            }
        }

        private static void Replace(OpenXmlPart host, Func<PartTypeInfo, ImagePart> addImage,
            OpenXmlElement root, W.Paragraph paragraph, XWordPicture picture)
        {
            var bytes = picture.GetBytes();
            if (bytes == null || bytes.Length == 0) return;

            var imagePart = addImage(DetectType(bytes));
            using (var stream = new MemoryStream(bytes))
            {
                imagePart.FeedData(stream);
            }

            var relationshipId = host.GetIdOfPart(imagePart);
            var id = NextDrawingId(root);
            var width = picture.WidthEmu > 0 ? picture.WidthEmu : DefaultWidth;
            var height = picture.HeightEmu > 0 ? picture.HeightEmu : DefaultHeight;

            var run = new W.Run(BuildRunXml(id, relationshipId, width, height));

            // 先清掉占位文字（保留 w:pPr），再把图片放进去。
            foreach (var child in new List<OpenXmlElement>(paragraph.ChildElements))
            {
                if (child is W.ParagraphProperties) continue;
                child.Remove();
            }
            paragraph.Append(run);
        }

        private static string BuildRunXml(uint id, string relationshipId, long cx, long cy)
        {
            var numeric = id.ToString(CultureInfo.InvariantCulture);

            return
                "<w:r xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"" +
                " xmlns:wp=\"http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing\"" +
                " xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\"" +
                " xmlns:pic=\"http://schemas.openxmlformats.org/drawingml/2006/picture\"" +
                " xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">" +
                "<w:drawing><wp:inline distT=\"0\" distB=\"0\" distL=\"0\" distR=\"0\">" +
                "<wp:extent cx=\"" + cx.ToString(CultureInfo.InvariantCulture) + "\" cy=\"" + cy.ToString(CultureInfo.InvariantCulture) + "\"/>" +
                "<wp:effectExtent l=\"0\" t=\"0\" r=\"0\" b=\"0\"/>" +
                "<wp:docPr id=\"" + numeric + "\" name=\"Picture " + numeric + "\"/>" +
                "<wp:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect=\"1\"/></wp:cNvGraphicFramePr>" +
                "<a:graphic><a:graphicData uri=\"http://schemas.openxmlformats.org/drawingml/2006/picture\">" +
                "<pic:pic><pic:nvPicPr>" +
                "<pic:cNvPr id=\"" + numeric + "\" name=\"Picture " + numeric + "\"/>" +
                "<pic:cNvPicPr><a:picLocks noChangeAspect=\"1\"/></pic:cNvPicPr></pic:nvPicPr>" +
                "<pic:blipFill><a:blip r:embed=\"" + relationshipId + "\"/>" +
                "<a:stretch><a:fillRect/></a:stretch></pic:blipFill>" +
                "<pic:spPr><a:xfrm><a:off x=\"0\" y=\"0\"/>" +
                "<a:ext cx=\"" + cx.ToString(CultureInfo.InvariantCulture) + "\" cy=\"" + cy.ToString(CultureInfo.InvariantCulture) + "\"/></a:xfrm>" +
                "<a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom></pic:spPr>" +
                "</pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>";
        }

        private static uint NextDrawingId(OpenXmlElement root)
        {
            uint max = 0;
            foreach (var props in root.Descendants<DW.DocProperties>())
            {
                if (props.Id != null && props.Id.Value > max) max = props.Id.Value;
            }
            return max + 1;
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
