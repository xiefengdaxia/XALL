using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using DocumentFormat.OpenXml.Packaging;
using A = DocumentFormat.OpenXml.Drawing;
using P = DocumentFormat.OpenXml.Presentation;

namespace XAll.XSlide
{
    /// <summary>
    /// 图片填充：模板里放一个文本形状，内容正好是 {{Photo}}，
    /// 渲染时把它替换成同位置、同尺寸的图片。
    /// </summary>
    internal static class PictureFiller
    {
        public static void Fill(SlidePart slidePart, P.Slide slide, ValueResolver resolver)
        {
            if (slidePart == null || slide == null || slide.CommonSlideData == null) return;

            var shapes = new List<P.Shape>();
            foreach (var shape in slide.Descendants<P.Shape>()) shapes.Add(shape);

            foreach (var shape in shapes)
            {
                var text = GetText(shape).Trim();
                if (!IsSingleTag(text)) continue;

                var key = text.Substring(2, text.Length - 4).Trim();
                var picture = resolver.Resolve(key) as XSlidePicture;
                if (picture == null) continue;

                Replace(slidePart, slide, shape, picture);
            }
        }

        private static void Replace(SlidePart slidePart, P.Slide slide, P.Shape shape, XSlidePicture picture)
        {
            long x = 0, y = 0, cx = 1828800, cy = 1371600; // 默认 2in x 1.5in

            if (shape.ShapeProperties != null)
            {
                var transform = shape.ShapeProperties.GetFirstChild<A.Transform2D>();
                if (transform != null)
                {
                    var offset = transform.Offset;
                    var extent = transform.Extents;
                    if (offset != null)
                    {
                        if (offset.X != null) x = offset.X.Value;
                        if (offset.Y != null) y = offset.Y.Value;
                    }
                    if (extent != null)
                    {
                        if (extent.Cx != null && extent.Cx.Value > 0) cx = extent.Cx.Value;
                        if (extent.Cy != null && extent.Cy.Value > 0) cy = extent.Cy.Value;
                    }
                }
            }

            var bytes = picture.GetBytes();
            var imagePart = slidePart.AddImagePart(DetectType(bytes));
            using (var stream = new MemoryStream(bytes))
            {
                imagePart.FeedData(stream);
            }

            var relationshipId = slidePart.GetIdOfPart(imagePart);
            var id = NextShapeId(slide);
            var xml = BuildPictureXml(id, relationshipId, x, y, cx, cy);
            var pic = new P.Picture(xml);

            if (shape.Parent != null)
            {
                shape.Parent.ReplaceChild(pic, shape);
            }
        }

        private static string BuildPictureXml(uint id, string relationshipId, long x, long y, long cx, long cy)
        {
            return
                "<p:pic xmlns:p=\"http://schemas.openxmlformats.org/presentationml/2006/main\"" +
                " xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\"" +
                " xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">" +
                "<p:nvPicPr><p:cNvPr id=\"" + id.ToString(CultureInfo.InvariantCulture) + "\" name=\"Picture " + id.ToString(CultureInfo.InvariantCulture) + "\"/>" +
                "<p:cNvPicPr><a:picLocks noChangeAspect=\"1\"/></p:cNvPicPr><p:nvPr/></p:nvPicPr>" +
                "<p:blipFill><a:blip r:embed=\"" + relationshipId + "\"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>" +
                "<p:spPr><a:xfrm><a:off x=\"" + x.ToString(CultureInfo.InvariantCulture) + "\" y=\"" + y.ToString(CultureInfo.InvariantCulture) + "\"/>" +
                "<a:ext cx=\"" + cx.ToString(CultureInfo.InvariantCulture) + "\" cy=\"" + cy.ToString(CultureInfo.InvariantCulture) + "\"/></a:xfrm>" +
                "<a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom></p:spPr></p:pic>";
        }

        private static uint NextShapeId(P.Slide slide)
        {
            uint max = 1;
            foreach (var props in slide.Descendants<P.NonVisualDrawingProperties>())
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

        private static string GetText(P.Shape shape)
        {
            var sb = new System.Text.StringBuilder();
            foreach (var text in shape.Descendants<A.Text>()) sb.Append(text.Text);
            return sb.ToString();
        }
    }
}
