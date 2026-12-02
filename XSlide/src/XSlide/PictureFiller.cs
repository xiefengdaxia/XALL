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
            ApplySize(picture, shape, bytes, ref cx, ref cy);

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

        /// <summary>
        /// 计算最终图片尺寸：显式宽高优先；如果占位形状是「自动调整大小」的文本框
        /// （a:spAutoFit），PowerPoint 保存时会把高度压成文字高度，这里按图片比例还原高度。
        /// </summary>
        private static void ApplySize(XSlidePicture picture, P.Shape shape, byte[] bytes, ref long cx, ref long cy)
        {
            int imageWidth, imageHeight;
            var hasImageSize = TryGetImageSize(bytes, out imageWidth, out imageHeight);

            if (picture.Width.HasValue) cx = ToEmu(picture.Width.Value);
            if (picture.Height.HasValue) cy = ToEmu(picture.Height.Value);

            if (picture.Width.HasValue && picture.Height.HasValue) return;
            if (!hasImageSize || imageWidth <= 0 || imageHeight <= 0) return;

            if (!picture.Height.HasValue && IsAutoFit(shape))
            {
                cy = (long)Math.Round(cx * (double)imageHeight / imageWidth);
                return;
            }

            if (picture.Width.HasValue && !picture.Height.HasValue)
            {
                cy = (long)Math.Round(cx * (double)imageHeight / imageWidth);
            }
            else if (!picture.Width.HasValue && picture.Height.HasValue)
            {
                cx = (long)Math.Round(cy * (double)imageWidth / imageHeight);
            }
        }

        private static bool IsAutoFit(P.Shape shape)
        {
            if (shape.TextBody == null) return false;
            var body = shape.TextBody.BodyProperties;
            return body != null && body.GetFirstChild<A.ShapeAutoFit>() != null;
        }

        private static long ToEmu(double points)
        {
            return (long)Math.Round(points * 12700.0);
        }

        private static bool TryGetImageSize(byte[] bytes, out int width, out int height)
        {
            width = 0;
            height = 0;
            if (bytes == null || bytes.Length < 10) return false;

            // PNG
            if (bytes[0] == 0x89 && bytes[1] == 0x50 && bytes[2] == 0x4E && bytes[3] == 0x47 && bytes.Length >= 24)
            {
                width = (bytes[16] << 24) | (bytes[17] << 16) | (bytes[18] << 8) | bytes[19];
                height = (bytes[20] << 24) | (bytes[21] << 16) | (bytes[22] << 8) | bytes[23];
                return width > 0 && height > 0;
            }

            // GIF
            if (bytes[0] == 0x47 && bytes[1] == 0x49 && bytes[2] == 0x46)
            {
                width = bytes[6] | (bytes[7] << 8);
                height = bytes[8] | (bytes[9] << 8);
                return width > 0 && height > 0;
            }

            // BMP
            if (bytes[0] == 0x42 && bytes[1] == 0x4D && bytes.Length >= 26)
            {
                width = Math.Abs(bytes[18] | (bytes[19] << 8) | (bytes[20] << 16) | (bytes[21] << 24));
                height = Math.Abs(bytes[22] | (bytes[23] << 8) | (bytes[24] << 16) | (bytes[25] << 24));
                return width > 0 && height > 0;
            }

            // JPEG
            if (bytes[0] == 0xFF && bytes[1] == 0xD8)
            {
                var i = 2;
                while (i + 9 < bytes.Length)
                {
                    if (bytes[i] != 0xFF) { i++; continue; }
                    var marker = bytes[i + 1];
                    i += 2;
                    if (marker == 0xD8 || marker == 0xD9 || (marker >= 0xD0 && marker <= 0xD7)) continue;

                    var length = (bytes[i] << 8) | bytes[i + 1];
                    if (length < 2) break;

                    if ((marker >= 0xC0 && marker <= 0xC3) || (marker >= 0xC5 && marker <= 0xC7) ||
                        (marker >= 0xC9 && marker <= 0xCB) || (marker >= 0xCD && marker <= 0xCF))
                    {
                        height = (bytes[i + 3] << 8) | bytes[i + 4];
                        width = (bytes[i + 5] << 8) | bytes[i + 6];
                        return width > 0 && height > 0;
                    }
                    i += length;
                }
            }

            return false;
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
