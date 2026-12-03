using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Text;
using DocumentFormat.OpenXml.Packaging;
using A = DocumentFormat.OpenXml.Drawing;
using P = DocumentFormat.OpenXml.Presentation;

namespace XAll.XSlide
{
    /// <summary>
    /// 内嵌附件：把 {{Attach}} 形状换成 p:oleObj（progId=Package），
    /// 双击时由 PowerPoint 调用本机程序打开。
    /// </summary>
    internal static class AttachmentFiller
    {
        private static readonly byte[] DefaultIcon = Convert.FromBase64String(
            "iVBORw0KGgoAAAANSUhEUgAAAGAAAABgCAYAAADimHc4AAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAAAJcEhZcwAADsMAAA7DAcdvqGQAAAGUSURBVHhe7dW9bcMwFEVhbeQVvIORNrO4yA7aIW3atG6zggsXGUMxBQIR6R8907KPi3OBr0mQh4CnUOecc85d2mrTr1dv/VaNju+Xn7Jt+dCgZtv8lG1LB6qDuo0BYAaAGQBmAJgBYAaAGQBmAJgBYAaAGQBmAJgBYAaAGQBmAJgBYAaAGQBmAJgBYAaAGQBmAJgBYAaAGQBmAJgBYAaAGQBmAJgBYAaAGQBGBPgedkN8h6/P/7/t9/mnafvh48rdXT/93YzibmzF/9XOACMDXJ4BriwdqA4GLPVQjwpQ330oA4wMEGSAculAdTDAABOv/RE++dA9JUBgvz/D+7k7tzPAyADnZ4CZpQPVwYClHspvgAHuZ4CRAYIMUC4dqA4GPCfA/CZ/X9wNbpkPsQFO7wZnAAM0BtCEAWAGgBkAZgCYAWAGgBkAZgCYAWAGgBkAZgCYAWAGgBkAZgCYAWAGgBkAZgCYAWAGgBkAZgCYAWAGgBkAZgCYAWAGgBkAZgDYnQE2/TodUaPj++WndM6511rX/QHZVWP1IEQtYQAAAABJRU5ErkJggg==");

        public static void Fill(SlidePart slidePart, P.Slide slide, ValueResolver resolver)
        {
            if (slidePart == null || slide == null || resolver == null) return;

            var shapes = new List<P.Shape>(slide.Descendants<P.Shape>());
            foreach (var shape in shapes)
            {
                var text = GetText(shape).Trim();
                if (!IsSingleTag(text)) continue;

                var key = text.Substring(2, text.Length - 4).Trim();
                var attachment = resolver.Resolve(key) as XSlideAttachment;
                if (attachment == null) continue;

                Replace(slidePart, slide, shape, attachment);
            }
        }

        private static void Replace(SlidePart slidePart, P.Slide slide, P.Shape shape, XSlideAttachment attachment)
        {
            long x = 0, y = 0, cx = 2743200, cy = 1371600;

            if (shape.ShapeProperties != null)
            {
                var transform = shape.ShapeProperties.GetFirstChild<A.Transform2D>();
                if (transform != null)
                {
                    if (transform.Offset != null)
                    {
                        if (transform.Offset.X != null) x = transform.Offset.X.Value;
                        if (transform.Offset.Y != null) y = transform.Offset.Y.Value;
                    }
                    if (transform.Extents != null)
                    {
                        if (transform.Extents.Cx != null && transform.Extents.Cx.Value > 0) cx = transform.Extents.Cx.Value;
                        if (transform.Extents.Cy != null && transform.Extents.Cy.Value > 0) cy = transform.Extents.Cy.Value;
                    }
                }
            }

            var fileName = string.IsNullOrEmpty(attachment.FileName) ? "attachment.bin" : attachment.FileName;
            var payload = attachment.GetBytes();
            var progId = string.IsNullOrEmpty(attachment.ProgId) ? "Package" : attachment.ProgId;

            byte[] objectBytes;
            if (attachment.IsPackage)
            {
                objectBytes = OlePackage.Build(payload, fileName, attachment.Path);
            }
            else
            {
                // 自定义 ProgID 要求输入本身就是 OLE 复合文档（.xls/.doc/.msg…）。
                if (!attachment.IsCompoundDocument(payload))
                {
                    throw new NotSupportedException(
                        "ProgId=" + progId + " 需要输入是 OLE 复合文档（例如 .xls/.doc），" +
                        "当前文件不是；zip 格式（.xlsx/.docx/.pptx）请使用默认的 ProgId=Package。");
                }
                objectBytes = payload;
            }

            var olePart = slidePart.AddNewPart<EmbeddedObjectPart>("application/vnd.openxmlformats-officedocument.oleObject");
            using (var stream = new MemoryStream(objectBytes))
            {
                olePart.FeedData(stream);
            }

            var iconBytes = attachment.IconBytes ?? DefaultIcon;
            var iconPart = slidePart.AddImagePart(ImagePartType.Png);
            using (var stream = new MemoryStream(iconBytes))
            {
                iconPart.FeedData(stream);
            }

            var oleId = slidePart.GetIdOfPart(olePart);
            var iconId = slidePart.GetIdOfPart(iconPart);
            var xml = BuildXml(NextShapeId(slide), x, y, cx, cy, oleId, iconId, fileName, progId);
            var frame = new P.GraphicFrame(xml);

            if (shape.Parent != null) shape.Parent.ReplaceChild(frame, shape);
        }

        private static string BuildXml(uint id, long x, long y, long cx, long cy,
            string oleId, string iconId, string label, string progId)
        {
            var name = Escape(label);
            var oleChoice = "<p:oleObj name=\"" + name + "\" showAsIcon=\"1\" r:id=\"" + oleId +
                            "\" imgW=\"" + cx + "\" imgH=\"" + cy + "\" progId=\"" + Escape(progId) +
                            "\"><p:embed/></p:oleObj>";

            var picture = "<p:pic><p:nvPicPr><p:cNvPr id=\"0\" name=\"\"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr>" +
                          "<p:blipFill><a:blip r:embed=\"" + iconId + "\"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>" +
                          "<p:spPr><a:xfrm><a:off x=\"" + x + "\" y=\"" + y + "\"/>" +
                          "<a:ext cx=\"" + cx + "\" cy=\"" + cy + "\"/></a:xfrm>" +
                          "<a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom></p:spPr></p:pic>";

            var oleFallback = "<p:oleObj name=\"" + name + "\" showAsIcon=\"1\" r:id=\"" + oleId +
                              "\" imgW=\"" + cx + "\" imgH=\"" + cy + "\" progId=\"" + Escape(progId) +
                              "\"><p:embed/>" +
                              picture + "</p:oleObj>";

            var sb = new StringBuilder();
            sb.Append("<p:graphicFrame xmlns:p=\"http://schemas.openxmlformats.org/presentationml/2006/main\"");
            sb.Append(" xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\"");
            sb.Append(" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">");
            sb.Append("<p:nvGraphicFramePr><p:cNvPr id=\"").Append(id.ToString(CultureInfo.InvariantCulture))
              .Append("\" name=\"").Append(name).Append("\"/>");
            sb.Append("<p:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect=\"1\"/></p:cNvGraphicFramePr>");
            sb.Append("<p:nvPr/></p:nvGraphicFramePr>");
            sb.Append("<p:xfrm><a:off x=\"").Append(x).Append("\" y=\"").Append(y).Append("\"/>");
            sb.Append("<a:ext cx=\"").Append(cx).Append("\" cy=\"").Append(cy).Append("\"/></p:xfrm>");
            sb.Append("<a:graphic><a:graphicData uri=\"http://schemas.openxmlformats.org/presentationml/2006/ole\">");
            sb.Append("<mc:AlternateContent xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\">");
            sb.Append("<mc:Choice Requires=\"v\" xmlns:v=\"urn:schemas-microsoft-com:vml\">").Append(oleChoice).Append("</mc:Choice>");
            sb.Append("<mc:Fallback>").Append(oleFallback).Append("</mc:Fallback>");
            sb.Append("</mc:AlternateContent>");
            sb.Append("</a:graphicData></a:graphic></p:graphicFrame>");
            return sb.ToString();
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

        private static string Escape(string value)
        {
            return (value ?? string.Empty)
                .Replace("&", "&amp;").Replace("<", "&lt;").Replace(">", "&gt;")
                .Replace("\"", "&quot;").Replace("'", "&apos;");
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
            var sb = new StringBuilder();
            foreach (var text in shape.Descendants<A.Text>()) sb.Append(text.Text);
            return sb.ToString();
        }
    }
}

