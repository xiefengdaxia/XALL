using System.Collections.Generic;
using A = DocumentFormat.OpenXml.Drawing;
using P = DocumentFormat.OpenXml.Presentation;

namespace XAll.XSlide
{
    /// <summary>
    /// 形状级超链接：形状里的文字正好是一个 {{Link}} 标签时，
    /// 把整块形状变成可点击区域（文字换成链接文字）。
    /// </summary>
    internal static class HyperlinkFiller
    {
        public static void Fill(P.Slide slide, ValueResolver resolver, HyperlinkContext links)
        {
            if (slide == null || resolver == null || links == null) return;

            var shapes = new List<P.Shape>(slide.Descendants<P.Shape>());
            foreach (var shape in shapes)
            {
                var text = GetText(shape).Trim();
                if (!IsSingleTag(text)) continue;

                var key = text.Substring(2, text.Length - 4).Trim();
                var link = resolver.Resolve(key) as XSlideHyperlink;
                if (link == null || string.IsNullOrEmpty(link.Url)) continue;

                var id = links.GetId(link.Url);
                if (id == null) continue;

                SetText(shape, link.Text ?? link.Url);
                AddClick(shape, id, link.Tooltip);
            }
        }

        private static void SetText(P.Shape shape, string text)
        {
            if (shape.TextBody == null) return;

            var paragraph = shape.TextBody.GetFirstChild<A.Paragraph>();
            if (paragraph == null)
            {
                paragraph = new A.Paragraph();
                shape.TextBody.Append(paragraph);
            }

            A.RunProperties properties = null;
            var firstRun = paragraph.GetFirstChild<A.Run>();
            if (firstRun != null && firstRun.RunProperties != null)
            {
                properties = (A.RunProperties)firstRun.RunProperties.CloneNode(true);
            }

            paragraph.RemoveAllChildren<A.Run>();
            var run = new A.Run();
            if (properties != null) run.Append(properties);
            run.Append(new A.Text(text ?? string.Empty));

            // a:p 的子元素顺序是 pPr → r/br/fld → endParaRPr，新 run 必须插在 endParaRPr 前面。
            var endProperties = paragraph.GetFirstChild<A.EndParagraphRunProperties>();
            if (endProperties != null) paragraph.InsertBefore(run, endProperties);
            else paragraph.Append(run);
        }

        private static void AddClick(P.Shape shape, string relationshipId, string tooltip)
        {
            if (shape.NonVisualShapeProperties == null) return;
            var properties = shape.NonVisualShapeProperties.NonVisualDrawingProperties;
            if (properties == null) return;

            var click = new A.HyperlinkOnClick { Id = relationshipId };
            if (!string.IsNullOrEmpty(tooltip)) click.Tooltip = tooltip;

            var extensionList = properties.GetFirstChild<A.ExtensionList>();
            if (extensionList != null) properties.InsertBefore(click, extensionList);
            else properties.Append(click);
        }

        private static bool IsSingleTag(string text)
        {
            return text.Length > 4 &&
                   text.StartsWith("{{", System.StringComparison.Ordinal) &&
                   text.EndsWith("}}", System.StringComparison.Ordinal) &&
                   text.IndexOf("}}", 2, System.StringComparison.Ordinal) == text.Length - 2;
        }

        private static string GetText(P.Shape shape)
        {
            var sb = new System.Text.StringBuilder();
            foreach (var text in shape.Descendants<A.Text>()) sb.Append(text.Text);
            return sb.ToString();
        }
    }
}
