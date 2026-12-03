using System;
using System.Collections.Generic;
using DocumentFormat.OpenXml;
using W = DocumentFormat.OpenXml.Wordprocessing;

namespace XAll.XWord
{
    /// <summary>
    /// 富文本值：整段只有一个标签时，把段落换成彩色 run 或超链接。
    /// （混在句子中间的标签仍按普通文本处理，只保证不破坏周边格式。）
    /// </summary>
    internal static class RichTextFiller
    {
        public static void Fill(OpenXmlElement root, ValueResolver resolver, FillContext context)
        {
            if (root == null || resolver == null || context == null) return;

            foreach (var paragraph in new List<W.Paragraph>(root.Descendants<W.Paragraph>()))
            {
                FillParagraph(paragraph, resolver, context);
            }
        }

        private static void FillParagraph(W.Paragraph paragraph, ValueResolver resolver, FillContext context)
        {
            var text = TextFiller.GetText(paragraph).Trim();
            if (!IsSingleTag(text)) return;

            string key, format;
            TagFormat.Split(text.Substring(2, text.Length - 4), out key, out format);

            object value;
            if (!resolver.TryResolve(key, out value)) return;

            var color = value as XWordColorText;
            if (color != null)
            {
                ReplaceWithRun(paragraph, BuildRun(color));
                return;
            }

            var link = value as XWordHyperLink;
            if (link != null && !string.IsNullOrEmpty(link.Url))
            {
                ReplaceWithHyperlink(paragraph, link, context);
            }
        }

        private static W.Run BuildRun(XWordColorText color)
        {
            var properties = new W.RunProperties();

            var font = NormalizeHex(color.FontColor);
            if (font != null)
            {
                properties.Append(new W.Color { Val = font });
            }

            var fill = NormalizeHex(color.HighlightColor);
            if (fill != null)
            {
                properties.Append(new W.Shading {
                    Val = W.ShadingPatternValues.Clear,
                    Fill = fill
                });
            }

            var run = new W.Run();
            if (properties.ChildElements.Count > 0) run.Append(properties);
            run.Append(new W.Text(color.Text ?? string.Empty) { Space = SpaceProcessingModeValues.Preserve });
            return run;
        }

        private static void ReplaceWithHyperlink(W.Paragraph paragraph, XWordHyperLink link, FillContext context)
        {
            Uri uri;
            if (!Uri.TryCreate(link.Url, UriKind.Absolute, out uri)) return;

            var relationship = context.Host.AddHyperlinkRelationship(uri, true);

            var runProperties = new W.RunProperties(new W.RunStyle { Val = "Hyperlink" });
            var run = new W.Run(runProperties,
                new W.Text(link.Text ?? link.Url) { Space = SpaceProcessingModeValues.Preserve });

            var hyperlink = new W.Hyperlink { Id = relationship.Id, History = true };
            hyperlink.Append(run);

            ReplaceParagraphContent(paragraph, hyperlink);
        }

        private static void ReplaceWithRun(W.Paragraph paragraph, W.Run run)
        {
            ReplaceParagraphContent(paragraph, run);
        }

        private static void ReplaceParagraphContent(W.Paragraph paragraph, OpenXmlElement content)
        {
            foreach (var child in new List<OpenXmlElement>(paragraph.ChildElements))
            {
                if (child is W.ParagraphProperties) continue;
                child.Remove();
            }
            paragraph.Append(content);
        }

        private static string NormalizeHex(string value)
        {
            if (string.IsNullOrEmpty(value)) return null;
            var hex = value.Trim().TrimStart('#');
            if (hex.Length != 6) return null;

            for (var i = 0; i < hex.Length; i++)
            {
                if (!Uri.IsHexDigit(hex[i])) return null;
            }
            return hex.ToUpperInvariant();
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
