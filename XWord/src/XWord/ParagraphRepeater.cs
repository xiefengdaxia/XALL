using System;
using System.Collections;
using System.Collections.Generic;
using DocumentFormat.OpenXml;
using W = DocumentFormat.OpenXml.Wordprocessing;

namespace XAll.XWord
{
    /// <summary>
    /// 标量列表的段落重复：正文里出现 {{Items}}（Items 是 string[] 之类）时，
    /// 按元素个数复制段落，每个元素填一段。空列表 / null 直接删掉段落。
    /// </summary>
    internal static class ParagraphRepeater
    {
        public static void Fill(OpenXmlElement root, ValueResolver resolver)
        {
            if (root == null || resolver == null) return;

            foreach (var paragraph in ElementScope.LooseParagraphs(root))
            {
                FillParagraph(paragraph, resolver);
            }
        }

        private static void FillParagraph(W.Paragraph paragraph, ValueResolver resolver)
        {
            var text = TextFiller.GetText(paragraph).Trim();
            if (!IsSingleTag(text)) return;

            string key, format;
            TagFormat.Split(text.Substring(2, text.Length - 4), out key, out format);

            object raw;
            if (!resolver.TryResolve(key, out raw)) return;

            var items = AsScalarList(raw);
            if (items == null) return;

            var parent = paragraph.Parent;
            if (parent == null) return;

            foreach (var item in items)
            {
                var clone = (W.Paragraph)paragraph.CloneNode(true);
                TextFiller.SetSingleRunText(clone, TagFormat.Format(item, format, key));
                parent.InsertBefore(clone, paragraph);
            }

            paragraph.Remove();
        }

        /// <summary>值必须是「标量元素」集合；空集合返回空列表，非列表 / null 返回 null。</summary>
        private static List<object> AsScalarList(object value)
        {
            if (value == null) return null;
            if (value is string || value is byte[] || value is IDictionary) return null;

            var enumerable = value as IEnumerable;
            if (enumerable == null) return null;

            var result = new List<object>();
            foreach (var item in enumerable)
            {
                if (item != null && (item is IEnumerable) && !(item is string)) return null;
                result.Add(item);
            }
            return result;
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
