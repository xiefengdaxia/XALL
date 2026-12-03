using System;
using System.Collections.Generic;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DW = DocumentFormat.OpenXml.Drawing.Wordprocessing;
using W = DocumentFormat.OpenXml.Wordprocessing;

namespace XAll.XWord
{
    /// <summary>一次渲染的共享上下文：宿主部件、图片来源、全局唯一的 drawing id。</summary>
    internal sealed class FillContext
    {
        private readonly Func<PartTypeInfo, ImagePart> _addImage;
        private uint _nextDrawingId;

        public FillContext(OpenXmlPart host, Func<PartTypeInfo, ImagePart> addImage,
            OpenXmlElement root, RenderOptions options)
        {
            Host = host;
            _addImage = addImage;
            Options = options ?? RenderOptions.Default;
            _nextDrawingId = MaxDrawingId(root) + 1;
        }

        public OpenXmlPart Host { get; private set; }

        public RenderOptions Options { get; private set; }

        public ImagePart AddImage(PartTypeInfo type)
        {
            return _addImage(type);
        }

        /// <summary>取下一个 docPr id（整篇文档唯一，否则 Word 会提醒修复）。</summary>
        public uint TakeDrawingId()
        {
            return _nextDrawingId++;
        }

        private static uint MaxDrawingId(OpenXmlElement root)
        {
            uint max = 0;
            if (root == null) return max;

            foreach (var props in root.Descendants<DW.DocProperties>())
            {
                if (props.Id != null && props.Id.Value > max) max = props.Id.Value;
            }
            return max;
        }
    }

    /// <summary>段落归属判断：避免把嵌套表格的段落当成外层行的内容。</summary>
    internal static class ElementScope
    {
        public static W.TableRow NearestRow(OpenXmlElement element)
        {
            if (element == null) return null;
            var parent = element.Parent;
            while (parent != null)
            {
                var row = parent as W.TableRow;
                if (row != null) return row;
                parent = parent.Parent;
            }
            return null;
        }

        public static bool InTable(OpenXmlElement element)
        {
            if (element == null) return false;
            var parent = element.Parent;
            while (parent != null)
            {
                if (parent is W.Table) return true;
                parent = parent.Parent;
            }
            return false;
        }

        public static bool HasTableAncestor(OpenXmlElement element)
        {
            return InTable(element);
        }

        /// <summary>直属该行的段落（不含嵌套表格里的段落）。</summary>
        public static List<W.Paragraph> OwnParagraphs(W.TableRow row)
        {
            var result = new List<W.Paragraph>();
            if (row == null) return result;

            foreach (var paragraph in row.Descendants<W.Paragraph>())
            {
                if (ReferenceEquals(NearestRow(paragraph), row)) result.Add(paragraph);
            }
            return result;
        }

        /// <summary>不在任何表格里的段落（正文/页眉/页脚）。</summary>
        public static List<W.Paragraph> LooseParagraphs(OpenXmlElement root)
        {
            var result = new List<W.Paragraph>();
            if (root == null) return result;

            foreach (var paragraph in root.Descendants<W.Paragraph>())
            {
                if (!InTable(paragraph)) result.Add(paragraph);
            }
            return result;
        }
    }
}
