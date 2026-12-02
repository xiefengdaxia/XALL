using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;

namespace XAll.XExcel
{
    /// <summary>
    /// 单元格文本读写。
    /// 读：兼容共享字符串（SharedStringTable）、内联字符串（InlineString）和普通 CellValue。
    /// 写：统一写 InlineString，避免维护共享字符串索引。
    /// </summary>
    internal static class CellText
    {
        public static string Read(Cell cell, SharedStringLookup sharedStrings)
        {
            if (cell == null) return null;

            var inline = cell.GetFirstChild<InlineString>();
            if (inline != null) return TextOf(inline);

            var value = cell.CellValue;
            if (value == null) return null;

            var dataType = cell.DataType;
            if (dataType != null && dataType.Value == CellValues.SharedString)
            {
                int index;
                if (int.TryParse(value.Text, NumberStyles.Integer, CultureInfo.InvariantCulture, out index))
                    return sharedStrings == null ? null : sharedStrings.Get(index);
                return null;
            }

            return value.Text;
        }

        public static void Write(Cell cell, string value)
        {
            value = value ?? string.Empty;

            // Cell 的子元素顺序是 f → v → is，先清掉旧的 v / is 再写。
            foreach (var child in cell.ChildElements.ToList())
            {
                if (child is CellValue || child is InlineString) child.Remove();
            }

            var text = new Text(value);
            if (value.Length > 0 && (char.IsWhiteSpace(value[0]) || char.IsWhiteSpace(value[value.Length - 1])))
                text.Space = SpaceProcessingModeValues.Preserve;

            cell.DataType = CellValues.InlineString;
            cell.InlineString = new InlineString(text);
        }

        /// <summary>把元素里的所有 &lt;t&gt; 拼起来（富文本 run 也能读）。</summary>
        public static string TextOf(OpenXmlElement element)
        {
            if (element == null) return string.Empty;

            var builder = new StringBuilder();
            foreach (var text in element.Descendants<Text>())
            {
                builder.Append(text.Text ?? string.Empty);
            }
            return builder.ToString();
        }

        /// <summary>把 "A1" 拆成行号 / 列号（都从 1 开始）。</summary>
        public static bool TryParseReference(string reference, out int row, out int column)
        {
            row = 0;
            column = 0;
            if (string.IsNullOrEmpty(reference)) return false;

            var letters = 0;
            while (letters < reference.Length && char.IsLetter(reference[letters])) letters++;

            var digits = 0;
            while (letters + digits < reference.Length && char.IsDigit(reference[letters + digits])) digits++;

            if (letters == 0 || digits == 0) return false;

            for (var i = 0; i < letters; i++)
            {
                var c = char.ToUpperInvariant(reference[i]);
                if (c < 'A' || c > 'Z') return false;
                column = column * 26 + (c - 'A' + 1);
            }

            return int.TryParse(reference.Substring(letters, digits), NumberStyles.Integer,
                CultureInfo.InvariantCulture, out row) && row > 0;
        }

        public static string ColumnName(int column)
        {
            var builder = new StringBuilder();
            while (column > 0)
            {
                var remainder = (column - 1) % 26;
                builder.Insert(0, (char)('A' + remainder));
                column = (column - 1) / 26;
            }
            return builder.ToString();
        }
    }

    /// <summary>共享字符串表快照：按索引取文本。</summary>
    internal sealed class SharedStringLookup
    {
        private readonly List<string> _items = new List<string>();

        public static SharedStringLookup Create(WorkbookPart workbookPart)
        {
            var lookup = new SharedStringLookup();

            var part = workbookPart.SharedStringTablePart;
            if (part == null || part.SharedStringTable == null) return lookup;

            foreach (var item in part.SharedStringTable.Elements<SharedStringItem>())
            {
                lookup._items.Add(CellText.TextOf(item));
            }
            return lookup;
        }

        public string Get(int index)
        {
            return index >= 0 && index < _items.Count ? _items[index] : null;
        }
    }
}
