using System;
using System.IO;
using System.Linq;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;

namespace XAll.XExcel
{
    /// <summary>
    /// 共享字符串表清理：单元格已经改写成 InlineString，
    /// 这里把 SST 里残留的 {{...}} 也一并清掉，避免下游读取时再看到模板标签。
    /// </summary>
    internal static class SharedStringCleaner
    {
        public static void Clean(WorkbookPart workbookPart, ValueResolver resolver)
        {
            var part = workbookPart.SharedStringTablePart;
            if (part == null || part.SharedStringTable == null) return;

            foreach (var item in part.SharedStringTable.Elements<SharedStringItem>())
            {
                var text = CellText.TextOf(item);
                if (text.IndexOf("{{", StringComparison.Ordinal) < 0) continue;

                var replaced = InlineCondition.Apply(text, resolver);
                replaced = CellFiller.ReplaceTags(replaced, resolver);

                // 富文本 run 结构不好逐段替换，统一塌成一个纯文本节点。
                foreach (var child in item.ChildElements.ToList()) child.Remove();
                item.Append(new Text(replaced) { Space = SpaceProcessingModeValues.Preserve });
            }
        }
    }
}
