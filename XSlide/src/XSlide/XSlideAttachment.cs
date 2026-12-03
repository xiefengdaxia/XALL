using System;
using System.IO;

namespace XAll.XSlide
{
    /// <summary>
    /// 内嵌附件。模板里写 {{Attach}}，数据给 XSlideAttachment，
    /// 渲染成 PowerPoint 的 OLE 对象（双击用本机程序打开）。
    /// 默认用 Package（任意文件都能包）；如果文件本身就是 OLE 复合文档（.xls/.doc/.msg 等），
    /// 可以把 ProgId 设为 "Excel.Sheet.8"、"Word.Document.8" 之类，PowerPoint 会按该类型激活。
    /// </summary>
    public sealed class XSlideAttachment
    {
        /// <summary>显示名 / 图标文字，建议带扩展名，例如 "报告.xlsx"。</summary>
        public string FileName { get; set; }

        public string Path { get; set; }
        public byte[] Bytes { get; set; }

        /// <summary>可选：自定义图标（PNG）。不填用内置的通用文件图标。</summary>
        public byte[] IconBytes { get; set; }

        /// <summary>
        /// OLE ProgID。默认 "Package"（把任意文件包成 Package 对象）。
        /// 设为其他值（如 Excel.Sheet.8 / Word.Document.8）时，输入必须是真正的
        /// OLE 复合文档（文件头 D0 CF 11 E0）；zip 格式的 .xlsx/.docx 不能这样用。
        /// </summary>
        public string ProgId { get; set; }

        public XSlideAttachment() { }

        public XSlideAttachment(string path)
        {
            Path = path;
            FileName = System.IO.Path.GetFileName(path);
        }

        public XSlideAttachment(byte[] bytes, string fileName)
        {
            Bytes = bytes;
            FileName = fileName;
        }

        public byte[] GetBytes()
        {
            if (Bytes != null) return Bytes;
            if (!string.IsNullOrEmpty(Path)) return File.ReadAllBytes(Path);
            throw new InvalidOperationException("XSlideAttachment 需要 Path 或 Bytes。");
        }

        internal bool IsPackage
        {
            get { return string.IsNullOrEmpty(ProgId) || string.Equals(ProgId, "Package", StringComparison.OrdinalIgnoreCase); }
        }

        internal bool IsCompoundDocument(byte[] bytes)
        {
            return bytes != null && bytes.Length >= 8 &&
                   bytes[0] == 0xD0 && bytes[1] == 0xCF && bytes[2] == 0x11 && bytes[3] == 0xE0 &&
                   bytes[4] == 0xA1 && bytes[5] == 0xB1 && bytes[6] == 0x1A && bytes[7] == 0xE1;
        }
    }
}
