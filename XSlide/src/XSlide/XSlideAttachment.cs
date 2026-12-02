using System;
using System.IO;

namespace XAll.XSlide
{
    /// <summary>
    /// 内嵌附件。模板里写 {{Attach}}，数据给 XSlideAttachment，
    /// 渲染成 PowerPoint 的 OLE 对象（双击用本机程序打开）。
    /// </summary>
    public sealed class XSlideAttachment
    {
        /// <summary>显示名 / 图标文字，建议带扩展名，例如 "报告.xlsx"。</summary>
        public string FileName { get; set; }

        public string Path { get; set; }
        public byte[] Bytes { get; set; }

        /// <summary>可选：自定义图标（PNG）。不填用内置的通用文件图标。</summary>
        public byte[] IconBytes { get; set; }

        public XSlideAttachment() { }
        public XSlideAttachment(string path) { Path = path; FileName = System.IO.Path.GetFileName(path); }
        public XSlideAttachment(byte[] bytes, string fileName) { Bytes = bytes; FileName = fileName; }

        public byte[] GetBytes()
        {
            if (Bytes != null) return Bytes;
            if (!string.IsNullOrEmpty(Path)) return File.ReadAllBytes(Path);
            throw new InvalidOperationException("XSlideAttachment 需要 Path 或 Bytes。");
        }
    }
}
