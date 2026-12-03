using System;
using System.IO;

namespace XAll.XWord
{
    /// <summary>
    /// 图片值。模板里段落只写 {{Photo}}，数据里给一个 XWordPicture，
    /// 渲染时会把这段文字换成图片。
    /// </summary>
    public sealed class XWordPicture
    {
        /// <summary>图片文件路径（与 Bytes 二选一，Bytes 优先）。</summary>
        public string Path { get; set; }

        /// <summary>图片字节（与 Path 二选一，Bytes 优先）。</summary>
        public byte[] Bytes { get; set; }

        /// <summary>可选：显示宽度（EMU，1 英寸 = 914400）。0 表示用默认 2 英寸。</summary>
        public long WidthEmu { get; set; }

        /// <summary>可选：显示高度（EMU）。0 表示用默认 1.5 英寸。</summary>
        public long HeightEmu { get; set; }

        /// <summary>浮动图片（文字环绕）而不是嵌入式图片。</summary>
        public bool IsFloating { get; set; }

        public XWordPicture() { }
        public XWordPicture(string path) { Path = path; }
        public XWordPicture(byte[] bytes) { Bytes = bytes; }

        public byte[] GetBytes()
        {
            if (Bytes != null) return Bytes;
            if (!string.IsNullOrEmpty(Path)) return File.ReadAllBytes(Path);
            throw new InvalidOperationException("XWordPicture 需要 Path 或 Bytes。");
        }
    }
}
