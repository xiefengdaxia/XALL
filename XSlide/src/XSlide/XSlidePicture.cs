using System;
using System.IO;

namespace XAll.XSlide
{
    /// <summary>
    /// 图片值。模板里写 {{Photo}}，数据里给一个 XSlidePicture，渲染时会把那个形状换成图片。
    /// </summary>
    public sealed class XSlidePicture
    {
        public string Path { get; set; }
        public byte[] Bytes { get; set; }

        /// <summary>可选：显式指定宽度（磅）。不填则用占位形状的宽度。</summary>
        public double? Width { get; set; }

        /// <summary>可选：显式指定高度（磅）。不填则用占位形状的高度。</summary>
        public double? Height { get; set; }

        public XSlidePicture() { }
        public XSlidePicture(string path) { Path = path; }
        public XSlidePicture(byte[] bytes) { Bytes = bytes; }

        public byte[] GetBytes()
        {
            if (Bytes != null) return Bytes;
            if (!string.IsNullOrEmpty(Path)) return File.ReadAllBytes(Path);
            throw new InvalidOperationException("XSlidePicture 需要 Path 或 Bytes。");
        }
    }
}
