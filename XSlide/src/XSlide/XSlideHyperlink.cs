namespace XAll.XSlide
{
    /// <summary>
    /// 超链接值。模板写 {{Link}}，数据给 XSlideHyperlink，渲染成可点击的文字/形状。
    /// </summary>
    public sealed class XSlideHyperlink
    {
        /// <summary>显示文字（形状整体作为链接时也用它替换形状文字）。</summary>
        public string Text { get; set; }

        /// <summary>目标地址（http/https/mailto/file 等绝对 URI）。</summary>
        public string Url { get; set; }

        /// <summary>鼠标悬停提示，可选。</summary>
        public string Tooltip { get; set; }

        public XSlideHyperlink() { }
        public XSlideHyperlink(string text, string url)
        {
            Text = text;
            Url = url;
        }
    }
}
