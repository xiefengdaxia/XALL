namespace XAll.XWord
{
    /// <summary>
    /// 彩色文字值：模板段落里只写一个 {{Title}}，数据给 XWordColorText，
    /// 渲染成带字体色 / 高亮底色的 run。
    /// </summary>
    public sealed class XWordColorText
    {
        public XWordColorText() { }

        public XWordColorText(string text)
        {
            Text = text;
        }

        public XWordColorText(string text, string fontColor, string highlightColor)
        {
            Text = text;
            FontColor = fontColor;
            HighlightColor = highlightColor;
        }

        public string Text { get; set; }

        /// <summary>字体颜色，例如 "#EB70AB" 或 "EB70AB"。</summary>
        public string FontColor { get; set; }

        /// <summary>高亮/底纹颜色，例如 "#A56ABE"。</summary>
        public string HighlightColor { get; set; }
    }

    /// <summary>
    /// 超链接值：模板段落里只写一个 {{Link}}，数据给 XWordHyperLink。
    /// </summary>
    public sealed class XWordHyperLink
    {
        public XWordHyperLink() { }

        public XWordHyperLink(string text, string url)
        {
            Text = text;
            Url = url;
        }

        public string Text { get; set; }

        public string Url { get; set; }
    }
}
