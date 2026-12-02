namespace XAll.XSlide
{
    /// <summary>
    /// 渲染选项。默认只做「全篇文本/表格/图片填充」；
    /// 设置 RepeatSlideIndex + RepeatKey 后，会把指定页当作“行模板”按数据复制。
    /// </summary>
    public sealed class SlideRenderOptions
    {
        /// <summary>从 1 开始的页序号；-1 表示不做页复制。</summary>
        public int RepeatSlideIndex { get; set; } = -1;

        /// <summary>数据里存列表的键，例如 "items"。</summary>
        public string RepeatKey { get; set; }

        /// <summary>
        /// 复制页里引用当前项的键，默认 "item"，所以模板里写 {{item.Name}}。
        /// 如果列表元素是字典/POCO，它的字段也会被平铺到根上（{{Name}} 也能用）。
        /// </summary>
        public string ItemKey { get; set; } = "item";

        /// <summary>渲染完成后是否删掉模板页本身，默认 true。</summary>
        public bool RemoveTemplateSlide { get; set; } = true;

        /// <summary>
        /// 表格每页最多几行；&gt;0 时启用「表格跨页续排」：
        /// 找到页内含 {{List.X}} 的表格，按行数切块，每块克隆一页填一段，模板页删除。
        /// 0（默认）= 不跨页，所有行挤在同一页。
        /// </summary>
        public int RowsPerSlide { get; set; }
    }
}
