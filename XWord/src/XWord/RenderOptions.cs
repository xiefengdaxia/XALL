using System;

namespace XAll.XWord
{
    /// <summary>渲染选项。</summary>
    public sealed class RenderOptions
    {
        /// <summary>
        /// 标签在数据里找不到时抛 <see cref="TemplateKeyMissingException"/>。
        /// 默认 false：按空串处理，保持旧行为。
        /// </summary>
        public bool ThrowOnMissingKey { get; set; }

        /// <summary>条件为假时保留空段落（默认删除整段）。</summary>
        public bool KeepEmptyParagraph { get; set; }

        public static RenderOptions Default
        {
            get { return new RenderOptions(); }
        }
    }

    /// <summary>模板标签在数据里找不到。</summary>
    public sealed class TemplateKeyMissingException : Exception
    {
        public TemplateKeyMissingException(string key, string location)
            : base("模板标签找不到对应的数据：" + key + (string.IsNullOrEmpty(location) ? string.Empty : "（位置：" + location + "）"))
        {
            Key = key;
            Location = location;
        }

        public string Key { get; private set; }

        public string Location { get; private set; }
    }

    /// <summary>标签的值不是可写入文本的标量（例如 List、byte[]）。</summary>
    public sealed class TemplateValueNotSupportedException : Exception
    {
        public TemplateValueNotSupportedException(string key, Type valueType)
            : base("模板标签的值类型不支持：" + key + "（" + (valueType == null ? "null" : valueType.FullName) + "）")
        {
            Key = key;
            ValueType = valueType;
        }

        public string Key { get; private set; }

        public Type ValueType { get; private set; }
    }
}
