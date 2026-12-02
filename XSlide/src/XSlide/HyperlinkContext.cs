using System;
using System.Collections.Generic;
using DocumentFormat.OpenXml.Packaging;

namespace XAll.XSlide
{
    /// <summary>
    /// 一页内的超链接关系缓存：同一个 URL 只建一条 relationship。
    /// </summary>
    internal sealed class HyperlinkContext
    {
        private readonly SlidePart _slidePart;
        private readonly Dictionary<string, string> _cache = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);

        public HyperlinkContext(SlidePart slidePart)
        {
            _slidePart = slidePart;
        }

        public string GetId(string url)
        {
            if (_slidePart == null || string.IsNullOrEmpty(url)) return null;

            string id;
            if (_cache.TryGetValue(url, out id)) return id;

            Uri uri;
            if (!Uri.TryCreate(url, UriKind.Absolute, out uri)) return null;

            id = _slidePart.AddHyperlinkRelationship(uri, true).Id;
            _cache[url] = id;
            return id;
        }
    }
}
