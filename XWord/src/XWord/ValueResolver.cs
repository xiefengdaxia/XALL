using System;
using System.Collections;
using System.Collections.Generic;
using System.Globalization;
using System.Reflection;

namespace XAll.XWord
{
    /// <summary>
    /// 数据解析器：支持 IDictionary（键名大小写不敏感）、POCO 属性/字段、多级路径 A.B.C。
    /// 标签可带格式后缀：{{Amount:N2}}、{{Date:yyyy/MM/dd}}。
    /// </summary>
    public sealed class ValueResolver
    {
        private readonly Dictionary<string, object> _values;
        private List<KeyValuePair<string, object>> _overrides;

        public ValueResolver(IDictionary<string, object> data)
        {
            _values = new Dictionary<string, object>(StringComparer.OrdinalIgnoreCase);
            if (data == null) return;

            foreach (var pair in data)
            {
                if (pair.Key == null) continue;
                _values[pair.Key] = pair.Value;
            }
        }

        /// <summary>根作用域的数据副本（只读用途）。</summary>
        public IDictionary<string, object> Values
        {
            get { return _values; }
        }

        /// <summary>标签找不到时的回调（key, 位置）。</summary>
        public Action<string, string> MissingKey { get; set; }

        // 内部构造：直接接管一个已建好的字典，避免作用域层层拷贝时重复握手。
        private ValueResolver(Dictionary<string, object> values)
        {
            _values = values;
        }

        /// <summary>按路径取值，取不到返回 null。</summary>
        public object Resolve(string path)
        {
            object value;
            TryResolve(path, out value);
            return value;
        }

        /// <summary>
        /// 按路径取值；返回「路径是否存在」。值本身可以是 null（例如 Items = null），
        /// 这时返回 true，用来区分「没有这个键」和「键存在但值为 null」。
        /// </summary>
        public bool TryResolve(string path, out object value)
        {
            value = null;
            if (string.IsNullOrEmpty(path)) return false;

            path = path.Trim();

            // 行循环作用域：{{Obj.Items.Name}} 这类嵌套列表键会命中前缀覆盖。
            if (_overrides != null)
            {
                foreach (var item in _overrides)
                {
                    if (path.Length == item.Key.Length &&
                        string.Equals(path, item.Key, StringComparison.OrdinalIgnoreCase))
                    {
                        value = item.Value;
                        return true;
                    }

                    if (path.Length > item.Key.Length &&
                        path.StartsWith(item.Key + ".", StringComparison.OrdinalIgnoreCase))
                    {
                        return TryDrillPath(item.Value, path.Substring(item.Key.Length + 1), out value);
                    }
                }
            }

            var segments = path.Split('.');
            object current;

            if (!_values.TryGetValue(segments[0].Trim(), out current)) return false;
            if (segments.Length == 1)
            {
                value = current;
                return true;
            }

            for (var i = 1; i < segments.Length; i++)
            {
                if (!TryDrill(current, segments[i].Trim(), out current)) return false;
            }

            value = current;
            return true;
        }

        /// <summary>解析带格式后缀的标签内容，例如 "Amount:N2"。</summary>
        public string ResolveTag(string tag)
        {
            return ResolveTag(tag, null);
        }

        /// <summary>解析带格式后缀的标签内容；标签缺失时可带位置信息抛异常。</summary>
        public string ResolveTag(string tag, string location)
        {
            string key, format;
            TagFormat.Split(tag, out key, out format);

            object value;
            if (!TryResolve(key, out value))
            {
                var handler = MissingKey;
                if (handler != null) handler(key, location);
                return string.Empty;
            }

            return TagFormat.Format(value, format, key);
        }

        /// <summary>
        /// 派生一个作用域（表格行复制用）：把 key 设成当前项，
        /// 如果当前项是字典/POCO，再把它的字段平铺到根部，方便写 {{Name}}。
        /// key 可以是多级路径（Obj.Items），此时 {{Obj.Items.Prop}} 也能解析。
        /// </summary>
        public ValueResolver With(string key, object value)
        {
            var scope = new Dictionary<string, object>(_values, StringComparer.OrdinalIgnoreCase);
            var overrides = _overrides == null
                ? new List<KeyValuePair<string, object>>()
                : new List<KeyValuePair<string, object>>(_overrides);

            if (!string.IsNullOrEmpty(key))
            {
                // 覆盖表按「最具体优先」排列，嵌套键放在最前面。
                overrides.Insert(0, new KeyValuePair<string, object>(key, value));

                // 单段键同时写回根字典，保持旧行为。
                if (key.IndexOf('.') < 0) scope[key] = value;
            }

            Flatten(value, scope);

            var resolver = new ValueResolver(scope);
            resolver._overrides = overrides;
            resolver.MissingKey = MissingKey;
            return resolver;
        }

        private static void Flatten(object value, Dictionary<string, object> scope)
        {
            var dictionary = value as IDictionary;
            if (dictionary != null)
            {
                foreach (DictionaryEntry entry in dictionary)
                {
                    if (entry.Key == null) continue;

                    var name = Convert.ToString(entry.Key, CultureInfo.InvariantCulture);
                    if (!string.IsNullOrEmpty(name) && !scope.ContainsKey(name)) scope[name] = entry.Value;
                }
                return;
            }

            if (value == null) return;

            foreach (var property in value.GetType().GetProperties(BindingFlags.Public | BindingFlags.Instance))
            {
                if (property.GetIndexParameters().Length != 0) continue;
                if (!scope.ContainsKey(property.Name)) scope[property.Name] = property.GetValue(value, null);
            }
        }

        /// <summary>沿路径走一步：字典按名字找键（忽略大小写），对象找属性/字段。</summary>
        internal static object Drill(object current, string name)
        {
            object value;
            TryDrill(current, name, out value);
            return value;
        }

        private static bool TryDrill(object current, string name, out object value)
        {
            value = null;
            if (current == null || string.IsNullOrEmpty(name)) return false;

            var dictionary = current as IDictionary;
            if (dictionary != null)
            {
                foreach (DictionaryEntry entry in dictionary)
                {
                    if (entry.Key == null) continue;

                    var key = Convert.ToString(entry.Key, CultureInfo.InvariantCulture);
                    if (string.Equals(key, name, StringComparison.OrdinalIgnoreCase))
                    {
                        value = entry.Value;
                        return true;
                    }
                }
                return false;
            }

            var type = current.GetType();
            const BindingFlags flags = BindingFlags.Public | BindingFlags.Instance | BindingFlags.IgnoreCase;

            var property = type.GetProperty(name, flags);
            if (property != null && property.GetIndexParameters().Length == 0)
            {
                value = property.GetValue(current, null);
                return true;
            }

            var field = type.GetField(name, flags);
            if (field != null)
            {
                value = field.GetValue(current);
                return true;
            }

            return false;
        }

        private static bool TryDrillPath(object current, string path, out object value)
        {
            value = current;
            var segments = path.Split('.');
            for (var i = 0; i < segments.Length; i++)
            {
                if (!TryDrill(value, segments[i].Trim(), out value)) return false;
            }
            return true;
        }

        /// <summary>把 POCO / 匿名对象 / 字典统一成字典（键名忽略大小写）。</summary>
        public static Dictionary<string, object> ToDictionary(object data)
        {
            var result = new Dictionary<string, object>(StringComparer.OrdinalIgnoreCase);
            if (data == null) return result;

            var dictionary = data as IDictionary;
            if (dictionary != null)
            {
                foreach (DictionaryEntry entry in dictionary)
                {
                    if (entry.Key == null) continue;
                    result[Convert.ToString(entry.Key, CultureInfo.InvariantCulture)] = entry.Value;
                }
                return result;
            }

            foreach (var property in data.GetType().GetProperties(BindingFlags.Public | BindingFlags.Instance))
            {
                if (property.GetIndexParameters().Length != 0) continue;
                result[property.Name] = property.GetValue(data, null);
            }
            return result;
        }
    }

    /// <summary>标签的「键:格式」拆分与取值格式化。</summary>
    public static class TagFormat
    {
        public static void Split(string tag, out string key, out string format)
        {
            key = (tag ?? string.Empty).Trim();
            format = null;

            // 取第一个冒号：键不会带冒号，格式串（HH:mm:ss）会带。
            var colon = key.IndexOf(':');
            if (colon > 0 && colon < key.Length - 1)
            {
                format = key.Substring(colon + 1);
                key = key.Substring(0, colon).Trim();
            }
        }

        public static string Format(object value, string format)
        {
            return Format(value, format, null);
        }

        public static string Format(object value, string format, string key)
        {
            if (value == null) return string.Empty;

            // 非标量（List / byte[] / Dictionary…）写进正文只会得到类型名，直接报错。
            if (IsCollection(value))
                throw new TemplateValueNotSupportedException(key, value.GetType());

            var text = value as string;
            if (text != null) return text;

            if (value is bool) return ((bool)value) ? "true" : "false";

            var formattable = value as IFormattable;
            if (formattable != null)
            {
                if (!string.IsNullOrEmpty(format))
                    return formattable.ToString(format, CultureInfo.CurrentCulture);

                if (value is DateTime)
                    return formattable.ToString("yyyy-MM-dd HH:mm:ss", CultureInfo.CurrentCulture);

                return formattable.ToString(null, CultureInfo.CurrentCulture);
            }

            return Convert.ToString(value, CultureInfo.CurrentCulture);
        }

        /// <summary>除 string 以外的 IEnumerable（含 byte[]、字典）都算集合。</summary>
        public static bool IsCollection(object value)
        {
            if (value == null || value is string) return false;
            return value is IEnumerable;
        }
    }
}
