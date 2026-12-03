using System;
using System.Collections;
using System.Collections.Generic;
using System.Globalization;
using System.Reflection;

namespace XAll.XExcel
{
    /// <summary>
    /// 数据解析器：支持 IDictionary（大小写不敏感）、POCO 属性/字段、多级路径 A.B.C。
    /// 标签可带格式：{{Amount:N2}}、{{Date:yyyy/MM/dd}}。
    /// </summary>
    public sealed class ValueResolver
    {
        private readonly Dictionary<string, object> _root;
        private List<KeyValuePair<string, object>> _overrides;

        public ValueResolver(IDictionary<string, object> data)
        {
            _root = new Dictionary<string, object>(StringComparer.OrdinalIgnoreCase);
            if (data != null)
            {
                foreach (var kv in data)
                {
                    if (kv.Key != null) _root[kv.Key] = kv.Value;
                }
            }
        }

        public IDictionary<string, object> Root
        {
            get { return _root; }
        }

        /// <summary>标签找不到时的回调（key, 位置）。</summary>
        public Action<string, string> MissingKey { get; set; }

        public object Resolve(string path)
        {
            object value;
            TryResolve(path, out value);
            return value;
        }

        /// <summary>
        /// 按路径取值；返回「路径是否存在」。值本身可以是 null，
        /// 用来区分「没有这个键」和「键存在但值为 null」。
        /// </summary>
        public bool TryResolve(string path, out object value)
        {
            value = null;
            if (string.IsNullOrEmpty(path)) return false;

            path = path.Trim();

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

            var parts = path.Split('.');
            object current;
            if (!_root.TryGetValue(parts[0].Trim(), out current)) return false;
            if (parts.Length == 1)
            {
                value = current;
                return true;
            }

            for (var i = 1; i < parts.Length; i++)
            {
                if (!TryStep(current, parts[i].Trim(), out current)) return false;
            }

            value = current;
            return true;
        }

        private static bool TryDrillPath(object current, string path, out object value)
        {
            value = current;
            var parts = path.Split('.');
            for (var i = 0; i < parts.Length; i++)
            {
                if (!TryStep(value, parts[i].Trim(), out value)) return false;
            }
            return true;
        }

        public string ResolveTag(string tag)
        {
            return ResolveTag(tag, null);
        }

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

        /// <summary>取标签的原始值与格式串（单标签单元格走类型化写入时用）。</summary>
        public bool TryResolveTag(string tag, string location, out object value, out string format)
        {
            string key;
            TagFormat.Split(tag, out key, out format);

            if (!TryResolve(key, out value))
            {
                var handler = MissingKey;
                if (handler != null) handler(key, location);
                format = null;
                return false;
            }
            return true;
        }

        /// <summary>基于当前数据派生一个作用域（用于表格行循环）。</summary>
        public ValueResolver With(string key, object value)
        {
            var copy = new Dictionary<string, object>(_root, StringComparer.OrdinalIgnoreCase);
            var overrides = _overrides == null
                ? new List<KeyValuePair<string, object>>()
                : new List<KeyValuePair<string, object>>(_overrides);

            if (!string.IsNullOrEmpty(key))
            {
                overrides.Insert(0, new KeyValuePair<string, object>(key, value));
                if (key.IndexOf('.') < 0) copy[key] = value;
            }

            // 列表元素是字典/POCO 时，把字段平铺到根部，方便直接写 {{Name}}
            var dict = value as IDictionary;
            if (dict != null)
            {
                foreach (DictionaryEntry entry in dict)
                {
                    if (entry.Key == null) continue;
                    var name = Convert.ToString(entry.Key, CultureInfo.InvariantCulture);
                    if (!copy.ContainsKey(name)) copy[name] = entry.Value;
                }
            }
            else if (value != null)
            {
                foreach (var prop in value.GetType().GetProperties(BindingFlags.Public | BindingFlags.Instance))
                {
                    if (prop.GetIndexParameters().Length != 0) continue;
                    if (!copy.ContainsKey(prop.Name)) copy[prop.Name] = prop.GetValue(value, null);
                }
            }

            var resolver = new ValueResolver(copy);
            resolver._overrides = overrides;
            resolver.MissingKey = MissingKey;
            return resolver;
        }

        internal static object Step(object current, string name)
        {
            object value;
            TryStep(current, name, out value);
            return value;
        }

        private static bool TryStep(object current, string name, out object value)
        {
            value = null;
            if (current == null || string.IsNullOrEmpty(name)) return false;

            var dict = current as IDictionary;
            if (dict != null)
            {
                foreach (DictionaryEntry entry in dict)
                {
                    if (entry.Key != null &&
                        string.Equals(Convert.ToString(entry.Key, CultureInfo.InvariantCulture), name,
                            StringComparison.OrdinalIgnoreCase))
                    {
                        value = entry.Value;
                        return true;
                    }
                }
                return false;
            }

            var type = current.GetType();
            var prop = type.GetProperty(name, BindingFlags.Public | BindingFlags.Instance | BindingFlags.IgnoreCase);
            if (prop != null && prop.GetIndexParameters().Length == 0)
            {
                value = prop.GetValue(current, null);
                return true;
            }

            var field = type.GetField(name, BindingFlags.Public | BindingFlags.Instance | BindingFlags.IgnoreCase);
            if (field != null)
            {
                value = field.GetValue(current);
                return true;
            }

            return false;
        }

        /// <summary>把 POCO / 匿名对象 / 字典统一成字典。</summary>
        public static Dictionary<string, object> ToDictionary(object data)
        {
            var result = new Dictionary<string, object>(StringComparer.OrdinalIgnoreCase);
            if (data == null) return result;

            var dict = data as IDictionary;
            if (dict != null)
            {
                foreach (DictionaryEntry entry in dict)
                {
                    if (entry.Key != null) result[Convert.ToString(entry.Key, CultureInfo.InvariantCulture)] = entry.Value;
                }
                return result;
            }

            foreach (var prop in data.GetType().GetProperties(BindingFlags.Public | BindingFlags.Instance))
            {
                if (prop.GetIndexParameters().Length == 0) result[prop.Name] = prop.GetValue(data, null);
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
