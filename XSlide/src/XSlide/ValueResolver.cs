using System;
using System.Collections;
using System.Collections.Generic;
using System.Globalization;
using System.Reflection;

namespace XAll.XSlide
{
    /// <summary>
    /// 数据解析器：支持 IDictionary（大小写不敏感）、POCO 属性/字段、多级路径 A.B.C。
    /// 标签可带格式：{{Amount:N2}}、{{Date:yyyy年MM月dd日}}。
    /// </summary>
    public sealed class ValueResolver
    {
        private readonly Dictionary<string, object> _root;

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

        public object Resolve(string path)
        {
            if (string.IsNullOrEmpty(path)) return null;

            var parts = path.Split('.');
            object current;
            if (!_root.TryGetValue(parts[0].Trim(), out current)) return null;

            for (var i = 1; i < parts.Length; i++)
            {
                current = Step(current, parts[i].Trim());
                if (current == null) return null;
            }
            return current;
        }

        public string ResolveTag(string tag)
        {
            string key, format;
            TagFormat.Split(tag, out key, out format);
            return TagFormat.Format(Resolve(key), format);
        }

        /// <summary>基于当前数据派生一个作用域（用于表格行/复制页）。</summary>
        public ValueResolver With(string key, object value)
        {
            var copy = new Dictionary<string, object>(_root, StringComparer.OrdinalIgnoreCase);
            if (key != null) copy[key] = value;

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
            else if (value != null && !(value is IEnumerable))
            {
                foreach (var prop in value.GetType().GetProperties(BindingFlags.Public | BindingFlags.Instance))
                {
                    if (prop.GetIndexParameters().Length != 0) continue;
                    if (!copy.ContainsKey(prop.Name)) copy[prop.Name] = prop.GetValue(value, null);
                }
            }

            return new ValueResolver(copy);
        }

        internal static object Step(object current, string name)
        {
            if (current == null || string.IsNullOrEmpty(name)) return null;

            var dict = current as IDictionary;
            if (dict != null)
            {
                foreach (DictionaryEntry entry in dict)
                {
                    if (entry.Key != null &&
                        string.Equals(Convert.ToString(entry.Key, CultureInfo.InvariantCulture), name,
                            StringComparison.OrdinalIgnoreCase))
                    {
                        return entry.Value;
                    }
                }
                return null;
            }

            var type = current.GetType();
            var prop = type.GetProperty(name, BindingFlags.Public | BindingFlags.Instance | BindingFlags.IgnoreCase);
            if (prop != null && prop.GetIndexParameters().Length == 0) return prop.GetValue(current, null);

            var field = type.GetField(name, BindingFlags.Public | BindingFlags.Instance | BindingFlags.IgnoreCase);
            if (field != null) return field.GetValue(current);

            return null;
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

            var colon = key.LastIndexOf(':');
            if (colon > 0 && colon < key.Length - 1)
            {
                format = key.Substring(colon + 1);
                key = key.Substring(0, colon).Trim();
            }
        }

        public static string Format(object value, string format)
        {
            if (value == null) return string.Empty;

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
    }
}
