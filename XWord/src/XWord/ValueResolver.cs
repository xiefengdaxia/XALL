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

        // 内部构造：直接接管一个已建好的字典，避免作用域层层拷贝时重复握手。
        private ValueResolver(Dictionary<string, object> values)
        {
            _values = values;
        }

        /// <summary>按路径取值，取不到返回 null。</summary>
        public object Resolve(string path)
        {
            if (string.IsNullOrEmpty(path)) return null;

            var segments = path.Split('.');
            object current;

            if (!_values.TryGetValue(segments[0].Trim(), out current)) return null;

            for (var i = 1; i < segments.Length; i++)
            {
                current = Drill(current, segments[i].Trim());
                if (current == null) return null;
            }

            return current;
        }

        /// <summary>解析带格式后缀的标签内容，例如 "Amount:N2"。</summary>
        public string ResolveTag(string tag)
        {
            string key, format;
            TagFormat.Split(tag, out key, out format);
            return TagFormat.Format(Resolve(key), format);
        }

        /// <summary>
        /// 派生一个作用域（表格行复制用）：把 key 设成当前项，
        /// 如果当前项是字典/POCO，再把它的字段平铺到根部，方便写 {{Name}}。
        /// </summary>
        public ValueResolver With(string key, object value)
        {
            var scope = new Dictionary<string, object>(_values, StringComparer.OrdinalIgnoreCase);
            if (key != null) scope[key] = value;

            var dictionary = value as IDictionary;
            if (dictionary != null)
            {
                foreach (DictionaryEntry entry in dictionary)
                {
                    if (entry.Key == null) continue;

                    var name = Convert.ToString(entry.Key, CultureInfo.InvariantCulture);
                    if (!string.IsNullOrEmpty(name) && !scope.ContainsKey(name)) scope[name] = entry.Value;
                }
            }
            else if (value != null)
            {
                foreach (var property in value.GetType().GetProperties(BindingFlags.Public | BindingFlags.Instance))
                {
                    if (property.GetIndexParameters().Length != 0) continue;
                    if (!scope.ContainsKey(property.Name)) scope[property.Name] = property.GetValue(value, null);
                }
            }

            return new ValueResolver(scope);
        }

        /// <summary>沿路径走一步：字典按名字找键（忽略大小写），对象找属性/字段。</summary>
        internal static object Drill(object current, string name)
        {
            if (current == null || string.IsNullOrEmpty(name)) return null;

            var dictionary = current as IDictionary;
            if (dictionary != null)
            {
                foreach (DictionaryEntry entry in dictionary)
                {
                    if (entry.Key == null) continue;

                    var key = Convert.ToString(entry.Key, CultureInfo.InvariantCulture);
                    if (string.Equals(key, name, StringComparison.OrdinalIgnoreCase)) return entry.Value;
                }
                return null;
            }

            var type = current.GetType();
            const BindingFlags flags = BindingFlags.Public | BindingFlags.Instance | BindingFlags.IgnoreCase;

            var property = type.GetProperty(name, flags);
            if (property != null && property.GetIndexParameters().Length == 0) return property.GetValue(current, null);

            var field = type.GetField(name, flags);
            if (field != null) return field.GetValue(current);

            return null;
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

            // 从右往左找冒号，避开 "http://..." 这类值本身带冒号的情况（键不会带冒号）。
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
