using System;
using System.Collections;
using System.Globalization;

namespace XAll.XExcel
{
    /// <summary>
    /// 条件表达式求值：支持 == != &gt; &gt;= &lt; &lt;=、!、裸键，以及带引号的字符串、
    /// 数字、true/false/null。右侧不带引号时先按数据键解析，取不到就当字面量。
    /// </summary>
    internal static class ConditionEvaluator
    {
        public static bool Evaluate(string expression, ValueResolver resolver)
        {
            if (resolver == null) return false;

            var expr = (expression ?? string.Empty).Trim();
            if (expr.Length == 0) return false;

            if (expr[0] == '!' && (expr.Length == 1 || expr[1] != '='))
                return !Truthy(Operand(expr.Substring(1).Trim(), resolver, false));

            string left, op, right;
            if (TrySplit(expr, out left, out op, out right))
            {
                var a = Operand(left, resolver, false);
                var b = Operand(right, resolver, true);
                return Compare(a, b, op);
            }

            return Truthy(Operand(expr, resolver, false));
        }

        private static bool TrySplit(string expr, out string left, out string op, out string right)
        {
            left = null;
            op = null;
            right = null;

            var quote = '\0';
            for (var i = 0; i < expr.Length; i++)
            {
                var c = expr[i];

                if (quote != '\0')
                {
                    if (c == quote) quote = '\0';
                    continue;
                }

                if (c == '\'' || c == '"')
                {
                    quote = c;
                    continue;
                }

                if (c == '=' && i + 1 < expr.Length && expr[i + 1] == '=')
                {
                    return Slice(expr, i, 2, out left, out op, out right);
                }
                if (c == '!' && i + 1 < expr.Length && expr[i + 1] == '=')
                {
                    return Slice(expr, i, 2, out left, out op, out right);
                }
                if ((c == '>' || c == '<') && i + 1 < expr.Length && expr[i + 1] == '=')
                {
                    return Slice(expr, i, 2, out left, out op, out right);
                }
                if (c == '>' || c == '<')
                {
                    return Slice(expr, i, 1, out left, out op, out right);
                }
            }
            return false;
        }

        private static bool Slice(string expr, int index, int length, out string left, out string op, out string right)
        {
            left = expr.Substring(0, index).Trim();
            op = expr.Substring(index, length);
            right = expr.Substring(index + length).Trim();
            return true;
        }

        private static object Operand(string token, ValueResolver resolver, bool allowLiteral)
        {
            token = (token ?? string.Empty).Trim();
            if (token.Length == 0) return null;

            if (token.Length >= 2 &&
                ((token[0] == '"' && token[token.Length - 1] == '"') ||
                 (token[0] == '\'' && token[token.Length - 1] == '\'')))
            {
                return token.Substring(1, token.Length - 2);
            }

            if (string.Equals(token, "true", StringComparison.OrdinalIgnoreCase)) return true;
            if (string.Equals(token, "false", StringComparison.OrdinalIgnoreCase)) return false;
            if (string.Equals(token, "null", StringComparison.OrdinalIgnoreCase)) return null;

            double number;
            if (double.TryParse(token, NumberStyles.Float, CultureInfo.InvariantCulture, out number))
                return number;

            object value;
            if (resolver.TryResolve(token, out value)) return value;

            // 左边（被判断的键）取不到就当 null；右边允许写不带引号的字面量。
            return allowLiteral ? (object)token : null;
        }

        private static bool Compare(object left, object right, string op)
        {
            double a, b;
            if (TryNumber(left, out a) && TryNumber(right, out b))
            {
                switch (op)
                {
                    case "==": return a == b;
                    case "!=": return a != b;
                    case ">": return a > b;
                    case ">=": return a >= b;
                    case "<": return a < b;
                    case "<=": return a <= b;
                }
            }

            if (op == "==" || op == "!=")
            {
                if (left is bool || right is bool)
                {
                    var equal = Truthy(left) == Truthy(right);
                    return op == "==" ? equal : !equal;
                }

                var same = string.Equals(Text(left), Text(right), StringComparison.OrdinalIgnoreCase);
                return op == "==" ? same : !same;
            }

            var compare = string.Compare(Text(left), Text(right), StringComparison.OrdinalIgnoreCase);
            switch (op)
            {
                case ">": return compare > 0;
                case ">=": return compare >= 0;
                case "<": return compare < 0;
                case "<=": return compare <= 0;
            }
            return false;
        }

        private static bool TryNumber(object value, out double number)
        {
            number = 0;
            if (value == null) return false;
            if (value is bool) return false;

            if (value is double || value is float || value is decimal || value is int || value is long ||
                value is short || value is byte || value is uint || value is ulong || value is ushort || value is sbyte)
            {
                number = Convert.ToDouble(value, CultureInfo.InvariantCulture);
                return true;
            }

            var text = value as string;
            return text != null && double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out number);
        }

        private static string Text(object value)
        {
            if (value == null) return string.Empty;
            if (value is bool) return ((bool)value) ? "true" : "false";

            var formattable = value as IFormattable;
            return formattable != null
                ? formattable.ToString(null, CultureInfo.InvariantCulture)
                : Convert.ToString(value, CultureInfo.InvariantCulture);
        }

        private static bool Truthy(object value)
        {
            if (value == null) return false;
            if (value is bool) return (bool)value;

            double number;
            if (TryNumber(value, out number)) return number != 0;

            var text = value as string;
            if (text != null)
            {
                return text.Length > 0 &&
                       !string.Equals(text, "false", StringComparison.OrdinalIgnoreCase) &&
                       !string.Equals(text, "0", StringComparison.Ordinal);
            }

            var list = value as IEnumerable;
            if (list != null)
            {
                foreach (var item in list) return item != null;
                return false;
            }

            return true;
        }
    }
}

