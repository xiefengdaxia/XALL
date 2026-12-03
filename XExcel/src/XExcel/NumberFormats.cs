using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;

namespace XAll.XExcel
{
    /// <summary>
    /// 数字格式登记：把 .NET 格式串映射成 Excel numFmt，并按需在 styles.xml 里
    /// 新增 numFmt / cellXfs（去重），单元格只改 StyleIndex，原有字体/边框/底纹全部保留。
    /// </summary>
    internal sealed class NumberFormatRegistry
    {
        private readonly Stylesheet _stylesheet;
        private readonly Dictionary<string, uint> _formatIds =
            new Dictionary<string, uint>(StringComparer.Ordinal);
        private readonly Dictionary<string, uint> _styleIds =
            new Dictionary<string, uint>(StringComparer.Ordinal);
        private uint _nextFormatId = 164;

        public NumberFormatRegistry(WorkbookPart workbookPart)
        {
            var part = workbookPart.WorkbookStylesPart;
            if (part == null)
            {
                part = workbookPart.AddNewPart<WorkbookStylesPart>();
                part.Stylesheet = CreateMinimalStylesheet();
            }
            if (part.Stylesheet == null) part.Stylesheet = CreateMinimalStylesheet();

            _stylesheet = part.Stylesheet;

            var numbering = _stylesheet.GetFirstChild<NumberingFormats>();
            if (numbering != null)
            {
                foreach (var format in numbering.Elements<NumberingFormat>())
                {
                    if (format.FormatCode == null || format.NumberFormatId == null) continue;
                    _formatIds[format.FormatCode.Value] = format.NumberFormatId.Value;
                    if (format.NumberFormatId.Value >= _nextFormatId) _nextFormatId = format.NumberFormatId.Value + 1;
                }
            }
        }

        /// <summary>取（或新增）一个 numFmt id；code 为空返回 0（General）。</summary>
        public uint GetFormatId(string code)
        {
            if (string.IsNullOrEmpty(code) || string.Equals(code, "General", StringComparison.OrdinalIgnoreCase))
                return 0U;

            uint existing;
            if (_formatIds.TryGetValue(code, out existing)) return existing;

            var id = _nextFormatId++;
            var numbering = _stylesheet.GetFirstChild<NumberingFormats>();
            if (numbering == null)
            {
                numbering = new NumberingFormats();
                _stylesheet.InsertAt(numbering, 0);
            }

            numbering.Append(new NumberingFormat { NumberFormatId = id, FormatCode = code });
            numbering.Count = (uint)numbering.Elements<NumberingFormat>().Count();
            _formatIds[code] = id;
            return id;
        }

        /// <summary>以单元格原有样式为基准，换一个 numFmt，返回新的 StyleIndex。</summary>
        public uint GetStyleIndex(uint baseStyleIndex, uint numberFormatId)
        {
            var cellFormats = _stylesheet.GetFirstChild<CellFormats>();
            if (cellFormats == null)
            {
                cellFormats = new CellFormats(new CellFormat());
                _stylesheet.Append(cellFormats);
            }

            var formats = cellFormats.Elements<CellFormat>().ToList();
            if (baseStyleIndex >= formats.Count) baseStyleIndex = 0;

            var baseFormat = formats[(int)baseStyleIndex];
            if (numberFormatId == 0 && baseFormat.NumberFormatId != null && baseFormat.NumberFormatId.Value == 0)
                return baseStyleIndex;

            // 已经存在同样的「基准样式 + 数字格式」就直接复用。
            var key = baseStyleIndex.ToString(CultureInfo.InvariantCulture) + "|" +
                      numberFormatId.ToString(CultureInfo.InvariantCulture);
            uint cached;
            if (_styleIds.TryGetValue(key, out cached)) return cached;

            for (var i = 0; i < formats.Count; i++)
            {
                if (formats[i].NumberFormatId != null &&
                    formats[i].NumberFormatId.Value == numberFormatId &&
                    SameBasis(formats[i], baseFormat))
                {
                    var index = (uint)i;
                    _styleIds[key] = index;
                    return index;
                }
            }

            var clone = (CellFormat)baseFormat.CloneNode(true);
            clone.NumberFormatId = numberFormatId;
            clone.ApplyNumberFormat = true;
            cellFormats.Append(clone);
            cellFormats.Count = (uint)cellFormats.Elements<CellFormat>().Count();

            var newIndex = (uint)(formats.Count);
            _styleIds[key] = newIndex;
            return newIndex;
        }

        private static bool SameBasis(CellFormat candidate, CellFormat basis)
        {
            return Candidate(candidate.FontId, basis.FontId) &&
                   Candidate(candidate.FillId, basis.FillId) &&
                   Candidate(candidate.BorderId, basis.BorderId) &&
                   Candidate(candidate.FormatId, basis.FormatId) &&
                   Candidate(candidate.Alignment, basis.Alignment);
        }

        private static bool Candidate(UInt32Value left, UInt32Value right)
        {
            var a = left == null ? 0U : left.Value;
            var b = right == null ? 0U : right.Value;
            return a == b;
        }

        private static bool Candidate(Alignment left, Alignment right)
        {
            var a = left == null ? null : left.OuterXml;
            var b = right == null ? null : right.OuterXml;
            return string.Equals(a, b, StringComparison.Ordinal);
        }

        private static Stylesheet CreateMinimalStylesheet()
        {
            return new Stylesheet(
                new Fonts(new Font(new FontSize { Val = 11D }, new FontName { Val = "Calibri" })) { Count = 1U },
                new Fills(
                    new Fill(new PatternFill { PatternType = PatternValues.None }),
                    new Fill(new PatternFill { PatternType = PatternValues.Gray125 })) { Count = 2U },
                new Borders(new Border(
                    new LeftBorder(), new RightBorder(), new TopBorder(), new BottomBorder(),
                    new DiagonalBorder())) { Count = 1U },
                new CellStyleFormats(new CellFormat { NumberFormatId = 0U, FontId = 0U, FillId = 0U, BorderId = 0U })
                {
                    Count = 1U
                },
                new CellFormats(new CellFormat { NumberFormatId = 0U, FontId = 0U, FillId = 0U, BorderId = 0U })
                {
                    Count = 1U
                });
        }
    }

    /// <summary>.NET 格式串 → Excel numFmt 代码。无法确定的返回 null（调用方回退成文本）。</summary>
    internal static class ExcelFormatMapping
    {
        public static bool IsDateValue(object value)
        {
            return value is DateTime || value is DateTimeOffset;
        }

        public static string ForDate(string format)
        {
            if (string.IsNullOrEmpty(format)) return "yyyy-mm-dd";

            // 已经是 Excel 风格（含 y/m/d 占位符）也走同一套替换，重复替换是幂等的。
            var code = format
                .Replace("yyyyy", "yyyy")
                .Replace("YYYY", "yyyy")
                .Replace("YY", "yy")
                .Replace("MMMM", "mmmm")
                .Replace("MMM", "mmm")
                .Replace("MM", "mm")
                .Replace("M", "m")
                .Replace("DDDD", "dddd")
                .Replace("DDD", "ddd")
                .Replace("DD", "dd")
                .Replace("D", "d")
                .Replace("HH", "hh")
                .Replace("H", "h")
                .Replace("SS", "ss")
                .Replace("S", "s")
                .Replace("TT", "AM/PM")
                .Replace("tt", "AM/PM")
                .Replace("fffffff", "0000000")
                .Replace("fff", "000");

            return string.IsNullOrEmpty(code) ? "yyyy-mm-dd" : code;
        }

        public static string ForNumber(string format)
        {
            if (string.IsNullOrEmpty(format)) return null;
            if (string.Equals(format, "G", StringComparison.OrdinalIgnoreCase)) return "General";

            var spec = format.Trim();
            var decimals = -1;
            if (spec.Length > 1 && char.IsDigit(spec[1]))
            {
                int parsed;
                if (int.TryParse(spec.Substring(1, 1), NumberStyles.Integer, CultureInfo.InvariantCulture, out parsed))
                    decimals = parsed;
            }

            var zeros = decimals < 0 ? "0.00" : decimals == 0 ? "0" : "0." + new string('0', decimals);

            switch (spec[0])
            {
                case 'N':
                case 'n':
                    return (decimals < 0 ? "#,##0.00" : "#,##0" + (decimals == 0 ? string.Empty : "." + new string('0', decimals)));
                case 'F':
                case 'f':
                    return zeros;
                case 'D':
                case 'd':
                    return "0";
                case 'P':
                case 'p':
                    return (decimals < 0 ? "0.00%" : "0" + (decimals == 0 ? string.Empty : "." + new string('0', decimals))) + "%";
                case 'C':
                case 'c':
                    return "\"¥\"#,##0" + (decimals <= 0 ? string.Empty : "." + new string('0', decimals));
                case 'E':
                case 'e':
                    return "0." + new string('0', decimals < 0 ? 2 : decimals) + "E+00";
                case 'G':
                case 'g':
                    return "General";
            }

            // 形如 "#,##0.00" / "0.0%" 的写法本身就是 Excel 代码，直接透传。
            if (LooksLikeExcelCode(spec)) return spec;
            return null;
        }

        private static bool LooksLikeExcelCode(string spec)
        {
            if (spec.Length == 0) return false;

            for (var i = 0; i < spec.Length; i++)
            {
                var c = spec[i];
                if (char.IsDigit(c) || c == '#' || c == '0' || c == '.' || c == ',' ||
                    c == '%' || c == '¥' || c == '$' || c == '"' || c == '\\' || c == ';' ||
                    c == '[' || c == ']' || c == '(' || c == ')' || c == '-' || c == ' ' || c == 'E' || c == '+')
                    continue;
                return false;
            }
            return true;
        }
    }
}
