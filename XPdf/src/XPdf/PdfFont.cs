using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Text;

namespace XAll.XPdf
{
    /// <summary>字体抽象：标准 14 字体，或嵌入的 TrueType（支持中文）。</summary>
    public abstract class PdfFont
    {
        public abstract string ResourceName { get; }

        /// <summary>把文本编码成 PDF 字符串（不含括号/尖括号）。</summary>
        public abstract string Encode(string text);

        /// <summary>文本宽度（磅）。</summary>
        public abstract double Measure(string text, double size);

        internal abstract int WriteFontObject(PdfObjectWriter writer, bool compress);
    }

    /// <summary>Helvetica（WinAnsi，只支持西文）；可派生粗体/斜体变体。</summary>
    public sealed class StandardPdfFont : PdfFont
    {
        private static readonly double[] Widths =
        {
            278, 278, 355, 556, 556, 889, 667, 191, 333, 333, 389, 584, 278, 333, 278, 278,
            556, 556, 556, 556, 556, 556, 556, 556, 556, 556, 278, 278, 584, 584, 584, 556,
            1015, 667, 667, 722, 722, 667, 611, 778, 722, 278, 500, 667, 556, 833, 722, 778,
            667, 778, 722, 667, 611, 722, 667, 944, 667, 667, 611, 278, 278, 278, 469, 556,
            333, 556, 556, 500, 556, 556, 278, 556, 556, 222, 222, 500, 222, 833, 556, 556,
            556, 556, 333, 500, 278, 556, 500, 722, 500, 500, 500, 334, 260, 334, 584
        };

        private readonly string _baseFont;

        public StandardPdfFont() : this(false, false) { }

        public StandardPdfFont(bool bold, bool italic)
        {
            IsBold = bold;
            IsItalic = italic;
            _baseFont = "Helvetica" + (bold && italic ? "-BoldOblique" : bold ? "-Bold" : italic ? "-Oblique" : "");
        }

        public bool IsBold { get; private set; }

        public bool IsItalic { get; private set; }

        public override string ResourceName
        {
            get { return "F1"; }
        }

        public override string Encode(string text)
        {
            var sb = new StringBuilder();
            foreach (var ch in text ?? string.Empty)
            {
                if (ch > 255) sb.Append('?');
                else sb.Append(Escape(ch));
            }
            return "(" + sb + ")";
        }

        public override double Measure(string text, double size)
        {
            double total = 0;
            foreach (var ch in text ?? string.Empty)
            {
                var code = (int)ch;
                var width = code >= 32 && code <= 126 ? Widths[code - 32] : 556;
                total += width;
            }
            return total / 1000.0 * size;
        }

        internal override int WriteFontObject(PdfObjectWriter writer, bool compress)
        {
            return writer.Add("<< /Type /Font /Subtype /Type1 /BaseFont /" + _baseFont +
                              " /Encoding /WinAnsiEncoding >>");
        }

        private static string Escape(char ch)
        {
            if (ch == '(' || ch == ')' || ch == '\\') return "\\" + ch;
            if (ch < 32 || ch > 126) return "\\" + Convert.ToString(ch, 8).PadLeft(3, '0');
            return ch.ToString();
        }
    }

    /// <summary>嵌入的 TrueType 字体：Identity-H 编码，支持中文；默认做字形子集化。</summary>
    public sealed class TrueTypePdfFont : PdfFont
    {
        private readonly TtfData _ttf;
        private readonly Dictionary<int, int> _usedGlyphs = new Dictionary<int, int>(); // gid -> unicode
        private readonly string _baseName;

        private TrueTypePdfFont(TtfData ttf, string baseName)
        {
            _ttf = ttf;
            _baseName = baseName;
            Subset = true;
        }

        public override string ResourceName
        {
            get { return "F1"; }
        }

        /// <summary>只嵌入用到的字形（默认 true）；关掉会整份字体嵌入，文件很大。</summary>
        public bool Subset { get; set; }

        public static TrueTypePdfFont FromFile(string path)
        {
            var name = Path.GetFileNameWithoutExtension(path);
            name = new string(Array.FindAll(name.ToCharArray(), c => char.IsLetterOrDigit(c)));
            if (string.IsNullOrEmpty(name)) name = "XPdfFont";
            return new TrueTypePdfFont(TtfData.Load(File.ReadAllBytes(path)), name);
        }

        public static TrueTypePdfFont FromBytes(byte[] bytes, string name)
        {
            if (bytes == null) throw new ArgumentNullException("bytes");
            return new TrueTypePdfFont(TtfData.Load(bytes), string.IsNullOrEmpty(name) ? "XPdfFont" : name);
        }

        public override string Encode(string text)
        {
            var sb = new StringBuilder();
            var i = 0;
            text = text ?? string.Empty;

            while (i < text.Length)
            {
                int codePoint = text[i];
                if (char.IsHighSurrogate(text[i]) && i + 1 < text.Length && char.IsLowSurrogate(text[i + 1]))
                {
                    codePoint = char.ConvertToUtf32(text[i], text[i + 1]);
                    i += 2;
                }
                else
                {
                    i++;
                }

                var gid = _ttf.GlyphIndex(codePoint);
                if (gid == 0) gid = _ttf.GlyphIndex('?');
                if (!_usedGlyphs.ContainsKey(gid)) _usedGlyphs[gid] = codePoint;
                sb.Append(gid.ToString("X4", CultureInfo.InvariantCulture));
            }
            return "<" + sb + ">";
        }

        public override double Measure(string text, double size)
        {
            double total = 0;
            var i = 0;
            text = text ?? string.Empty;

            while (i < text.Length)
            {
                int codePoint = text[i];
                if (char.IsHighSurrogate(text[i]) && i + 1 < text.Length && char.IsLowSurrogate(text[i + 1]))
                {
                    codePoint = char.ConvertToUtf32(text[i], text[i + 1]);
                    i += 2;
                }
                else
                {
                    i++;
                }

                var gid = _ttf.GlyphIndex(codePoint);
                total += _ttf.AdvanceWidth(gid);
            }
            return total / _ttf.UnitsPerEm * size;
        }

        internal override int WriteFontObject(PdfObjectWriter writer, bool compress)
        {
            // 字体文件（默认只保留用到的字形）。
            var fontData = _ttf.Data;
            if (Subset && _usedGlyphs.Count > 0)
            {
                try
                {
                    fontData = TtfSubsetter.Build(_ttf.Data, _usedGlyphs.Keys);
                }
                catch
                {
                    fontData = _ttf.Data;   // 子集化失败就退回整份嵌入，保证能出文件
                }
            }

            var fontExtra = "/Length1 " + fontData.Length.ToString(CultureInfo.InvariantCulture);
            if (compress) fontExtra += " /Filter /FlateDecode";
            var fontFileId = writer.AddStream(compress ? PdfZlib.Compress(fontData) : fontData, fontExtra);

            // CIDToGIDMap：CID == GID 的恒等映射
            var maxGid = 0;
            foreach (var gid in _usedGlyphs.Keys) if (gid > maxGid) maxGid = gid;
            var cidMap = new byte[(maxGid + 1) * 2];
            for (var g = 0; g <= maxGid; g++)
            {
                cidMap[g * 2] = (byte)(g >> 8);
                cidMap[g * 2 + 1] = (byte)(g & 0xFF);
            }
            var cidExtra = compress ? " /Filter /FlateDecode" : null;
            var cidMapId = writer.AddStream(compress ? PdfZlib.Compress(cidMap) : cidMap, cidExtra);

            // ToUnicode
            var toUnicode = BuildToUnicode();
            var toUnicodeBytes = Encoding.ASCII.GetBytes(toUnicode);
            var toUnicodeId = writer.AddStream(compress ? PdfZlib.Compress(toUnicodeBytes) : toUnicodeBytes, cidExtra);

            // FontDescriptor
            var descriptor = new StringBuilder();
            descriptor.Append("<< /Type /FontDescriptor /FontName /").Append(_baseName);
            descriptor.Append(" /Flags 4 /FontBBox [").Append(_ttf.XMin).Append(' ').Append(_ttf.YMin).Append(' ')
                .Append(_ttf.XMax).Append(' ').Append(_ttf.YMax).Append(']');
            descriptor.Append(" /ItalicAngle 0 /Ascent ").Append(_ttf.Ascender);
            descriptor.Append(" /Descent ").Append(_ttf.Descender);
            descriptor.Append(" /CapHeight ").Append(_ttf.Ascender);
            descriptor.Append(" /StemV 80 /FontFile2 ").Append(fontFileId).Append(" 0 R >>");
            var descriptorId = writer.Add(descriptor.ToString());

            // CIDFont
            var cid = new StringBuilder();
            cid.Append("<< /Type /Font /Subtype /CIDFontType2 /BaseFont /").Append(_baseName);
            cid.Append(" /CIDSystemInfo << /Registry (Adobe) /Ordering (Identity) /Supplement 0 >>");
            cid.Append(" /FontDescriptor ").Append(descriptorId).Append(" 0 R");
            cid.Append(" /DW 1000 /W ").Append(BuildWidths());
            cid.Append(" /CIDToGIDMap ").Append(cidMapId).Append(" 0 R >>");
            var cidId = writer.Add(cid.ToString());

            // Type0
            var type0 = new StringBuilder();
            type0.Append("<< /Type /Font /Subtype /Type0 /BaseFont /").Append(_baseName);
            type0.Append(" /Encoding /Identity-H /DescendantFonts [").Append(cidId).Append(" 0 R]");
            type0.Append(" /ToUnicode ").Append(toUnicodeId).Append(" 0 R >>");
            return writer.Add(type0.ToString());
        }

        private string BuildWidths()
        {
            var sb = new StringBuilder("[");
            var first = true;
            foreach (var pair in _usedGlyphs)
            {
                if (!first) sb.Append(' ');
                first = false;
                var width = (int)Math.Round(_ttf.AdvanceWidth(pair.Key) * 1000.0 / _ttf.UnitsPerEm);
                sb.Append(pair.Key).Append(" [").Append(width).Append(']');
            }
            sb.Append(']');
            return sb.ToString();
        }

        private string BuildToUnicode()
        {
            var sb = new StringBuilder();
            sb.AppendLine("/CIDInit /ProcSet findresource begin");
            sb.AppendLine("12 dict begin");
            sb.AppendLine("begincmap");
            sb.AppendLine("/CIDSystemInfo << /Registry (Adobe) /Ordering (UCS) /Supplement 0 >> def");
            sb.AppendLine("/CMapName /Adobe-Identity-UCS def");
            sb.AppendLine("/CMapType 2 def");
            sb.AppendLine("1 begincodespacerange");
            sb.AppendLine("<0000> <FFFF>");
            sb.AppendLine("endcodespacerange");

            var items = new List<KeyValuePair<int, int>>(_usedGlyphs);
            for (var offset = 0; offset < items.Count; offset += 100)
            {
                var count = Math.Min(100, items.Count - offset);
                sb.Append(count).AppendLine(" beginbfchar");
                for (var i = 0; i < count; i++)
                {
                    var gid = items[offset + i].Key;
                    var codePoint = items[offset + i].Value;
                    sb.Append('<').Append(gid.ToString("X4", CultureInfo.InvariantCulture)).Append("> <");
                    if (codePoint <= 0xFFFF)
                    {
                        sb.Append(((int)codePoint).ToString("X4", CultureInfo.InvariantCulture));
                    }
                    else
                    {
                        var high = 0xD800 + ((codePoint - 0x10000) >> 10);
                        var low = 0xDC00 + ((codePoint - 0x10000) & 0x3FF);
                        sb.Append(high.ToString("X4", CultureInfo.InvariantCulture));
                        sb.Append(low.ToString("X4", CultureInfo.InvariantCulture));
                    }
                    sb.AppendLine(">");
                }
                sb.AppendLine("endbfchar");
            }

            sb.AppendLine("endcmap");
            sb.AppendLine("CMapName currentdict /CMap defineresource pop");
            sb.AppendLine("end");
            sb.AppendLine("end");
            return sb.ToString();
        }
    }

    /// <summary>最小 TrueType 解析：cmap / head / hhea / hmtx / maxp。</summary>
    internal sealed class TtfData
    {
        public byte[] Data;
        public int UnitsPerEm = 1000;
        public int NumGlyphs;
        public int NumberOfHMetrics;
        public short Ascender;
        public short Descender;
        public short XMin, YMin, XMax, YMax;

        private readonly Dictionary<int, int> _cmap = new Dictionary<int, int>();
        private int _hmtxOffset;
        private int _lastAdvance;

        public static TtfData Load(byte[] data)
        {
            var ttf = new TtfData();
            ttf.Data = data;
            ttf.Parse();
            return ttf;
        }

        public int GlyphIndex(int codePoint)
        {
            int gid;
            return _cmap.TryGetValue(codePoint, out gid) ? gid : 0;
        }

        public int AdvanceWidth(int gid)
        {
            if (NumberOfHMetrics <= 0) return UnitsPerEm / 2;
            if (gid >= NumberOfHMetrics) return _lastAdvance;
            var offset = _hmtxOffset + gid * 4;
            return ReadUInt16(offset);
        }

        private void Parse()
        {
            var numTables = ReadUInt16(4);
            var head = 0; var hhea = 0; var maxp = 0; var cmap = 0; var hmtx = 0;

            for (var i = 0; i < numTables; i++)
            {
                var record = 12 + i * 16;
                var tag = Encoding.ASCII.GetString(Data, record, 4);
                var offset = (int)ReadUInt32(record + 8);

                if (tag == "head") head = offset;
                else if (tag == "hhea") hhea = offset;
                else if (tag == "maxp") maxp = offset;
                else if (tag == "cmap") cmap = offset;
                else if (tag == "hmtx") hmtx = offset;
            }

            if (head == 0 || cmap == 0) throw new InvalidDataException("不是有效的 TrueType 字体。");

            UnitsPerEm = ReadUInt16(head + 18);
            XMin = ReadInt16(head + 36); YMin = ReadInt16(head + 38);
            XMax = ReadInt16(head + 40); YMax = ReadInt16(head + 42);

            if (maxp != 0) NumGlyphs = ReadUInt16(maxp + 4);
            if (hhea != 0)
            {
                Ascender = ReadInt16(hhea + 4);
                Descender = ReadInt16(hhea + 6);
                NumberOfHMetrics = ReadUInt16(hhea + 34);
            }
            if (NumberOfHMetrics > 0 && hmtx != 0)
            {
                _hmtxOffset = hmtx;
                _lastAdvance = ReadUInt16(hmtx + (NumberOfHMetrics - 1) * 4);
            }

            ParseCmap(cmap);
        }

        private void ParseCmap(int cmapOffset)
        {
            var count = ReadUInt16(cmapOffset + 2);
            var best = -1; var bestScore = -1;

            for (var i = 0; i < count; i++)
            {
                var record = cmapOffset + 4 + i * 8;
                var platform = ReadUInt16(record);
                var encoding = ReadUInt16(record + 2);
                var offset = (int)ReadUInt32(record + 4);
                var sub = cmapOffset + offset;
                var format = ReadUInt16(sub);

                var score = 0;
                if (platform == 3 && encoding == 10 && format == 12) score = 5;
                else if (platform == 3 && encoding == 1 && format == 4) score = 4;
                else if (platform == 0 && format == 12) score = 3;
                else if (platform == 0 && format == 4) score = 2;

                if (score > bestScore) { bestScore = score; best = sub; }
            }

            if (best < 0) throw new InvalidDataException("字体缺少可用的 cmap 子表。");

            var fmt = ReadUInt16(best);
            if (fmt == 12) ParseFormat12(best);
            else if (fmt == 4) ParseFormat4(best);
        }

        private void ParseFormat4(int sub)
        {
            var segCount = ReadUInt16(sub + 6) / 2;
            var endCodes = sub + 14;
            var startCodes = endCodes + segCount * 2 + 2;
            var idDeltas = startCodes + segCount * 2;
            var idRangeOffsets = idDeltas + segCount * 2;

            for (var i = 0; i < segCount; i++)
            {
                var end = ReadUInt16(endCodes + i * 2);
                var start = ReadUInt16(startCodes + i * 2);
                var delta = ReadInt16(idDeltas + i * 2);
                var rangeOffset = ReadUInt16(idRangeOffsets + i * 2);
                if (start == 0xFFFF) continue;

                for (var c = start; c <= end && c != 0x10000; c++)
                {
                    int gid;
                    if (rangeOffset == 0)
                    {
                        gid = (c + delta) & 0xFFFF;
                    }
                    else
                    {
                        var addr = idRangeOffsets + i * 2 + rangeOffset + (c - start) * 2;
                        if (addr + 1 >= Data.Length) continue;
                        gid = ReadUInt16(addr);
                        if (gid != 0) gid = (gid + delta) & 0xFFFF;
                    }
                    if (gid != 0) _cmap[c] = gid;
                }
            }
        }

        private void ParseFormat12(int sub)
        {
            var groups = (int)ReadUInt32(sub + 12);
            var offset = sub + 16;
            for (var i = 0; i < groups; i++)
            {
                var start = (int)ReadUInt32(offset + i * 12);
                var end = (int)ReadUInt32(offset + i * 12 + 4);
                var startGid = (int)ReadUInt32(offset + i * 12 + 8);
                for (var c = start; c <= end && c - start < 70000; c++)
                {
                    _cmap[c] = startGid + (c - start);
                }
            }
        }

        private int ReadUInt16(int offset)
        {
            if (offset + 1 >= Data.Length) return 0;
            return (Data[offset] << 8) | Data[offset + 1];
        }

        private short ReadInt16(int offset)
        {
            return (short)ReadUInt16(offset);
        }

        private uint ReadUInt32(int offset)
        {
            if (offset + 3 >= Data.Length) return 0;
            return ((uint)Data[offset] << 24) | ((uint)Data[offset + 1] << 16) | ((uint)Data[offset + 2] << 8) | Data[offset + 3];
        }
    }
}
