using System;
using System.Collections.Generic;
using System.IO;

namespace XAll.XPdf
{
    /// <summary>
    /// TrueType 子集化：保留字形编号不变（PDF 的 CIDToGIDMap 是恒等映射），
    /// 只把「没用到」的字形轮廓清空，并重写 glyf/loca/表目录。
    /// 这样不需要重编号，也就不会影响已经写好的内容流。
    /// </summary>
    internal static class TtfSubsetter
    {
        private sealed class TableRecord
        {
            public string Tag;
            public uint Checksum;
            public int Offset;
            public int Length;
        }

        public static byte[] Build(byte[] font, ICollection<int> usedGlyphs)
        {
            if (font == null) throw new ArgumentNullException("font");

            var tables = ReadDirectory(font);
            TableRecord head, maxp, loca, glyf;
            if (!tables.TryGetValue("head", out head) ||
                !tables.TryGetValue("maxp", out maxp) ||
                !tables.TryGetValue("loca", out loca) ||
                !tables.TryGetValue("glyf", out glyf))
            {
                return font;   // 结构不认识，原样返回，保证可用
            }

            var numGlyphs = ReadUInt16(font, maxp.Offset + 4);
            var longLoca = ReadInt16(font, head.Offset + 50) != 0;

            var offsets = new int[numGlyphs + 1];
            for (var i = 0; i <= numGlyphs; i++)
            {
                offsets[i] = longLoca
                    ? (int)ReadUInt32(font, loca.Offset + i * 4)
                    : ReadUInt16(font, loca.Offset + i * 2) * 2;
            }

            var keep = new bool[numGlyphs];
            keep[0] = true;
            foreach (var gid in usedGlyphs)
            {
                if (gid >= 0 && gid < numGlyphs) keep[gid] = true;
            }

            // 复合字形引用的组件也要保留（递归展开）。
            var queue = new Queue<int>();
            for (var i = 0; i < numGlyphs; i++) if (keep[i]) queue.Enqueue(i);
            while (queue.Count > 0)
            {
                var gid = queue.Dequeue();
                foreach (var component in Components(font, glyf, offsets, gid))
                {
                    if (component >= 0 && component < numGlyphs && !keep[component])
                    {
                        keep[component] = true;
                        queue.Enqueue(component);
                    }
                }
            }

            // 重建 glyf：保留的字形原样拷贝（4 字节对齐），其余留空。
            var newGlyf = new MemoryStream();
            var newOffsets = new int[numGlyphs + 1];
            for (var i = 0; i < numGlyphs; i++)
            {
                newOffsets[i] = (int)newGlyf.Length;
                if (!keep[i]) continue;

                var length = offsets[i + 1] - offsets[i];
                if (length <= 0) continue;

                newGlyf.Write(font, glyf.Offset + offsets[i], length);
                while (newGlyf.Length % 4 != 0) newGlyf.WriteByte(0);
            }
            newOffsets[numGlyphs] = (int)newGlyf.Length;

            var locaBytes = new byte[(numGlyphs + 1) * (longLoca ? 4 : 2)];
            for (var i = 0; i <= numGlyphs; i++)
            {
                if (longLoca)
                {
                    WriteUInt32(locaBytes, i * 4, (uint)newOffsets[i]);
                }
                else
                {
                    WriteUInt16(locaBytes, i * 2, (ushort)(newOffsets[i] / 2));
                }
            }

            return Rebuild(font, tables, newGlyf.ToArray(), locaBytes);
        }

        private static byte[] Rebuild(byte[] font, Dictionary<string, TableRecord> tables,
            byte[] glyfBytes, byte[] locaBytes)
        {
            var records = new List<TableRecord>(tables.Values);
            records.Sort((a, b) => a.Offset.CompareTo(b.Offset));

            var numTables = records.Count;
            var headerSize = 12 + numTables * 16;
            var output = new byte[headerSize];

            // 复制 sfnt 头（选择子等字段保持不变）。
            Array.Copy(font, 0, output, 0, 12);

            var offset = headerSize;
            var headOffset = -1;

            for (var i = 0; i < records.Count; i++)
            {
                var record = records[i];
                byte[] data;

                if (record.Tag == "glyf") data = glyfBytes;
                else if (record.Tag == "loca") data = locaBytes;
                else
                {
                    data = new byte[record.Length];
                    Array.Copy(font, record.Offset, data, 0, record.Length);
                }

                if (record.Tag == "head" && data.Length > 11)
                {
                    // 计算字体总校验和时这个字段必须为 0。
                    data[8] = data[9] = data[10] = data[11] = 0;
                }

                output = Grow(output, offset + data.Length);
                Array.Copy(data, 0, output, offset, data.Length);

                var recordOffset = 12 + i * 16;
                WriteTag(output, recordOffset, record.Tag);
                WriteUInt32(output, recordOffset + 4, Checksum(data, 0, data.Length));
                WriteUInt32(output, recordOffset + 8, (uint)offset);
                WriteUInt32(output, recordOffset + 12, (uint)data.Length);

                if (record.Tag == "head") headOffset = offset;
                offset += data.Length;
                while (offset % 4 != 0) offset++;
            }

            output = Grow(output, offset);

            if (headOffset >= 0)
            {
                var adjustment = 0xB1B0AFBAu - Checksum(output, 0, output.Length);
                WriteUInt32(output, headOffset + 8, adjustment);
            }

            return output;
        }

        private static Dictionary<string, TableRecord> ReadDirectory(byte[] font)
        {
            var result = new Dictionary<string, TableRecord>(StringComparer.Ordinal);
            if (font == null || font.Length < 12) return result;

            var numTables = ReadUInt16(font, 4);
            for (var i = 0; i < numTables; i++)
            {
                var record = 12 + i * 16;
                if (record + 16 > font.Length) break;

                var record1 = new TableRecord
                {
                    Tag = System.Text.Encoding.ASCII.GetString(font, record, 4),
                    Checksum = ReadUInt32(font, record + 4),
                    Offset = (int)ReadUInt32(font, record + 8),
                    Length = (int)ReadUInt32(font, record + 12)
                };

                if (record1.Offset < 0 || record1.Offset + record1.Length > font.Length) continue;
                result[record1.Tag] = record1;
            }
            return result;
        }

        private static IEnumerable<int> Components(byte[] font, TableRecord glyf, int[] offsets, int gid)
        {
            var result = new List<int>();
            if (gid + 1 >= offsets.Length) return result;

            var start = glyf.Offset + offsets[gid];
            var length = offsets[gid + 1] - offsets[gid];
            if (length < 10 || start + 10 > font.Length) return result;

            var contours = ReadInt16(font, start);
            if (contours >= 0) return result;   // 简单字形，没有组件

            var p = start + 10;
            var end = start + length;
            int flags;
            do
            {
                if (p + 4 > end) break;
                flags = ReadUInt16(font, p);
                var component = ReadUInt16(font, p + 2);
                result.Add(component);
                p += 4;

                p += (flags & 0x0002) != 0 ? 4 : 2;
                if ((flags & 0x0008) != 0) p += 2;
                else if ((flags & 0x0040) != 0) p += 4;
                else if ((flags & 0x0080) != 0) p += 8;
            } while ((flags & 0x0020) != 0);

            return result;
        }

        private static uint Checksum(byte[] data, int offset, int length)
        {
            uint sum = 0;
            var end = offset + length;
            for (var i = offset; i < end; i += 4)
            {
                uint value = 0;
                for (var j = 0; j < 4; j++)
                {
                    value <<= 8;
                    if (i + j < end) value |= data[i + j];
                }
                sum += value;
            }
            return sum;
        }

        private static byte[] Grow(byte[] data, int size)
        {
            if (data.Length >= size) return data;
            var result = new byte[size];
            Array.Copy(data, result, data.Length);
            return result;
        }

        private static void WriteTag(byte[] data, int offset, string tag)
        {
            for (var i = 0; i < 4; i++) data[offset + i] = (byte)tag[i];
        }

        private static void WriteUInt16(byte[] data, int offset, ushort value)
        {
            data[offset] = (byte)(value >> 8);
            data[offset + 1] = (byte)value;
        }

        private static void WriteUInt32(byte[] data, int offset, uint value)
        {
            data[offset] = (byte)(value >> 24);
            data[offset + 1] = (byte)(value >> 16);
            data[offset + 2] = (byte)(value >> 8);
            data[offset + 3] = (byte)value;
        }

        private static int ReadUInt16(byte[] data, int offset)
        {
            return (data[offset] << 8) | data[offset + 1];
        }

        private static short ReadInt16(byte[] data, int offset)
        {
            return (short)ReadUInt16(data, offset);
        }

        private static uint ReadUInt32(byte[] data, int offset)
        {
            return ((uint)data[offset] << 24) | ((uint)data[offset + 1] << 16) |
                   ((uint)data[offset + 2] << 8) | data[offset + 3];
        }
    }
}
