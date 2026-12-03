using System;
using System.Collections.Generic;
using System.IO;
using System.Text;

namespace XAll.XSlide
{
    /// <summary>
    /// 把任意文件包装成 PowerPoint 的 OLE Package（progId=Package）：
    /// 复合文档里放 \x01CompObj 与 \x01Ole10Native 两个流。
    /// Ole10Native 必须同时写 ANSI 段和 Unicode 段（Vista 之后的资源管理器按 Unicode 段提取文件），
    /// 只写 ANSI 段会导致双击打开时文件名/内容错乱。
    /// </summary>
    internal static class OlePackage
    {
        // "OLE Package" 的 CompObj（固定 76 字节，来自 PowerPoint 自身产物）
        private static readonly byte[] CompObj = Convert.FromBase64String(
            "AQD+/wMKAAD/////DAADAAAAAADAAAAAAAAARgwAAABPTEUgUGFja2FnZQAAAAAACAAAAFBhY2thZ2UA9DmycQAAAAAAAAAAAAAAAA==");

        // flags 之后、临时路径之前的固定前缀：reserved(2) + format(2)
        private static readonly byte[] FixedPrefix = { 0x00, 0x00, 0x03, 0x00 };

        public static byte[] Build(byte[] file, string fileName, string sourcePath)
        {
            if (file == null) throw new ArgumentNullException("file");
            if (string.IsNullOrEmpty(fileName)) fileName = "attachment.bin";

            var native = BuildNative(file, fileName, sourcePath);
            return CfbWriter.Build(new List<CfbStream>
            {
                new CfbStream { Name = "\u0001CompObj", Data = CompObj },
                new CfbStream { Name = "\u0001Ole10Native", Data = native }
            });
        }

        private static byte[] BuildNative(byte[] file, string fileName, string sourcePath)
        {
            var display = fileName;
            var temp = Path.Combine(Path.GetTempPath(), fileName);
            var original = string.IsNullOrEmpty(sourcePath) ? temp : sourcePath;

            var tempAnsi = Encoding.Default.GetBytes(temp);

            using (var stream = new MemoryStream())
            {
                WriteUInt32(stream, 0);          // 总长度，最后回填
                WriteUInt16(stream, 2);          // flags
                WriteAnsiString(stream, display);
                WriteAnsiString(stream, original);
                stream.Write(FixedPrefix, 0, FixedPrefix.Length);

                // 临时路径是「长度前缀 + ANSI 字符串」，长度包含结尾的 0。
                // 这里必须是实际长度；写死会导致解析错位、提取出的文件尾部多出字节。
                WriteUInt32(stream, (uint)(tempAnsi.Length + 1));
                stream.Write(tempAnsi, 0, tempAnsi.Length);
                stream.WriteByte(0);

                WriteUInt32(stream, (uint)file.Length);
                stream.Write(file, 0, file.Length);

                // Unicode 段：临时路径、显示名、原始路径（长度是字符数，无结尾 0）。
                WriteUnicodeString(stream, temp);
                WriteUnicodeString(stream, display);
                WriteUnicodeString(stream, original);

                var bytes = stream.ToArray();
                var total = bytes.Length - 4;
                bytes[0] = (byte)total;
                bytes[1] = (byte)(total >> 8);
                bytes[2] = (byte)(total >> 16);
                bytes[3] = (byte)(total >> 24);
                return bytes;
            }
        }

        private static void WriteAnsiString(Stream stream, string value)
        {
            var bytes = Encoding.Default.GetBytes(value ?? string.Empty);
            stream.Write(bytes, 0, bytes.Length);
            stream.WriteByte(0);
        }

        private static void WriteUnicodeString(Stream stream, string value)
        {
            value = value ?? string.Empty;
            WriteUInt32(stream, (uint)value.Length);
            var bytes = Encoding.Unicode.GetBytes(value);
            stream.Write(bytes, 0, bytes.Length);
        }

        private static void WriteUInt16(Stream stream, ushort value)
        {
            stream.WriteByte((byte)value);
            stream.WriteByte((byte)(value >> 8));
        }

        private static void WriteUInt32(Stream stream, uint value)
        {
            stream.WriteByte((byte)value);
            stream.WriteByte((byte)(value >> 8));
            stream.WriteByte((byte)(value >> 16));
            stream.WriteByte((byte)(value >> 24));
        }
    }
}
