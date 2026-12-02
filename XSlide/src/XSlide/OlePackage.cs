using System;
using System.Collections.Generic;
using System.IO;
using System.Text;

namespace XAll.XSlide
{
    /// <summary>
    /// 把任意文件包装成 PowerPoint 的 OLE Package（progId=Package）：
    /// 复合文档里放 \x01CompObj 与 \x01Ole10Native 两个流。
    /// </summary>
    internal static class OlePackage
    {
        // "OLE Package" 的 CompObj（固定 76 字节，来自 PowerPoint 自身产物）
        private static readonly byte[] CompObj = Convert.FromBase64String(
            "AQD+/wMKAAD/////DAADAAAAAADAAAAAAAAARgwAAABPTEUgUGFja2FnZQAAAAAACAAAAFBhY2thZ2UA9DmycQAAAAAAAAAAAAAAAA==");

        // Ole10Native 头里固定的一段（flags 之后、临时路径之前）
        private static readonly byte[] FixedMiddle = { 0x00, 0x00, 0x03, 0x00, 0x61, 0x00, 0x00, 0x00 };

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
            var original = string.IsNullOrEmpty(sourcePath) ? @"C:\Temp\" + fileName : sourcePath;
            var temp = @"C:\Temp\" + fileName;

            using (var stream = new MemoryStream())
            {
                WriteUInt32(stream, 0);          // 总长度，最后回填
                WriteUInt16(stream, 2);          // flags
                WriteCString(stream, display);
                WriteCString(stream, original);
                stream.Write(FixedMiddle, 0, FixedMiddle.Length);
                WriteCString(stream, temp);
                WriteUInt32(stream, (uint)file.Length);
                stream.Write(file, 0, file.Length);

                var bytes = stream.ToArray();
                var total = bytes.Length - 4;
                bytes[0] = (byte)total;
                bytes[1] = (byte)(total >> 8);
                bytes[2] = (byte)(total >> 16);
                bytes[3] = (byte)(total >> 24);
                return bytes;
            }
        }

        private static void WriteCString(Stream stream, string value)
        {
            var bytes = Encoding.Default.GetBytes(value ?? string.Empty);
            stream.Write(bytes, 0, bytes.Length);
            stream.WriteByte(0);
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
