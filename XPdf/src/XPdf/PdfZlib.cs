using System;
using System.IO;
using System.IO.Compression;

namespace XAll.XPdf
{
    /// <summary>
    /// PDF 的 /FlateDecode 要的是 zlib 包装（0x78 0x9C + raw deflate + Adler-32），
    /// 而 .NET 的 DeflateStream 只输出 raw deflate，所以这里手工加头和校验。
    /// </summary>
    internal static class PdfZlib
    {
        public static byte[] Compress(byte[] data)
        {
            if (data == null) data = new byte[0];

            using (var output = new MemoryStream())
            {
                output.WriteByte(0x78);
                output.WriteByte(0x9C);

                using (var deflate = new DeflateStream(output, CompressionMode.Compress, true))
                {
                    deflate.Write(data, 0, data.Length);
                }

                var adler = Adler32(data);
                output.WriteByte((byte)(adler >> 24));
                output.WriteByte((byte)(adler >> 16));
                output.WriteByte((byte)(adler >> 8));
                output.WriteByte((byte)adler);
                return output.ToArray();
            }
        }

        public static byte[] Decompress(byte[] zlib)
        {
            if (zlib == null || zlib.Length < 6)
                throw new InvalidDataException("zlib 数据太短。");

            using (var input = new MemoryStream(zlib, 2, zlib.Length - 2))
            using (var deflate = new DeflateStream(input, CompressionMode.Decompress))
            using (var output = new MemoryStream())
            {
                deflate.CopyTo(output);
                return output.ToArray();
            }
        }

        private static uint Adler32(byte[] data)
        {
            uint a = 1, b = 0;
            for (var i = 0; i < data.Length; i++)
            {
                a = (a + data[i]) % 65521;
                b = (b + a) % 65521;
            }
            return (b << 16) | a;
        }
    }
}
