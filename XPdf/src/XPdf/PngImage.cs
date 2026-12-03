using System;
using System.Collections.Generic;
using System.IO;

namespace XAll.XPdf
{
    /// <summary>
    /// 最小 PNG 解码：8-bit、非隔行，支持灰度 / RGB / 调色板 / 灰度+Alpha / RGBA。
    /// 输出未压缩的像素（灰度 1 通道或 RGB 3 通道）和可选的 Alpha 通道。
    /// </summary>
    internal sealed class PngImage
    {
        public int Width;
        public int Height;
        public int Channels;      // 1 = 灰度, 3 = RGB
        public byte[] Pixels;
        public byte[] Alpha;      // 可空，单通道

        public static bool IsPng(byte[] data)
        {
            return data != null && data.Length >= 8 &&
                   data[0] == 0x89 && data[1] == 0x50 && data[2] == 0x4E && data[3] == 0x47 &&
                   data[4] == 0x0D && data[5] == 0x0A && data[6] == 0x1A && data[7] == 0x0A;
        }

        public static PngImage Load(byte[] data)
        {
            if (!IsPng(data)) throw new InvalidDataException("不是 PNG 文件。");

            int width = 0, height = 0, bitDepth = 0, colorType = 0, interlace = 0;
            byte[] palette = null;
            byte[] transparency = null;
            var idat = new MemoryStream();

            var offset = 8;
            while (offset + 8 <= data.Length)
            {
                var length = ReadInt32(data, offset);
                var type = System.Text.Encoding.ASCII.GetString(data, offset + 4, 4);
                var start = offset + 8;
                if (length < 0 || start + length > data.Length) break;

                if (type == "IHDR")
                {
                    width = ReadInt32(data, start);
                    height = ReadInt32(data, start + 4);
                    bitDepth = data[start + 8];
                    colorType = data[start + 9];
                    interlace = data[start + 12];
                }
                else if (type == "PLTE")
                {
                    palette = new byte[length];
                    Array.Copy(data, start, palette, 0, length);
                }
                else if (type == "tRNS")
                {
                    transparency = new byte[length];
                    Array.Copy(data, start, transparency, 0, length);
                }
                else if (type == "IDAT")
                {
                    idat.Write(data, start, length);
                }
                else if (type == "IEND")
                {
                    break;
                }

                offset = start + length + 4;   // 跳过 CRC
            }

            if (width <= 0 || height <= 0) throw new InvalidDataException("PNG 缺少 IHDR。");
            if (interlace != 0) throw new NotSupportedException("暂不支持隔行 PNG。");
            if (bitDepth != 8) throw new NotSupportedException("暂不支持 " + bitDepth + "-bit PNG。");

            var sourceChannels = colorType == 0 ? 1 : colorType == 2 ? 3 : colorType == 3 ? 1 :
                                 colorType == 4 ? 2 : colorType == 6 ? 4 : -1;
            if (sourceChannels < 0) throw new NotSupportedException("不支持的 PNG 颜色类型：" + colorType);

            var raw = PdfZlib.Decompress(idat.ToArray());
            var stride = width * sourceChannels;
            var expected = (stride + 1) * height;
            if (raw.Length < expected) throw new InvalidDataException("PNG 数据长度不足。");

            var pixels = Unfilter(raw, width, height, sourceChannels);

            var result = new PngImage { Width = width, Height = height };

            if (colorType == 3)
            {
                if (palette == null) throw new InvalidDataException("调色板 PNG 缺少 PLTE。");
                result.Channels = 3;
                result.Pixels = new byte[width * height * 3];
                for (var i = 0; i < width * height; i++)
                {
                    var index = pixels[i] * 3;
                    result.Pixels[i * 3] = palette[index];
                    result.Pixels[i * 3 + 1] = palette[index + 1];
                    result.Pixels[i * 3 + 2] = palette[index + 2];
                }
                if (transparency != null)
                {
                    result.Alpha = new byte[width * height];
                    for (var i = 0; i < width * height; i++)
                    {
                        var index = pixels[i];
                        result.Alpha[i] = index < transparency.Length ? transparency[index] : (byte)255;
                    }
                }
                return result;
            }

            if (colorType == 4 || colorType == 6)
            {
                var colorChannels = colorType == 4 ? 1 : 3;
                result.Channels = colorChannels;
                result.Pixels = new byte[width * height * colorChannels];
                result.Alpha = new byte[width * height];
                for (var i = 0; i < width * height; i++)
                {
                    for (var c = 0; c < colorChannels; c++)
                        result.Pixels[i * colorChannels + c] = pixels[i * sourceChannels + c];
                    result.Alpha[i] = pixels[i * sourceChannels + colorChannels];
                }
                return result;
            }

            result.Channels = colorType == 0 ? 1 : 3;
            result.Pixels = pixels;
            return result;
        }

        private static byte[] Unfilter(byte[] raw, int width, int height, int bpp)
        {
            var stride = width * bpp;
            var output = new byte[stride * height];
            var previous = new byte[stride];
            var current = new byte[stride];

            var source = 0;
            for (var y = 0; y < height; y++)
            {
                var filter = raw[source++];
                Array.Copy(raw, source, current, 0, stride);
                source += stride;

                for (var x = 0; x < stride; x++)
                {
                    int left = x >= bpp ? current[x - bpp] : 0;
                    int up = previous[x];
                    int upLeft = x >= bpp ? previous[x - bpp] : 0;

                    switch (filter)
                    {
                        case 0:
                            break;
                        case 1:
                            current[x] = (byte)(current[x] + left);
                            break;
                        case 2:
                            current[x] = (byte)(current[x] + up);
                            break;
                        case 3:
                            current[x] = (byte)(current[x] + ((left + up) >> 1));
                            break;
                        case 4:
                            current[x] = (byte)(current[x] + Paeth(left, up, upLeft));
                            break;
                        default:
                            throw new NotSupportedException("不支持的 PNG 过滤类型：" + filter);
                    }
                }

                Array.Copy(current, 0, output, y * stride, stride);
                var swap = previous;
                previous = current;
                current = swap;
            }
            return output;
        }

        private static int Paeth(int a, int b, int c)
        {
            var p = a + b - c;
            var pa = Math.Abs(p - a);
            var pb = Math.Abs(p - b);
            var pc = Math.Abs(p - c);
            if (pa <= pb && pa <= pc) return a;
            return pb <= pc ? b : c;
        }

        private static int ReadInt32(byte[] data, int offset)
        {
            return (data[offset] << 24) | (data[offset + 1] << 16) | (data[offset + 2] << 8) | data[offset + 3];
        }
    }
}
