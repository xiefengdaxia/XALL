using System;
using System.Drawing;
using System.Drawing.Imaging;
using System.IO;
using System.Runtime.InteropServices;

namespace XSlide.Samples
{
    /// <summary>
    /// 从 Windows Shell 取「某扩展名文件的默认图标」（256×256，退回 48/32）。
    /// 只用于示例生成图标；库本身不依赖 System.Drawing / Windows Shell。
    /// </summary>
    internal static class ShellIcons
    {
        public static byte[] ForExtension(string extension)
        {
            if (string.IsNullOrEmpty(extension)) extension = ".bin";
            if (!extension.StartsWith(".")) extension = "." + extension;

            var probe = Path.Combine(Path.GetTempPath(), "xall-icon-" + Guid.NewGuid().ToString("N") + extension);
            try
            {
                File.WriteAllBytes(probe, new byte[] { 0 });

                using (var bitmap = Load(probe))
                using (var trimmed = Trim(bitmap))
                using (var stream = new MemoryStream())
                {
                    trimmed.Save(stream, ImageFormat.Png);
                    return stream.ToArray();
                }
            }
            finally
            {
                try { File.Delete(probe); } catch { }
            }
        }

        private static Bitmap Trim(Bitmap bitmap)
        {
            var minX = bitmap.Width;
            var minY = bitmap.Height;
            var maxX = -1;
            var maxY = -1;

            for (var y = 0; y < bitmap.Height; y++)
            {
                for (var x = 0; x < bitmap.Width; x++)
                {
                    if (bitmap.GetPixel(x, y).A <= 8) continue;
                    if (x < minX) minX = x;
                    if (y < minY) minY = y;
                    if (x > maxX) maxX = x;
                    if (y > maxY) maxY = y;
                }
            }

            if (maxX < 0 || minX >= maxX || minY >= maxY) return bitmap;

            var rect = Rectangle.FromLTRB(minX, minY, maxX + 1, maxY + 1);
            return bitmap.Clone(rect, PixelFormat.Format32bppArgb);
        }

        private static Bitmap Load(string path)
        {
            foreach (var size in new[] { Jumbo, ExtraLarge })
            {
                try
                {
                    var bitmap = FromImageList(path, size);
                    if (bitmap != null) return bitmap;
                }
                catch
                {
                    // 某些系统没有 jumbo 图像列表，继续退回。
                }
            }

            var info = new SHFILEINFO();
            var result = SHGetFileInfo(path, 0, ref info, (uint)Marshal.SizeOf(typeof(SHFILEINFO)),
                SHGFI_ICON | SHGFI_LARGEICON);
            if (result != IntPtr.Zero && info.hIcon != IntPtr.Zero)
            {
                try
                {
                    using (var icon = Icon.FromHandle(info.hIcon))
                    {
                        return icon.ToBitmap();
                    }
                }
                finally
                {
                    DestroyIcon(info.hIcon);
                }
            }

            using (var icon = Icon.ExtractAssociatedIcon(path))
            {
                return icon == null ? new Bitmap(32, 32) : icon.ToBitmap();
            }
        }

        private static Bitmap FromImageList(string path, int imageList)
        {
            var info = new SHFILEINFO();
            var result = SHGetFileInfo(path, 0, ref info, (uint)Marshal.SizeOf(typeof(SHFILEINFO)),
                SHGFI_SYSICONINDEX);
            if (result == IntPtr.Zero) return null;

            IImageList list;
            var iid = new Guid("46EB5926-582E-4017-9FDF-E8998DAA0950");
            var hr = SHGetImageList(imageList, ref iid, out list);
            if (hr != 0 || list == null) return null;

            IntPtr handle;
            hr = list.GetIcon(info.iIcon, ILD_TRANSPARENT, out handle);
            if (hr != 0 || handle == IntPtr.Zero) return null;

            try
            {
                using (var icon = Icon.FromHandle(handle))
                {
                    return icon.ToBitmap();
                }
            }
            finally
            {
                DestroyIcon(handle);
            }
        }

        private const uint SHGFI_ICON = 0x000000100;
        private const uint SHGFI_LARGEICON = 0x000000000;
        private const uint SHGFI_SYSICONINDEX = 0x000004000;
        private const int ILD_TRANSPARENT = 0x00000001;
        private const int ExtraLarge = 0x2;   // SHIL_EXTRALARGE, 48x48
        private const int Jumbo = 0x4;        // SHIL_JUMBO, 256x256

        [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
        private struct SHFILEINFO
        {
            public IntPtr hIcon;
            public int iIcon;
            public uint dwAttributes;
            [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 260)]
            public string szDisplayName;
            [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 80)]
            public string szTypeName;
        }

        [ComImport]
        [Guid("46EB5926-582E-4017-9FDF-E8998DAA0950")]
        [InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
        private interface IImageList
        {
            [PreserveSig] int Add(IntPtr hbmImage, IntPtr hbmMask, out int pi);
            [PreserveSig] int ReplaceIcon(int i, IntPtr hicon, out int pi);
            [PreserveSig] int SetOverlayImage(int iImage, int iOverlay);
            [PreserveSig] int Replace(int i, IntPtr hbmImage, IntPtr hbmMask);
            [PreserveSig] int AddMasked(IntPtr hbmImage, int crMask, out int pi);
            [PreserveSig] int Draw(IntPtr pimldp);
            [PreserveSig] int Remove(int i);
            [PreserveSig] int GetIcon(int i, int flags, out IntPtr picon);
        }

        [DllImport("shell32.dll", CharSet = CharSet.Unicode)]
        private static extern IntPtr SHGetFileInfo(string path, uint attributes, ref SHFILEINFO info,
            uint infoSize, uint flags);

        [DllImport("shell32.dll", EntryPoint = "#727")]
        private static extern int SHGetImageList(int imageList, ref Guid iid, out IImageList list);

        [DllImport("user32.dll")]
        private static extern bool DestroyIcon(IntPtr handle);
    }
}
