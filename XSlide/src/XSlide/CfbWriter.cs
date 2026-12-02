using System;
using System.Collections.Generic;
using System.IO;
using System.Text;

namespace XAll.XSlide
{
    internal sealed class CfbStream
    {
        public string Name;
        public byte[] Data;
    }

    /// <summary>
    /// 最小 OLE 复合文档（CFB）写入器：只支持根目录 + 若干普通流，够 OLE Package 用。
    /// 大于 4096 字节的流走常规扇区，小的走 mini stream。
    /// </summary>
    internal static class CfbWriter
    {
        private const int SectorSize = 512;
        private const int MiniSectorSize = 64;
        private const int MiniCutoff = 4096;
        private const uint EndOfChain = 0xFFFFFFFE;
        private const uint FreeSector = 0xFFFFFFFF;
        private const uint FatSector = 0xFFFFFFFD;
        private const uint NoStream = 0xFFFFFFFF;

        public static byte[] Build(IList<CfbStream> streams)
        {
            var miniStreams = new List<CfbStream>();
            var largeStreams = new List<CfbStream>();
            foreach (var stream in streams)
            {
                if (stream.Data == null) stream.Data = new byte[0];
                if (stream.Data.Length < MiniCutoff) miniStreams.Add(stream);
                else largeStreams.Add(stream);
            }

            var miniStart = new Dictionary<CfbStream, int>();
            var miniSectorCount = 0;
            foreach (var stream in miniStreams)
            {
                miniStart[stream] = miniSectorCount;
                miniSectorCount += (stream.Data.Length + MiniSectorSize - 1) / MiniSectorSize;
            }
            var miniStreamSize = miniSectorCount * MiniSectorSize;
            var miniStreamSectors = (miniStreamSize + SectorSize - 1) / SectorSize;

            var largeSectors = 0;
            foreach (var stream in largeStreams)
            {
                largeSectors += (stream.Data.Length + SectorSize - 1) / SectorSize;
            }

            int fatSectors = 1, dirSector, miniFatSector, miniFatSectors, miniStreamStart;
            while (true)
            {
                dirSector = fatSectors;
                miniFatSector = dirSector + 1;
                miniFatSectors = Math.Max(1, (miniSectorCount + 127) / 128);
                miniStreamStart = miniFatSector + miniFatSectors;
                var dataStart = miniStreamStart + miniStreamSectors;
                var total = dataStart + largeSectors;
                var need = Math.Max(1, (total + 127) / 128);
                if (need <= fatSectors) break;
                fatSectors = need;
            }

            var dataStartSector = new Dictionary<CfbStream, int>();
            var cursor = miniStreamStart + miniStreamSectors;
            foreach (var stream in largeStreams)
            {
                dataStartSector[stream] = cursor;
                cursor += (stream.Data.Length + SectorSize - 1) / SectorSize;
            }
            var totalSectors = cursor;
            if (fatSectors > 109) throw new NotSupportedException("附件过大（超过约 28MB），暂不支持。");

            var fat = new uint[fatSectors * 128];
            for (var i = 0; i < fat.Length; i++) fat[i] = FreeSector;
            for (var i = 0; i < fatSectors; i++) fat[i] = FatSector;

            fat[dirSector] = EndOfChain;

            for (var i = 0; i < miniFatSectors; i++)
            {
                fat[miniFatSector + i] = i == miniFatSectors - 1
                    ? EndOfChain
                    : (uint)(miniFatSector + i + 1);
            }

            for (var i = 0; i < miniStreamSectors; i++)
            {
                fat[miniStreamStart + i] = i == miniStreamSectors - 1
                    ? EndOfChain
                    : (uint)(miniStreamStart + i + 1);
            }

            foreach (var stream in largeStreams)
            {
                var start = dataStartSector[stream];
                var count = (stream.Data.Length + SectorSize - 1) / SectorSize;
                for (var i = 0; i < count; i++)
                {
                    fat[start + i] = i == count - 1 ? EndOfChain : (uint)(start + i + 1);
                }
            }

            var miniFat = new uint[miniFatSectors * 128];
            for (var i = 0; i < miniFat.Length; i++) miniFat[i] = FreeSector;
            foreach (var stream in miniStreams)
            {
                var start = miniStart[stream];
                var count = (stream.Data.Length + MiniSectorSize - 1) / MiniSectorSize;
                for (var i = 0; i < count; i++)
                {
                    miniFat[start + i] = i == count - 1 ? EndOfChain : (uint)(start + i + 1);
                }
            }

            var miniStream = new byte[miniStreamSize];
            foreach (var stream in miniStreams)
            {
                Buffer.BlockCopy(stream.Data, 0, miniStream, miniStart[stream] * MiniSectorSize, stream.Data.Length);
            }

            var directory = BuildDirectory(streams, miniStart, dataStartSector, miniStreamSectors, miniStreamStart, miniStreamSize);

            using (var output = new MemoryStream())
            {
                WriteHeader(output, fatSectors, dirSector, miniFatSector, miniFatSectors, fat);
                WriteSector(output, BuildFatSector(fat, 0));
                for (var i = 1; i < fatSectors; i++) WriteSector(output, BuildFatSector(fat, i));
                WriteSector(output, directory);
                for (var i = 0; i < miniFatSectors; i++) WriteSector(output, BuildFatSector(miniFat, i));
                for (var i = 0; i < miniStreamSectors; i++)
                {
                    var sector = new byte[SectorSize];
                    var offset = i * SectorSize;
                    var count = Math.Min(SectorSize, miniStream.Length - offset);
                    if (count > 0) Buffer.BlockCopy(miniStream, offset, sector, 0, count);
                    WriteSector(output, sector);
                }
                foreach (var stream in largeStreams)
                {
                    var offset = 0;
                    while (offset < stream.Data.Length)
                    {
                        var sector = new byte[SectorSize];
                        var count = Math.Min(SectorSize, stream.Data.Length - offset);
                        Buffer.BlockCopy(stream.Data, offset, sector, 0, count);
                        WriteSector(output, sector);
                        offset += count;
                    }
                }

                var bytes = output.ToArray();
                if (bytes.Length < (totalSectors + 1) * SectorSize)
                {
                    Array.Resize(ref bytes, (totalSectors + 1) * SectorSize);
                }
                return bytes;
            }
        }

        private static void WriteHeader(Stream output, int fatSectors, int dirSector, int miniFatSector,
            int miniFatSectors, uint[] fat)
        {
            var header = new byte[SectorSize];
            header[0] = 0xD0; header[1] = 0xCF; header[2] = 0x11; header[3] = 0xE0;
            header[4] = 0xA1; header[5] = 0xB1; header[6] = 0x1A; header[7] = 0xE1;

            WriteUInt16(header, 24, 0x003E);
            WriteUInt16(header, 26, 0x0003);
            WriteUInt16(header, 28, 0xFFFE);
            WriteUInt16(header, 30, 9);
            WriteUInt16(header, 32, 6);
            WriteUInt32(header, 44, (uint)fatSectors);
            WriteUInt32(header, 48, (uint)dirSector);
            WriteUInt32(header, 56, (uint)MiniCutoff);
            WriteUInt32(header, 60, (uint)miniFatSector);
            WriteUInt32(header, 64, (uint)miniFatSectors);
            WriteUInt32(header, 68, EndOfChain);
            WriteUInt32(header, 72, 0);

            for (var i = 0; i < 109; i++)
            {
                WriteUInt32(header, 76 + i * 4, i < fatSectors ? (uint)i : FreeSector);
            }

            output.Write(header, 0, header.Length);
        }

        private static byte[] BuildDirectory(IList<CfbStream> streams,
            Dictionary<CfbStream, int> miniStart, Dictionary<CfbStream, int> dataStartSector,
            int miniStreamSectors, int miniStreamStart, int miniStreamSize)
        {
            var entries = new byte[512];
            WriteDirectoryEntry(entries, 0, "Root Entry", 5, NoStream, NoStream,
                (uint)(streams.Count > 0 ? 1 : NoStream),
                miniStreamSectors > 0 ? (uint)miniStreamStart : EndOfChain,
                (uint)miniStreamSize);

            for (var i = 0; i < streams.Count; i++)
            {
                var stream = streams[i];
                var isMini = stream.Data.Length < MiniCutoff;
                var start = isMini ? (uint)miniStart[stream] : (uint)dataStartSector[stream];
                var right = i + 1 < streams.Count ? (uint)(i + 2) : NoStream;
                WriteDirectoryEntry(entries, i + 1, stream.Name, 2, NoStream, right, NoStream, start, (uint)stream.Data.Length);
            }

            return entries;
        }

        private static void WriteDirectoryEntry(byte[] buffer, int index, string name, int type,
            uint left, uint right, uint child, uint start, uint size)
        {
            var offset = index * 128;
            var nameBytes = Encoding.Unicode.GetBytes(name);
            Buffer.BlockCopy(nameBytes, 0, buffer, offset, nameBytes.Length);
            WriteUInt16(buffer, offset + 64, (ushort)(nameBytes.Length + 2));
            buffer[offset + 66] = (byte)type;
            buffer[offset + 67] = 1;
            WriteUInt32(buffer, offset + 68, left);
            WriteUInt32(buffer, offset + 72, right);
            WriteUInt32(buffer, offset + 76, child);
            WriteUInt32(buffer, offset + 116, start);
            WriteUInt32(buffer, offset + 120, size);
        }

        private static byte[] BuildFatSector(uint[] fat, int index)
        {
            var sector = new byte[SectorSize];
            for (var i = 0; i < 128; i++)
            {
                WriteUInt32(sector, i * 4, fat[index * 128 + i]);
            }
            return sector;
        }

        private static void WriteSector(Stream output, byte[] data)
        {
            output.Write(data, 0, SectorSize);
        }

        private static void WriteUInt16(byte[] buffer, int offset, ushort value)
        {
            buffer[offset] = (byte)value;
            buffer[offset + 1] = (byte)(value >> 8);
        }

        private static void WriteUInt32(byte[] buffer, int offset, uint value)
        {
            buffer[offset] = (byte)value;
            buffer[offset + 1] = (byte)(value >> 8);
            buffer[offset + 2] = (byte)(value >> 16);
            buffer[offset + 3] = (byte)(value >> 24);
        }
    }
}
