using System;
using System.Collections.Generic;
using System.IO;
using System.Text;

namespace XAll.XPdf
{
    /// <summary>PDF 对象表 + xref 输出。</summary>
    internal sealed class PdfObjectWriter
    {
        private readonly List<byte[]> _objects = new List<byte[]>();

        public PdfObjectWriter()
        {
            _objects.Add(null); // 0 号对象保留
        }

        public int Reserve()
        {
            _objects.Add(new byte[0]);
            return _objects.Count - 1;
        }

        public void Replace(int id, string body)
        {
            _objects[id] = Encoding.ASCII.GetBytes(body);
        }

        public int Add(string body)
        {
            _objects.Add(Encoding.ASCII.GetBytes(body));
            return _objects.Count - 1;
        }

        public int AddStream(byte[] data, string extraDictionary)
        {
            if (data == null) data = new byte[0];

            var header = "<< /Length " + data.Length.ToString() + (extraDictionary ?? string.Empty) + " >>\nstream\n";
            using (var buffer = new MemoryStream())
            {
                var head = Encoding.ASCII.GetBytes(header);
                buffer.Write(head, 0, head.Length);
                buffer.Write(data, 0, data.Length);
                var tail = Encoding.ASCII.GetBytes("\nendstream");
                buffer.Write(tail, 0, tail.Length);
                _objects.Add(buffer.ToArray());
            }
            return _objects.Count - 1;
        }

        public byte[] Build(int rootId)
        {
            using (var output = new MemoryStream())
            {
                var header = Encoding.ASCII.GetBytes("%PDF-1.4\n%\u00E2\u00E3\u00CF\u00D3\n");
                output.Write(header, 0, header.Length);

                var offsets = new long[_objects.Count];
                for (var id = 1; id < _objects.Count; id++)
                {
                    offsets[id] = output.Position;
                    WriteAscii(output, id + " 0 obj\n");
                    var body = _objects[id];
                    output.Write(body, 0, body.Length);
                    WriteAscii(output, "\nendobj\n");
                }

                var xrefOffset = output.Position;
                WriteAscii(output, "xref\n0 " + _objects.Count + "\n");
                WriteAscii(output, "0000000000 65535 f \n");
                for (var id = 1; id < _objects.Count; id++)
                {
                    WriteAscii(output, offsets[id].ToString("D10") + " 00000 n \n");
                }

                WriteAscii(output,
                    "trailer\n<< /Size " + _objects.Count + " /Root " + rootId + " 0 R >>\nstartxref\n" +
                    xrefOffset + "\n%%EOF\n");

                return output.ToArray();
            }
        }

        private static void WriteAscii(Stream stream, string text)
        {
            var bytes = Encoding.ASCII.GetBytes(text);
            stream.Write(bytes, 0, bytes.Length);
        }
    }
}
