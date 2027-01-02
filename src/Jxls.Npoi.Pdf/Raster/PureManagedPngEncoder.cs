using System;
using System.IO;
using System.IO.Compression;
using System.Text;

namespace Jxls.Npoi.Pdf.Raster
{
    /// <summary>
    /// 100% pure-managed RGBA PNG encoder (ISO/IEC 15948) producing standard <c>IHDR</c>/<c>IDAT</c>/<c>IEND</c>
    /// streams using <see cref="DeflateStream"/> + RFC 1950 zlib + IEEE 802.3 CRC32. Zero native dependencies.
    /// </summary>
    internal static class PureManagedPngEncoder
    {
        private static readonly byte[] PngSignature = { 0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A };
        private static readonly uint[] CrcTable = BuildCrcTable();

        public static byte[] EncodeRgba(int width, int height, byte[] rgba)
        {
            if (width <= 0) throw new ArgumentOutOfRangeException(nameof(width));
            if (height <= 0) throw new ArgumentOutOfRangeException(nameof(height));
            if (rgba == null || rgba.Length < width * height * 4)
            {
                throw new ArgumentException("RGBA buffer is smaller than width * height * 4.", nameof(rgba));
            }

            using var ms = new MemoryStream();
            ms.Write(PngSignature, 0, PngSignature.Length);

            // IHDR: width(4), height(4), bitDepth(1)=8, colorType(1)=6(RGBA), comp(1)=0, filter(1)=0, interlace(1)=0
            byte[] ihdr = new byte[13];
            WriteBe32(ihdr, 0, (uint)width);
            WriteBe32(ihdr, 4, (uint)height);
            ihdr[8] = 8; // 8-bit
            ihdr[9] = 6; // RGBA
            ihdr[10] = 0;
            ihdr[11] = 0;
            ihdr[12] = 0;
            WriteChunk(ms, "IHDR", ihdr);

            // Build filtered scanlines (filter type 0 = None per row)
            int stride = width * 4;
            byte[] raw = new byte[height * (stride + 1)];
            for (int y = 0; y < height; y++)
            {
                int dstRow = y * (stride + 1);
                raw[dstRow] = 0; // Filter type 0
                Buffer.BlockCopy(rgba, y * stride, raw, dstRow + 1, stride);
            }

            byte[] zlib = ZlibCompress(raw);
            WriteChunk(ms, "IDAT", zlib);
            WriteChunk(ms, "IEND", Array.Empty<byte>());

            return ms.ToArray();
        }

        private static void WriteChunk(Stream stream, string type, byte[] data)
        {
            byte[] lenBuf = new byte[4];
            WriteBe32(lenBuf, 0, (uint)data.Length);
            stream.Write(lenBuf, 0, 4);

            byte[] typeBytes = Encoding.ASCII.GetBytes(type);
            stream.Write(typeBytes, 0, 4);
            if (data.Length > 0)
            {
                stream.Write(data, 0, data.Length);
            }

            uint crc = 0xFFFFFFFFu;
            crc = UpdateCrc(crc, typeBytes, 0, 4);
            if (data.Length > 0)
            {
                crc = UpdateCrc(crc, data, 0, data.Length);
            }
            crc ^= 0xFFFFFFFFu;

            byte[] crcBuf = new byte[4];
            WriteBe32(crcBuf, 0, crc);
            stream.Write(crcBuf, 0, 4);
        }

        private static byte[] ZlibCompress(byte[] input)
        {
            using var ms = new MemoryStream();
            ms.WriteByte(0x78);
            ms.WriteByte(0x9C);

            using (var deflate = new DeflateStream(ms, CompressionLevel.Optimal, leaveOpen: true))
            {
                deflate.Write(input, 0, input.Length);
            }

            uint s1 = 1;
            uint s2 = 0;
            for (int i = 0; i < input.Length; i++)
            {
                s1 = (s1 + input[i]) % 65521;
                s2 = (s2 + s1) % 65521;
            }
            uint adler = (s2 << 16) | s1;
            ms.WriteByte((byte)((adler >> 24) & 0xFF));
            ms.WriteByte((byte)((adler >> 16) & 0xFF));
            ms.WriteByte((byte)((adler >> 8) & 0xFF));
            ms.WriteByte((byte)(adler & 0xFF));
            return ms.ToArray();
        }

        private static uint[] BuildCrcTable()
        {
            var table = new uint[256];
            for (uint n = 0; n < 256; n++)
            {
                uint c = n;
                for (int k = 0; k < 8; k++)
                {
                    c = (c & 1) != 0 ? (0xEDB88320u ^ (c >> 1)) : (c >> 1);
                }
                table[n] = c;
            }
            return table;
        }

        private static uint UpdateCrc(uint crc, byte[] buf, int offset, int count)
        {
            for (int i = 0; i < count; i++)
            {
                crc = CrcTable[(crc ^ buf[offset + i]) & 0xFF] ^ (crc >> 8);
            }
            return crc;
        }

        private static void WriteBe32(byte[] buf, int offset, uint val)
        {
            buf[offset] = (byte)((val >> 24) & 0xFF);
            buf[offset + 1] = (byte)((val >> 16) & 0xFF);
            buf[offset + 2] = (byte)((val >> 8) & 0xFF);
            buf[offset + 3] = (byte)(val & 0xFF);
        }
    }
}
