using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Text.RegularExpressions;
using Jxls.Common;
using NPOI.OpenXmlFormats.Spreadsheet;
using NPOI.SS.UserModel;
using NPOI.XSSF.UserModel;

namespace Jxls.Transform.Npoi
{
    /// <summary>
    /// Pre-write action that applies a cross-platform background watermark image (custom PNG bytes or
    /// pure-managed diagonal text watermark with zero <c>System.Drawing</c> dependency) to output XSSF sheets.
    /// </summary>
    public class WatermarkPreWriteAction : IPreWriteAction
    {
        private static readonly Regex ExpressionPattern = new(@"\$\{([^}]+)\}", RegexOptions.Compiled);

        private readonly string? _text;
        private readonly byte[]? _customImageBytes;
        private readonly byte _opacity;
        private readonly int _width;
        private readonly int _height;
        private readonly string[]? _sheetNames;

        /// <summary>
        /// Creates a diagonal text watermark rendered purely in managed C# (cross-platform, no native GDI+).
        /// Supports <c>${expr}</c> interpolation from the JXLS context.
        /// </summary>
        public WatermarkPreWriteAction(
            string text,
            byte opacity = 48,
            int width = 520,
            int height = 320,
            params string[]? sheetNames)
        {
            if (string.IsNullOrWhiteSpace(text))
            {
                throw new ArgumentException("Watermark text cannot be null or empty.", nameof(text));
            }
            _text = text;
            _opacity = opacity;
            _width = Math.Max(120, width);
            _height = Math.Max(80, height);
            _sheetNames = sheetNames;
        }

        /// <summary>
        /// Creates a sheet background watermark from custom PNG image bytes.
        /// </summary>
        public WatermarkPreWriteAction(byte[] pngImageBytes, params string[]? sheetNames)
        {
            if (pngImageBytes == null || pngImageBytes.Length == 0)
            {
                throw new ArgumentException("Watermark image bytes cannot be null or empty.", nameof(pngImageBytes));
            }
            _customImageBytes = pngImageBytes;
            _sheetNames = sheetNames;
        }

        public void PreWrite(ITransformer transformer, IPublicContext context)
        {
            if (transformer is not NpoiTransformer npoiTransformer)
            {
                return;
            }

            XSSFWorkbook? xwb = npoiTransformer.GetXSSFWorkbook();
            if (xwb == null)
            {
                return;
            }

            byte[] pngBytes;
            if (_customImageBytes != null)
            {
                pngBytes = _customImageBytes;
            }
            else
            {
                string resolvedText = ResolveExpressions(_text!, context);
                if (string.IsNullOrWhiteSpace(resolvedText))
                {
                    return;
                }
                pngBytes = GenerateDiagonalTextPng(resolvedText, _width, _height, _opacity);
            }

            int pictureIdx = xwb.AddPicture(pngBytes, PictureType.PNG);
            var pictures = xwb.GetAllPictures();
            if (pictureIdx < 0 || pictureIdx >= pictures.Count || pictures[pictureIdx] is not XSSFPictureData pictureData)
            {
                return;
            }

            for (int i = 0; i < xwb.NumberOfSheets; i++)
            {
                if (xwb.GetSheetAt(i) is not XSSFSheet xssfSheet)
                {
                    continue;
                }

                if (!MatchesSheetFilter(xssfSheet.SheetName))
                {
                    continue;
                }

                var relPart = xssfSheet.AddRelation(null, XSSFRelation.IMAGES, pictureData);
                string relId = relPart.Relationship.Id;
                CT_Worksheet ctWorksheet = xssfSheet.GetCTWorksheet();
                ctWorksheet.picture = new CT_SheetBackgroundPicture { id = relId };
            }
        }

        private bool MatchesSheetFilter(string sheetName)
        {
            if (_sheetNames == null || _sheetNames.Length == 0)
            {
                return true;
            }
            foreach (string name in _sheetNames)
            {
                if (string.Equals(name, sheetName, StringComparison.OrdinalIgnoreCase))
                {
                    return true;
                }
            }
            return false;
        }

        private static string ResolveExpressions(string template, IPublicContext context)
        {
            if (template.IndexOf("${", StringComparison.Ordinal) < 0)
            {
                return template;
            }
            return ExpressionPattern.Replace(template, match =>
            {
                string expr = match.Groups[1].Value.Trim();
                object? val = context.Evaluate(expr);
                return val?.ToString() ?? string.Empty;
            });
        }

        /// <summary>
        /// Renders a clean, semi-transparent diagonal text PNG using an embedded 5x7 bitmap font
        /// and standard zlib/Deflate compression (zero external or OS-specific dependencies).
        /// </summary>
        public static byte[] GenerateDiagonalTextPng(string text, int width, int height, byte opacity)
        {
            byte[] rgba = new byte[width * height * 4];
            string upper = text.Trim().ToUpperInvariant();
            if (upper.Length > 0)
            {
                const int glyphW = 5;
                const int glyphH = 7;
                const int glyphSpacing = 2;
                int totalUnitsW = upper.Length * (glyphW + glyphSpacing) - glyphSpacing;
                int scale = Math.Max(2, Math.Min(6, (int)((width * 0.72) / Math.Max(1, totalUnitsW))));
                int textW = totalUnitsW * scale;
                int textH = glyphH * scale;

                double cx = width / 2.0;
                double cy = height / 2.0;
                double angle = -28.0 * Math.PI / 180.0;
                double cos = Math.Cos(angle);
                double sin = Math.Sin(angle);

                for (int charIdx = 0; charIdx < upper.Length; charIdx++)
                {
                    byte[] glyph = GetGlyph(upper[charIdx]);
                    int baseUnitX = charIdx * (glyphW + glyphSpacing);

                    for (int gy = 0; gy < glyphH; gy++)
                    {
                        byte rowBits = glyph[gy];
                        for (int gx = 0; gx < glyphW; gx++)
                        {
                            if ((rowBits & (1 << (glyphW - 1 - gx))) == 0)
                            {
                                continue;
                            }

                            int localStartX = (baseUnitX + gx) * scale;
                            int localStartY = gy * scale;
                            for (int sy = 0; sy < scale; sy++)
                            {
                                double dy = (localStartY + sy) - textH / 2.0;
                                for (int sx = 0; sx < scale; sx++)
                                {
                                    double dx = (localStartX + sx) - textW / 2.0;
                                    int px = (int)Math.Round(cx + dx * cos - dy * sin);
                                    int py = (int)Math.Round(cy + dx * sin + dy * cos);
                                    if (px >= 0 && px < width && py >= 0 && py < height)
                                    {
                                        int offset = (py * width + px) * 4;
                                        rgba[offset] = 150;     // R
                                        rgba[offset + 1] = 150; // G
                                        rgba[offset + 2] = 150; // B
                                        rgba[offset + 3] = opacity;
                                    }
                                }
                            }
                        }
                    }
                }
            }

            return EncodeRgbaPng(width, height, rgba);
        }

        private static byte[] EncodeRgbaPng(int width, int height, byte[] rgba)
        {
            using var ms = new MemoryStream();
            // PNG signature
            ms.Write(new byte[] { 137, 80, 78, 71, 13, 10, 26, 10 }, 0, 8);

            // IHDR
            var ihdr = new byte[13];
            WriteBigEndianInt32(ihdr, 0, width);
            WriteBigEndianInt32(ihdr, 4, height);
            ihdr[8] = 8; // bit depth
            ihdr[9] = 6; // color type RGBA
            ihdr[10] = 0;
            ihdr[11] = 0;
            ihdr[12] = 0;
            WriteChunk(ms, "IHDR", ihdr);

            // Raw scanlines (filter byte 0 + RGBA per row)
            int stride = width * 4;
            byte[] raw = new byte[height * (stride + 1)];
            for (int y = 0; y < height; y++)
            {
                raw[y * (stride + 1)] = 0; // None filter
                Buffer.BlockCopy(rgba, y * stride, raw, y * (stride + 1) + 1, stride);
            }

            byte[] zlibData = CompressZlib(raw);
            WriteChunk(ms, "IDAT", zlibData);
            WriteChunk(ms, "IEND", Array.Empty<byte>());
            return ms.ToArray();
        }

        private static byte[] CompressZlib(byte[] data)
        {
            using var output = new MemoryStream();
            // Zlib header (CMF=0x78, FLG=0x9C)
            output.WriteByte(0x78);
            output.WriteByte(0x9C);
            using (var deflate = new DeflateStream(output, CompressionLevel.Fastest, leaveOpen: true))
            {
                deflate.Write(data, 0, data.Length);
            }
            uint adler = ComputeAdler32(data);
            var adlerBytes = new byte[4];
            WriteBigEndianInt32(adlerBytes, 0, (int)adler);
            output.Write(adlerBytes, 0, 4);
            return output.ToArray();
        }

        private static void WriteChunk(Stream stream, string type, byte[] data)
        {
            var lenBytes = new byte[4];
            WriteBigEndianInt32(lenBytes, 0, data.Length);
            stream.Write(lenBytes, 0, 4);

            var typeBytes = new byte[] { (byte)type[0], (byte)type[1], (byte)type[2], (byte)type[3] };
            stream.Write(typeBytes, 0, 4);
            if (data.Length > 0)
            {
                stream.Write(data, 0, data.Length);
            }

            uint crc = ComputeCrc32(typeBytes, data);
            var crcBytes = new byte[4];
            WriteBigEndianInt32(crcBytes, 0, (int)crc);
            stream.Write(crcBytes, 0, 4);
        }

        private static void WriteBigEndianInt32(byte[] buffer, int offset, int value)
        {
            buffer[offset] = (byte)((value >> 24) & 0xFF);
            buffer[offset + 1] = (byte)((value >> 16) & 0xFF);
            buffer[offset + 2] = (byte)((value >> 8) & 0xFF);
            buffer[offset + 3] = (byte)(value & 0xFF);
        }

        private static uint ComputeAdler32(byte[] data)
        {
            const uint mod = 65521;
            uint a = 1;
            uint b = 0;
            for (int i = 0; i < data.Length; i++)
            {
                a = (a + data[i]) % mod;
                b = (b + a) % mod;
            }
            return (b << 16) | a;
        }

        private static readonly uint[] CrcTable = BuildCrcTable();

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

        private static uint ComputeCrc32(byte[] typeBytes, byte[] data)
        {
            uint c = 0xFFFFFFFFu;
            for (int i = 0; i < typeBytes.Length; i++)
            {
                c = CrcTable[(c ^ typeBytes[i]) & 0xFF] ^ (c >> 8);
            }
            for (int i = 0; i < data.Length; i++)
            {
                c = CrcTable[(c ^ data[i]) & 0xFF] ^ (c >> 8);
            }
            return c ^ 0xFFFFFFFFu;
        }

        private static readonly Dictionary<char, byte[]> Font5x7 = new()
        {
            ['A'] = new byte[] { 0x0E, 0x11, 0x11, 0x1F, 0x11, 0x11, 0x11 },
            ['B'] = new byte[] { 0x1E, 0x11, 0x11, 0x1E, 0x11, 0x11, 0x1E },
            ['C'] = new byte[] { 0x0E, 0x11, 0x10, 0x10, 0x10, 0x11, 0x0E },
            ['D'] = new byte[] { 0x1C, 0x12, 0x11, 0x11, 0x11, 0x12, 0x1C },
            ['E'] = new byte[] { 0x1F, 0x10, 0x10, 0x1E, 0x10, 0x10, 0x1F },
            ['F'] = new byte[] { 0x1F, 0x10, 0x10, 0x1E, 0x10, 0x10, 0x10 },
            ['G'] = new byte[] { 0x0E, 0x11, 0x10, 0x17, 0x11, 0x11, 0x0F },
            ['H'] = new byte[] { 0x11, 0x11, 0x11, 0x1F, 0x11, 0x11, 0x11 },
            ['I'] = new byte[] { 0x0E, 0x04, 0x04, 0x04, 0x04, 0x04, 0x0E },
            ['J'] = new byte[] { 0x07, 0x02, 0x02, 0x02, 0x12, 0x12, 0x0C },
            ['K'] = new byte[] { 0x11, 0x12, 0x14, 0x18, 0x14, 0x12, 0x11 },
            ['L'] = new byte[] { 0x10, 0x10, 0x10, 0x10, 0x10, 0x10, 0x1F },
            ['M'] = new byte[] { 0x11, 0x1B, 0x15, 0x15, 0x11, 0x11, 0x11 },
            ['N'] = new byte[] { 0x11, 0x19, 0x15, 0x13, 0x11, 0x11, 0x11 },
            ['O'] = new byte[] { 0x0E, 0x11, 0x11, 0x11, 0x11, 0x11, 0x0E },
            ['P'] = new byte[] { 0x1E, 0x11, 0x11, 0x1E, 0x10, 0x10, 0x10 },
            ['Q'] = new byte[] { 0x0E, 0x11, 0x11, 0x11, 0x15, 0x12, 0x0D },
            ['R'] = new byte[] { 0x1E, 0x11, 0x11, 0x1E, 0x14, 0x12, 0x11 },
            ['S'] = new byte[] { 0x0F, 0x10, 0x10, 0x0E, 0x01, 0x01, 0x1E },
            ['T'] = new byte[] { 0x1F, 0x04, 0x04, 0x04, 0x04, 0x04, 0x04 },
            ['U'] = new byte[] { 0x11, 0x11, 0x11, 0x11, 0x11, 0x11, 0x0E },
            ['V'] = new byte[] { 0x11, 0x11, 0x11, 0x11, 0x11, 0x0A, 0x04 },
            ['W'] = new byte[] { 0x11, 0x11, 0x11, 0x15, 0x15, 0x1B, 0x11 },
            ['X'] = new byte[] { 0x11, 0x11, 0x0A, 0x04, 0x0A, 0x11, 0x11 },
            ['Y'] = new byte[] { 0x11, 0x11, 0x0A, 0x04, 0x04, 0x04, 0x04 },
            ['Z'] = new byte[] { 0x1F, 0x01, 0x02, 0x04, 0x08, 0x10, 0x1F },
            ['0'] = new byte[] { 0x0E, 0x11, 0x13, 0x15, 0x19, 0x11, 0x0E },
            ['1'] = new byte[] { 0x04, 0x0C, 0x04, 0x04, 0x04, 0x04, 0x0E },
            ['2'] = new byte[] { 0x0E, 0x11, 0x01, 0x02, 0x04, 0x08, 0x1F },
            ['3'] = new byte[] { 0x1E, 0x01, 0x01, 0x0E, 0x01, 0x01, 0x1E },
            ['4'] = new byte[] { 0x02, 0x06, 0x0A, 0x12, 0x1F, 0x02, 0x02 },
            ['5'] = new byte[] { 0x1F, 0x10, 0x1E, 0x01, 0x01, 0x11, 0x0E },
            ['6'] = new byte[] { 0x06, 0x08, 0x10, 0x1E, 0x11, 0x11, 0x0E },
            ['7'] = new byte[] { 0x1F, 0x01, 0x02, 0x04, 0x08, 0x08, 0x08 },
            ['8'] = new byte[] { 0x0E, 0x11, 0x11, 0x0E, 0x11, 0x11, 0x0E },
            ['9'] = new byte[] { 0x0E, 0x11, 0x11, 0x0F, 0x01, 0x02, 0x0C },
            ['-'] = new byte[] { 0x00, 0x00, 0x00, 0x1F, 0x00, 0x00, 0x00 },
            ['.'] = new byte[] { 0x00, 0x00, 0x00, 0x00, 0x00, 0x0C, 0x0C },
            ['/'] = new byte[] { 0x01, 0x02, 0x02, 0x04, 0x08, 0x08, 0x10 },
            [' '] = new byte[] { 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00 }
        };

        private static byte[] GetGlyph(char ch)
            => Font5x7.TryGetValue(ch, out var glyph) ? glyph : Font5x7[' '];
    }
}
