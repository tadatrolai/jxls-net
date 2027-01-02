using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using Jxls.Area;
using Jxls.Command;
using Jxls.Common;
using Jxls.Npoi.Barcodes.Encoders;
using Jxls.Transform.Npoi;
using NPOI.SS.UserModel;

namespace Jxls.Npoi.Barcodes
{
    /// <summary>
    /// Pure-managed, cross-platform 1D barcode rendering command (<c>jx:barcode</c>) supporting
    /// <c>Code128</c> (default) and <c>Code39</c> with zero <c>System.Drawing</c> dependency.
    /// Usage in Excel cell comment:
    /// <c>jx:barcode(value="item.Sku" format="Code128" height="60" moduleWidth="2" lastCell="C3")</c>.
    /// </summary>
    public class BarcodeCommand : AbstractCommand
    {
        public const string CommandName = "barcode";

        private IArea? _area;

        /// <summary>Expression evaluating to the barcode payload text.</summary>
        public string? Value { get; set; }

        /// <summary>
        /// Barcode symbology: <c>Code128</c> (default), <c>Code39</c>, <c>GS1-128</c>,
        /// <c>EAN13</c>, <c>UPCA</c>, <c>DataMatrix</c>, or <c>PDF417</c>.
        /// </summary>
        public string? Format { get; set; } = "Code128";

        /// <summary>Alias for <see cref="Format"/> so templates may use either <c>format="..."</c> or <c>type="..."</c>.</summary>
        public string? Type
        {
            get => Format;
            set => Format = value;
        }

        /// <summary>Bar image height in pixels (default <c>60</c>).</summary>
        public int Height { get; set; } = 60;

        /// <summary>Width of a single narrow module in pixels (default <c>2</c>).</summary>
        public int ModuleWidth { get; set; } = 2;

        /// <summary>Quiet zone margin in modules on left and right edges (default <c>10</c>).</summary>
        public int QuietZone { get; set; } = 10;

        /// <summary>Optional horizontal resize scale factor.</summary>
        public double? ScaleXValue { get; private set; }

        /// <summary>Optional vertical resize scale factor.</summary>
        public double? ScaleYValue { get; private set; }

        public string? ScaleX
        {
            get => ScaleXValue?.ToString(CultureInfo.InvariantCulture);
            set => ScaleXValue = string.IsNullOrWhiteSpace(value)
                ? null
                : double.Parse(value, CultureInfo.InvariantCulture);
        }

        public string? ScaleY
        {
            get => ScaleYValue?.ToString(CultureInfo.InvariantCulture);
            set => ScaleYValue = string.IsNullOrWhiteSpace(value)
                ? null
                : double.Parse(value, CultureInfo.InvariantCulture);
        }

        public override string Name => CommandName;

        public override ICommand AddArea(IArea area)
        {
            if (area == null)
            {
                return this;
            }
            if (AreaList.Count >= 1)
            {
                throw new JxlsException("You can only add 1 area to 'barcode' command.");
            }
            _area = area;
            return base.AddArea(area);
        }

        public override Size ApplyAt(CellRef cellRef, IContext context)
        {
            IArea area = _area ?? throw new InvalidOperationException("No area is defined for barcode command.");

            if (string.IsNullOrWhiteSpace(Value))
            {
                return area.Size;
            }

            object? evaluated = context.Evaluate(Value!);
            string? payload = evaluated?.ToString();
            if (string.IsNullOrEmpty(payload))
            {
                return area.Size;
            }

            byte[] pngBytes = GenerateBarcodePng(
                payload!,
                Format ?? "Code128",
                Math.Max(10, Height),
                Math.Max(1, ModuleWidth),
                Math.Max(0, QuietZone));

            if (area.Transformer is not NpoiTransformer transformer)
            {
                return area.Size;
            }

            var anchorAreaSize = new Size(area.Size.Width + 1, area.Size.Height + 1);
            var anchorArea = new AreaRef(cellRef, anchorAreaSize);
            EmbedPng(transformer.Workbook, anchorArea, pngBytes, ScaleXValue, ScaleYValue);

            return area.Size;
        }

        /// <summary>
        /// Renders a 1D or 2D barcode (<c>Code128</c>, <c>Code39</c>, <c>GS1-128</c>, <c>EAN13</c>, <c>UPCA</c>,
        /// <c>DataMatrix</c>, or <c>PDF417</c>) into a valid PNG byte array using pure managed C#.
        /// </summary>
        public static byte[] GenerateBarcodePng(string payload, string format = "Code128", int height = 60, int moduleWidth = 2, int quietZone = 10)
        {
            if (string.IsNullOrEmpty(payload)) throw new ArgumentException("Barcode payload cannot be empty.", nameof(payload));

            string fmt = (format ?? "Code128").Trim().ToUpperInvariant();
            if (fmt == "DATAMATRIX" || fmt == "DATA-MATRIX" || fmt == "DM")
            {
                bool[,] matrix = DataMatrixEncoder.Encode(payload);
                int scale = Math.Max(2, moduleWidth * 2);
                return RenderMatrixToPng(matrix, scale, scale, Math.Max(2, quietZone / 2));
            }
            if (fmt == "PDF417" || fmt == "PDF-417")
            {
                bool[,] matrix = Pdf417Encoder.Encode(payload);
                int mw = Math.Max(1, moduleWidth);
                int mh = Math.Max(3, mw * 3);
                return RenderMatrixToPng(matrix, mw, mh, Math.Max(4, quietZone / 2));
            }

            bool[] modules = fmt switch
            {
                "CODE128" or "CODE-128" => EncodeCode128B(payload),
                "GS1-128" or "GS1128" or "EAN128" or "EAN-128" => EncodeGs1128(payload),
                "CODE39" or "CODE-39" => EncodeCode39(payload),
                "EAN13" or "EAN-13" => EanUpcEncoder.EncodeEan13(payload),
                "UPCA" or "UPC-A" => EanUpcEncoder.EncodeUpcA(payload),
                _ => throw new JxlsException($"Unsupported barcode format '{format}'. Expected Code128, Code39, GS1-128, EAN13, UPCA, DataMatrix, or PDF417.")
            };

            return RenderModulesToPng(modules, Math.Max(10, height), Math.Max(1, moduleWidth), Math.Max(0, quietZone));
        }

        private static bool[] EncodeGs1128(string payload)
        {
            // Strip human-readable parentheses around GS1 Application Identifiers e.g. "(01)12345678901231(17)271231"
            string normalized = payload.Replace("(", "").Replace(")", "");
            const int startCodeB = 104;
            const int fnc1 = 102;
            const int stopCode = 106;

            var codes = new List<int>(normalized.Length + 4) { startCodeB, fnc1 };
            int checksum = startCodeB + (fnc1 * 1);

            for (int i = 0; i < normalized.Length; i++)
            {
                int ch = normalized[i];
                if (ch < 32 || ch > 126)
                {
                    throw new JxlsException($"GS1-128 supports printable ASCII characters (32..126), found '{normalized[i]}'.");
                }
                int code = ch - 32;
                codes.Add(code);
                checksum += code * (i + 2);
            }

            codes.Add(checksum % 103);
            codes.Add(stopCode);

            var bits = new List<bool>(codes.Count * 11 + 2);
            foreach (int code in codes)
            {
                string pattern = Code128Patterns[code];
                bool isBar = true;
                foreach (char widthChar in pattern)
                {
                    int w = widthChar - '0';
                    for (int k = 0; k < w; k++) bits.Add(isBar);
                    isBar = !isBar;
                }
            }
            return bits.ToArray();
        }

        private static byte[] RenderMatrixToPng(bool[,] matrix, int moduleWidth, int moduleHeight, int quietZone)
        {
            int rows = matrix.GetLength(0);
            int cols = matrix.GetLength(1);
            int width = (cols + (quietZone * 2)) * moduleWidth;
            int height = (rows + (quietZone * 2)) * moduleHeight;

            int stride = width + 1;
            var raw = new byte[stride * height];
            for (int py = 0; py < height; py++)
            {
                int rowOffset = py * stride;
                raw[rowOffset] = 0; // PNG filter: None
                int mr = (py / moduleHeight) - quietZone;
                for (int px = 0; px < width; px++)
                {
                    int mc = (px / moduleWidth) - quietZone;
                    bool black = mr >= 0 && mr < rows && mc >= 0 && mc < cols && matrix[mr, mc];
                    raw[rowOffset + 1 + px] = black ? (byte)0x00 : (byte)0xFF;
                }
            }

            byte[] zlibData = WrapUncompressedZlib(raw);
            using var ms = new MemoryStream();
            ms.Write(new byte[] { 0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A }, 0, 8);

            var ihdr = new byte[13];
            WriteBigEndianUInt32(ihdr, 0, (uint)width);
            WriteBigEndianUInt32(ihdr, 4, (uint)height);
            ihdr[8] = 8; // 8-bit grayscale
            ihdr[9] = 0;
            WritePngChunk(ms, "IHDR", ihdr);
            WritePngChunk(ms, "IDAT", zlibData);
            WritePngChunk(ms, "IEND", Array.Empty<byte>());
            return ms.ToArray();
        }

        // Standard ISO/IEC 15417 Code 128 patterns (values 0..106)
        private static readonly string[] Code128Patterns =
        {
            "212222","222122","222221","121223","121322","131222","122213","122312","132212","221213",
            "221312","231212","112232","122132","122231","113222","123122","123221","223211","221132",
            "221231","213212","223112","312131","311222","321122","321221","312212","322112","322211",
            "212123","212321","232121","111323","131123","131321","112313","132113","132311","211313",
            "231113","231311","112133","112331","132131","113123","113321","133121","313121","211331",
            "231131","213113","213311","213131","311123","311321","331121","312113","312311","332111",
            "314111","221411","431111","111224","111422","121124","121421","141122","141221","112214",
            "112412","122114","122411","142112","142211","241211","221114","413111","241112","134111",
            "111242","121142","121241","114212","124112","124211","411212","421112","421211","212141",
            "214121","412121","111143","111341","131141","114113","114311","411113","411311","113141",
            "114131","311141","411131","211412","211214","211232","2331112"
        };

        private static bool[] EncodeCode128B(string text)
        {
            const int startCodeB = 104;
            const int stopCode = 106;

            var codes = new List<int>(text.Length + 3) { startCodeB };
            int checksum = startCodeB;

            for (int i = 0; i < text.Length; i++)
            {
                char ch = text[i];
                if (ch < 32 || ch > 126)
                {
                    throw new JxlsException($"Code128B only supports printable ASCII (32..126). Invalid char '{ch}' at index {i}.");
                }
                int code = ch - 32;
                codes.Add(code);
                checksum += code * (i + 1);
            }

            codes.Add(checksum % 103);
            codes.Add(stopCode);

            var bits = new List<bool>();
            foreach (int code in codes)
            {
                string pattern = Code128Patterns[code];
                bool isBar = true;
                foreach (char digit in pattern)
                {
                    int width = digit - '0';
                    for (int w = 0; w < width; w++)
                    {
                        bits.Add(isBar);
                    }
                    isBar = !isBar;
                }
            }
            return bits.ToArray();
        }

        private static readonly Dictionary<char, string> Code39Patterns = new()
        {
            ['0'] = "nnnwwnwnn", ['1'] = "wnnwnnnnw", ['2'] = "nnwwnnnnw", ['3'] = "wnwwnnnnn",
            ['4'] = "nnnwwnnnw", ['5'] = "wnnwwnnnn", ['6'] = "nnwwwnnnn", ['7'] = "nnnwnnwnw",
            ['8'] = "wnnwnnwnn", ['9'] = "nnwwnnwnn", ['A'] = "wnnnnwnnw", ['B'] = "nnwnnwnnw",
            ['C'] = "wnwnnwnnn", ['D'] = "nnnnwwnnw", ['E'] = "wnnnwwnnn", ['F'] = "nnwnwwnnn",
            ['G'] = "nnnnnwwnw", ['H'] = "wnnnnwwnn", ['I'] = "nnwnnwwnn", ['J'] = "nnnnwwwnn",
            ['K'] = "wnnnnnnww", ['L'] = "nnwnnnnww", ['M'] = "wnwnnnnwn", ['N'] = "nnnnwnnww",
            ['O'] = "wnnnwnnwn", ['P'] = "nnwnwnnwn", ['Q'] = "nnnnnnwww", ['R'] = "wnnnnnwwn",
            ['S'] = "nnwnnnwwn", ['T'] = "nnnnwnwwn", ['U'] = "wwnnnnnnw", ['V'] = "nwwnnnnnw",
            ['W'] = "wwwnnnnnn", ['X'] = "nwnnwnnnw", ['Y'] = "wwnnwnnnn", ['Z'] = "nwwnwnnnn",
            ['-'] = "nwnnnnwnw", ['.'] = "wwnnnnwnn", [' '] = "nwwnnnwnn", ['$'] = "nwnwnwnnn",
            ['/'] = "nwnwnnnwn", ['+'] = "nwnnnwnwn", ['%'] = "nnnwnwnwn", ['*'] = "nwnnwnwnn"
        };

        private static bool[] EncodeCode39(string text)
        {
            string upper = text.ToUpperInvariant();
            var wrapped = $"*{upper}*";
            var bits = new List<bool>();

            for (int i = 0; i < wrapped.Length; i++)
            {
                char ch = wrapped[i];
                if (!Code39Patterns.TryGetValue(ch, out string? pattern))
                {
                    throw new JxlsException($"Code39 does not support character '{ch}'.");
                }

                for (int p = 0; p < pattern.Length; p++)
                {
                    bool isBar = (p % 2) == 0;
                    int width = pattern[p] == 'w' ? 2 : 1;
                    for (int w = 0; w < width; w++)
                    {
                        bits.Add(isBar);
                    }
                }

                if (i < wrapped.Length - 1)
                {
                    bits.Add(false); // Inter-character narrow space
                }
            }

            return bits.ToArray();
        }

        private static byte[] RenderModulesToPng(bool[] modules, int height, int moduleWidth, int quietZone)
        {
            int width = (modules.Length + quietZone * 2) * moduleWidth;
            int stride = 1 + width; // 1 filter byte + grayscale 8-bit pixels

            // Build one scanline and repeat it for every row
            byte[] row = new byte[stride];
            row[0] = 0; // Filter type 0 (None)
            for (int x = 1; x < stride; x++)
            {
                row[x] = 255; // White background
            }
            for (int m = 0; m < modules.Length; m++)
            {
                if (!modules[m]) continue;
                int pxStart = 1 + (quietZone + m) * moduleWidth;
                for (int w = 0; w < moduleWidth; w++)
                {
                    row[pxStart + w] = 0; // Black bar
                }
            }

            byte[] raw = new byte[stride * height];
            for (int y = 0; y < height; y++)
            {
                Buffer.BlockCopy(row, 0, raw, y * stride, stride);
            }

            byte[] zlibData = WrapUncompressedZlib(raw);

            using var ms = new MemoryStream();
            // PNG signature
            ms.Write(new byte[] { 0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A }, 0, 8);

            // IHDR: width, height, bitDepth=8, colorType=0 (grayscale), compression=0, filter=0, interlace=0
            var ihdr = new byte[13];
            WriteBigEndianUInt32(ihdr, 0, (uint)width);
            WriteBigEndianUInt32(ihdr, 4, (uint)height);
            ihdr[8] = 8;
            ihdr[9] = 0;
            WritePngChunk(ms, "IHDR", ihdr);
            WritePngChunk(ms, "IDAT", zlibData);
            WritePngChunk(ms, "IEND", Array.Empty<byte>());

            return ms.ToArray();
        }

        private static byte[] WrapUncompressedZlib(byte[] data)
        {
            const int maxBlockSize = 65535;
            using var ms = new MemoryStream(data.Length + 64);
            // Zlib header: CMF=0x78 (deflate, 32K window), FLG=0x01 (no dict, fastest, check bits ok)
            ms.WriteByte(0x78);
            ms.WriteByte(0x01);

            int offset = 0;
            while (offset < data.Length || data.Length == 0)
            {
                int remaining = data.Length - offset;
                int blockLen = Math.Min(remaining, maxBlockSize);
                bool isFinal = (offset + blockLen) >= data.Length;

                ms.WriteByte((byte)(isFinal ? 0x01 : 0x00));
                ms.WriteByte((byte)(blockLen & 0xFF));
                ms.WriteByte((byte)((blockLen >> 8) & 0xFF));
                int nlen = (~blockLen) & 0xFFFF;
                ms.WriteByte((byte)(nlen & 0xFF));
                ms.WriteByte((byte)((nlen >> 8) & 0xFF));

                if (blockLen > 0)
                {
                    ms.Write(data, offset, blockLen);
                    offset += blockLen;
                }
                if (data.Length == 0) break;
            }

            uint adler = ComputeAdler32(data);
            var adlerBytes = new byte[4];
            WriteBigEndianUInt32(adlerBytes, 0, adler);
            ms.Write(adlerBytes, 0, 4);
            return ms.ToArray();
        }

        private static uint ComputeAdler32(byte[] data)
        {
            const uint mod = 65521;
            uint a = 1, b = 0;
            for (int i = 0; i < data.Length; i++)
            {
                a = (a + data[i]) % mod;
                b = (b + a) % mod;
            }
            return (b << 16) | a;
        }

        private static void WritePngChunk(Stream stream, string type, byte[] data)
        {
            var lenBytes = new byte[4];
            WriteBigEndianUInt32(lenBytes, 0, (uint)data.Length);
            stream.Write(lenBytes, 0, 4);

            var typeBytes = new byte[] { (byte)type[0], (byte)type[1], (byte)type[2], (byte)type[3] };
            stream.Write(typeBytes, 0, 4);
            if (data.Length > 0)
            {
                stream.Write(data, 0, data.Length);
            }

            uint crc = ComputeCrc32(typeBytes, data);
            var crcBytes = new byte[4];
            WriteBigEndianUInt32(crcBytes, 0, crc);
            stream.Write(crcBytes, 0, 4);
        }

        private static uint ComputeCrc32(byte[] typeBytes, byte[] data)
        {
            uint crc = 0xFFFFFFFF;
            foreach (byte b in typeBytes) crc = UpdateCrc(crc, b);
            foreach (byte b in data) crc = UpdateCrc(crc, b);
            return crc ^ 0xFFFFFFFF;
        }

        private static uint UpdateCrc(uint crc, byte b)
        {
            crc ^= b;
            for (int k = 0; k < 8; k++)
            {
                crc = (crc & 1) != 0 ? (crc >> 1) ^ 0xEDB88320u : (crc >> 1);
            }
            return crc;
        }

        private static void WriteBigEndianUInt32(byte[] buffer, int offset, uint value)
        {
            buffer[offset] = (byte)((value >> 24) & 0xFF);
            buffer[offset + 1] = (byte)((value >> 16) & 0xFF);
            buffer[offset + 2] = (byte)((value >> 8) & 0xFF);
            buffer[offset + 3] = (byte)(value & 0xFF);
        }

        private static void EmbedPng(IWorkbook workbook, AreaRef areaRef, byte[] pngBytes, double? scaleX, double? scaleY)
        {
            int pictureIdx = workbook.AddPicture(pngBytes, PictureType.PNG);
            bool resize = scaleX.HasValue && scaleY.HasValue;
            ICreationHelper helper = workbook.GetCreationHelper();
            string sheetName = areaRef.SheetName!;
            ISheet sheet = workbook.GetSheet(sheetName) ?? workbook.CreateSheet(sheetName);
            IDrawing<IShape> drawing = sheet.CreateDrawingPatriarch();
            IClientAnchor anchor = helper.CreateClientAnchor();
            anchor.Col1 = areaRef.FirstCellRef.Col;
            anchor.Row1 = areaRef.FirstCellRef.Row;
            if (resize)
            {
                anchor.AnchorType = AnchorType.MoveDontResize;
                anchor.Col2 = -1;
                anchor.Row2 = -1;
            }
            else
            {
                anchor.Col2 = areaRef.LastCellRef.Col;
                anchor.Row2 = areaRef.LastCellRef.Row;
            }
            IPicture picture = drawing.CreatePicture(anchor, pictureIdx);
            if (resize)
            {
                picture.Resize(scaleX!.Value, scaleY!.Value);
            }
        }
    }
}
