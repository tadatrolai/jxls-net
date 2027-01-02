using System;
using System.IO;
using System.IO.Compression;

namespace Jxls.Npoi.Pdf.Internal
{
    /// <summary>
    /// Decoded PDF image payload ready to be written as a PDF XObject (<c>/Subtype /Image</c>).
    /// </summary>
    internal sealed class PdfImageData
    {
        public int Width { get; }
        public int Height { get; }
        public string ColorSpace { get; }
        public string Filter { get; }
        public byte[] StreamBytes { get; }
        public byte[]? AlphaMaskCompressedBytes { get; }

        public PdfImageData(
            int width,
            int height,
            string colorSpace,
            string filter,
            byte[] streamBytes,
            byte[]? alphaMaskCompressedBytes = null)
        {
            Width = width;
            Height = height;
            ColorSpace = colorSpace;
            Filter = filter;
            StreamBytes = streamBytes;
            AlphaMaskCompressedBytes = alphaMaskCompressedBytes;
        }
    }

    /// <summary>
    /// Pure-managed JPEG (<c>/DCTDecode</c>) and PNG (<c>/FlateDecode</c> + optional <c>/SMask</c>)
    /// decoder for embedding Excel pictures, QR codes, and barcodes into PDF without native dependencies.
    /// </summary>
    internal static class PdfImageEncoder
    {
        private const long MaxPixelCount = 16_000_000; // 16 MP guard against decompression bombs

        public static PdfImageData? TryEncode(byte[]? imageBytes)
        {
            if (imageBytes == null || imageBytes.Length < 10)
            {
                return null;
            }

            // JPEG magic: FF D8
            if (imageBytes[0] == 0xFF && imageBytes[1] == 0xD8)
            {
                return TryEncodeJpeg(imageBytes);
            }

            // PNG magic: 89 50 4E 47 0D 0A 1A 0A
            if (imageBytes.Length > 24 &&
                imageBytes[0] == 0x89 && imageBytes[1] == 0x50 && imageBytes[2] == 0x4E && imageBytes[3] == 0x47 &&
                imageBytes[4] == 0x0D && imageBytes[5] == 0x0A && imageBytes[6] == 0x1A && imageBytes[7] == 0x0A)
            {
                return TryEncodePng(imageBytes);
            }

            return null;
        }

        private static PdfImageData? TryEncodeJpeg(byte[] data)
        {
            try
            {
                int pos = 2;
                while (pos + 4 < data.Length)
                {
                    if (data[pos] != 0xFF)
                    {
                        pos++;
                        continue;
                    }

                    while (pos < data.Length && data[pos] == 0xFF)
                    {
                        pos++;
                    }
                    if (pos >= data.Length) break;

                    byte marker = data[pos++];
                    if (marker == 0xD9 || marker == 0xDA) break; // EOI or SOS

                    if (pos + 2 > data.Length) break;
                    int segLen = (data[pos] << 8) | data[pos + 1];
                    if (segLen < 2 || pos + segLen > data.Length) break;

                    // SOF0 (0xC0), SOF1 (0xC1), SOF2 (0xC2)
                    if (marker == 0xC0 || marker == 0xC1 || marker == 0xC2)
                    {
                        if (segLen < 9) return null;
                        int height = (data[pos + 3] << 8) | data[pos + 4];
                        int width = (data[pos + 5] << 8) | data[pos + 6];
                        int components = data[pos + 7];
                        if (width <= 0 || height <= 0 || (long)width * height > MaxPixelCount)
                        {
                            return null;
                        }

                        string cs = components switch
                        {
                            1 => "/DeviceGray",
                            4 => "/DeviceCMYK",
                            _ => "/DeviceRGB"
                        };

                        return new PdfImageData(width, height, cs, "/DCTDecode", data);
                    }

                    pos += segLen;
                }
            }
            catch
            {
                // Malformed JPEG
            }
            return null;
        }

        private static PdfImageData? TryEncodePng(byte[] data)
        {
            try
            {
                int pos = 8;
                int width = 0, height = 0;
                byte bitDepth = 0, colorType = 0, interlace = 0;
                byte[]? palette = null;
                byte[]? trns = null;
                using var idatStream = new MemoryStream();

                while (pos + 12 <= data.Length)
                {
                    int chunkLen = (int)ReadUInt32BE(data, pos);
                    if (chunkLen < 0 || pos + 12 + chunkLen > data.Length) break;

                    uint chunkType = ReadUInt32BE(data, pos + 4);
                    int dataPos = pos + 8;

                    if (chunkType == 0x49484452 && chunkLen >= 13) // IHDR
                    {
                        width = (int)ReadUInt32BE(data, dataPos);
                        height = (int)ReadUInt32BE(data, dataPos + 4);
                        bitDepth = data[dataPos + 8];
                        colorType = data[dataPos + 9];
                        interlace = data[dataPos + 12];
                    }
                    else if (chunkType == 0x504C5445) // PLTE
                    {
                        palette = new byte[chunkLen];
                        Buffer.BlockCopy(data, dataPos, palette, 0, chunkLen);
                    }
                    else if (chunkType == 0x74524E53) // tRNS
                    {
                        trns = new byte[chunkLen];
                        Buffer.BlockCopy(data, dataPos, trns, 0, chunkLen);
                    }
                    else if (chunkType == 0x49444154) // IDAT
                    {
                        idatStream.Write(data, dataPos, chunkLen);
                    }
                    else if (chunkType == 0x49454E44) // IEND
                    {
                        break;
                    }

                    pos += 12 + chunkLen;
                }

                if (width <= 0 || height <= 0 || (long)width * height > MaxPixelCount || interlace != 0)
                {
                    return null;
                }

                // Support 8-bit (and 1/2/4-bit palette/gray) non-interlaced PNGs
                if (bitDepth != 8 && !(bitDepth is 1 or 2 or 4 && (colorType == 0 || colorType == 3)))
                {
                    return null;
                }

                byte[] compressedIdat = idatStream.ToArray();
                if (compressedIdat.Length < 6) return null;

                // Decompress zlib (skip 2-byte zlib header)
                byte[] rawScanlines;
                using (var compMs = new MemoryStream(compressedIdat, 2, compressedIdat.Length - 2))
                using (var deflate = new DeflateStream(compMs, CompressionMode.Decompress))
                using (var outMs = new MemoryStream())
                {
                    deflate.CopyTo(outMs);
                    rawScanlines = outMs.ToArray();
                }

                int channels = colorType switch
                {
                    0 => 1, // Grayscale
                    2 => 3, // RGB
                    3 => 1, // Indexed
                    4 => 2, // Grayscale + Alpha
                    6 => 4, // RGBA
                    _ => 0
                };
                if (channels == 0) return null;

                int bitsPerPixel = channels * bitDepth;
                int bytesPerPixel = Math.Max(1, (bitsPerPixel + 7) / 8);
                int stride = ((width * bitsPerPixel) + 7) / 8;
                if (rawScanlines.Length < height * (stride + 1)) return null;

                byte[] unfiltered = new byte[height * stride];
                for (int y = 0; y < height; y++)
                {
                    int srcRow = y * (stride + 1);
                    int dstRow = y * stride;
                    byte filter = rawScanlines[srcRow];

                    for (int x = 0; x < stride; x++)
                    {
                        byte rawByte = rawScanlines[srcRow + 1 + x];
                        byte a = x >= bytesPerPixel ? unfiltered[dstRow + x - bytesPerPixel] : (byte)0;
                        byte b = y > 0 ? unfiltered[dstRow - stride + x] : (byte)0;
                        byte c = (x >= bytesPerPixel && y > 0) ? unfiltered[dstRow - stride + x - bytesPerPixel] : (byte)0;

                        byte val = filter switch
                        {
                            0 => rawByte,
                            1 => (byte)(rawByte + a),
                            2 => (byte)(rawByte + b),
                            3 => (byte)(rawByte + ((a + b) >> 1)),
                            4 => (byte)(rawByte + Paeth(a, b, c)),
                            _ => rawByte
                        };
                        unfiltered[dstRow + x] = val;
                    }
                }

                // Convert to 8-bit RGB + optional 8-bit Alpha mask
                byte[] rgb = new byte[width * height * 3];
                bool hasAlpha = colorType == 4 || colorType == 6 || (colorType == 3 && trns != null);
                byte[]? alpha = hasAlpha ? new byte[width * height] : null;
                bool anyNonOpaque = false;

                for (int y = 0; y < height; y++)
                {
                    int rowOff = y * stride;
                    for (int x = 0; x < width; x++)
                    {
                        int pxIdx = (y * width) + x;
                        int rgbOff = pxIdx * 3;
                        byte r = 0, g = 0, b = 0, a = 255;

                        if (colorType == 2) // RGB 8-bit
                        {
                            int s = rowOff + (x * 3);
                            r = unfiltered[s]; g = unfiltered[s + 1]; b = unfiltered[s + 2];
                        }
                        else if (colorType == 6) // RGBA 8-bit
                        {
                            int s = rowOff + (x * 4);
                            r = unfiltered[s]; g = unfiltered[s + 1]; b = unfiltered[s + 2]; a = unfiltered[s + 3];
                        }
                        else if (colorType == 0) // Grayscale 1/2/4/8-bit
                        {
                            int v = ReadSample(unfiltered, rowOff, x, bitDepth);
                            byte gray = bitDepth == 8 ? (byte)v : (byte)(v * (255 / ((1 << bitDepth) - 1)));
                            r = g = b = gray;
                        }
                        else if (colorType == 4) // Grayscale + Alpha 8-bit
                        {
                            int s = rowOff + (x * 2);
                            r = g = b = unfiltered[s];
                            a = unfiltered[s + 1];
                        }
                        else if (colorType == 3 && palette != null) // Indexed
                        {
                            int idx = ReadSample(unfiltered, rowOff, x, bitDepth);
                            if ((idx * 3) + 2 < palette.Length)
                            {
                                r = palette[idx * 3];
                                g = palette[(idx * 3) + 1];
                                b = palette[(idx * 3) + 2];
                            }
                            if (trns != null && idx < trns.Length)
                            {
                                a = trns[idx];
                            }
                        }

                        rgb[rgbOff] = r;
                        rgb[rgbOff + 1] = g;
                        rgb[rgbOff + 2] = b;
                        if (alpha != null)
                        {
                            alpha[pxIdx] = a;
                            if (a != 255) anyNonOpaque = true;
                        }
                    }
                }

                byte[] compressedRgb = PdfDocumentWriter.ZlibCompress(rgb);
                byte[]? compressedAlpha = (alpha != null && anyNonOpaque) ? PdfDocumentWriter.ZlibCompress(alpha) : null;

                return new PdfImageData(width, height, "/DeviceRGB", "/FlateDecode", compressedRgb, compressedAlpha);
            }
            catch
            {
                return null;
            }
        }

        private static int ReadSample(byte[] buf, int rowOffset, int x, byte bitDepth)
        {
            if (bitDepth == 8) return buf[rowOffset + x];
            int pixelsPerByte = 8 / bitDepth;
            int byteIdx = rowOffset + (x / pixelsPerByte);
            int shift = 8 - bitDepth - ((x % pixelsPerByte) * bitDepth);
            int mask = (1 << bitDepth) - 1;
            return (buf[byteIdx] >> shift) & mask;
        }

        private static byte Paeth(byte a, byte b, byte c)
        {
            int p = a + b - c;
            int pa = Math.Abs(p - a);
            int pb = Math.Abs(p - b);
            int pc = Math.Abs(p - c);
            if (pa <= pb && pa <= pc) return a;
            return pb <= pc ? b : c;
        }

        private static uint ReadUInt32BE(byte[] b, int o)
            => ((uint)b[o] << 24) | ((uint)b[o + 1] << 16) | ((uint)b[o + 2] << 8) | b[o + 3];
    }
}
