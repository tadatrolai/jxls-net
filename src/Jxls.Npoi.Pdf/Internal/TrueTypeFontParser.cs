using System;
using System.Collections.Generic;
using System.IO;
using System.Text;

namespace Jxls.Npoi.Pdf.Internal
{
    /// <summary>
    /// Pure-managed TrueType (<c>.ttf</c>) font parser for PDF Type0 CIDFontType2 embedding.
    /// Extracts Unicode cmap (format 4 &amp; format 12), glyph advance widths (<c>hmtx</c>), and font metrics
    /// with zero native or <c>System.Drawing</c> dependencies.
    /// </summary>
    internal sealed class TrueTypeFontData
    {
        public byte[] RawBytes { get; }
        public string PostScriptName { get; }
        public int UnitsPerEm { get; }
        public int Ascent { get; }
        public int Descent { get; }
        public int CapHeight { get; }
        public int XMin { get; }
        public int YMin { get; }
        public int XMax { get; }
        public int YMax { get; }
        public int DefaultWidth1000 { get; }

        private readonly Dictionary<int, ushort> _cmap;
        private readonly ushort[] _advanceWidths;

        private TrueTypeFontData(
            byte[] rawBytes,
            string postScriptName,
            int unitsPerEm,
            int ascent,
            int descent,
            int capHeight,
            int xMin,
            int yMin,
            int xMax,
            int yMax,
            Dictionary<int, ushort> cmap,
            ushort[] advanceWidths)
        {
            RawBytes = rawBytes;
            PostScriptName = postScriptName;
            UnitsPerEm = unitsPerEm > 0 ? unitsPerEm : 1000;
            Ascent = ScaleTo1000(ascent, UnitsPerEm);
            Descent = ScaleTo1000(descent, UnitsPerEm);
            CapHeight = capHeight > 0 ? ScaleTo1000(capHeight, UnitsPerEm) : Math.Max(500, (int)(Ascent * 0.72));
            XMin = ScaleTo1000(xMin, UnitsPerEm);
            YMin = ScaleTo1000(yMin, UnitsPerEm);
            XMax = ScaleTo1000(xMax, UnitsPerEm);
            YMax = ScaleTo1000(yMax, UnitsPerEm);
            _cmap = cmap;
            _advanceWidths = advanceWidths;
            DefaultWidth1000 = advanceWidths.Length > 0 ? ScaleTo1000(advanceWidths[0], UnitsPerEm) : 600;
        }

        public ushort GetGlyphId(int codePoint)
        {
            return _cmap.TryGetValue(codePoint, out ushort gid) ? gid : (ushort)0;
        }

        public int GetGlyphWidth1000(ushort glyphId)
        {
            if (_advanceWidths.Length == 0)
            {
                return 600;
            }
            int idx = glyphId < _advanceWidths.Length ? glyphId : _advanceWidths.Length - 1;
            return ScaleTo1000(_advanceWidths[idx], UnitsPerEm);
        }

        public float MeasureTextWidth(string text, float fontSizePt, bool bold)
        {
            if (string.IsNullOrEmpty(text))
            {
                return 0f;
            }

            long totalUnits = 0;
            for (int i = 0; i < text.Length; i++)
            {
                int cp;
                if (char.IsHighSurrogate(text[i]) && i + 1 < text.Length && char.IsLowSurrogate(text[i + 1]))
                {
                    cp = char.ConvertToUtf32(text[i], text[i + 1]);
                    i++;
                }
                else
                {
                    cp = text[i];
                }

                ushort gid = GetGlyphId(cp);
                totalUnits += GetGlyphWidth1000(gid);
            }

            float width = (totalUnits / 1000f) * fontSizePt;
            return bold ? width * 1.04f : width;
        }

        public static TrueTypeFontData? TryParse(byte[]? data)
        {
            if (data == null || data.Length < 12)
            {
                return null;
            }

            try
            {
                // Verify sfnt version (0x00010000 for TrueType or 'true')
                uint sfntVersion = ReadUInt32BE(data, 0);
                if (sfntVersion != 0x00010000 && sfntVersion != 0x74727565)
                {
                    return null;
                }

                ushort numTables = ReadUInt16BE(data, 4);
                if (numTables == 0 || 12 + (numTables * 16) > data.Length)
                {
                    return null;
                }

                var tables = new Dictionary<string, (int Offset, int Length)>(StringComparer.Ordinal);
                for (int i = 0; i < numTables; i++)
                {
                    int entryOffset = 12 + (i * 16);
                    string tag = Encoding.ASCII.GetString(data, entryOffset, 4);
                    int offset = (int)ReadUInt32BE(data, entryOffset + 8);
                    int length = (int)ReadUInt32BE(data, entryOffset + 12);
                    if (offset >= 0 && length > 0 && offset + length <= data.Length)
                    {
                        tables[tag] = (offset, length);
                    }
                }

                if (!tables.TryGetValue("head", out var head) ||
                    !tables.TryGetValue("hhea", out var hhea) ||
                    !tables.TryGetValue("maxp", out var maxp) ||
                    !tables.TryGetValue("hmtx", out var hmtx) ||
                    !tables.TryGetValue("cmap", out var cmapTable))
                {
                    return null;
                }

                // head table
                if (head.Length < 54) return null;
                int unitsPerEm = ReadUInt16BE(data, head.Offset + 18);
                int xMin = ReadInt16BE(data, head.Offset + 36);
                int yMin = ReadInt16BE(data, head.Offset + 38);
                int xMax = ReadInt16BE(data, head.Offset + 40);
                int yMax = ReadInt16BE(data, head.Offset + 42);

                // hhea table
                if (hhea.Length < 36) return null;
                int ascent = ReadInt16BE(data, hhea.Offset + 4);
                int descent = ReadInt16BE(data, hhea.Offset + 6);
                int numHMetrics = ReadUInt16BE(data, hhea.Offset + 34);

                // maxp table
                if (maxp.Length < 6) return null;
                int numGlyphs = ReadUInt16BE(data, maxp.Offset + 4);
                if (numGlyphs <= 0 || numHMetrics <= 0) return null;

                // hmtx table
                int count = Math.Min(numHMetrics, hmtx.Length / 4);
                var advanceWidths = new ushort[Math.Max(count, 1)];
                for (int i = 0; i < count; i++)
                {
                    advanceWidths[i] = ReadUInt16BE(data, hmtx.Offset + (i * 4));
                }

                // OS/2 table (optional capHeight)
                int capHeight = 0;
                if (tables.TryGetValue("OS/2", out var os2) && os2.Length >= 90)
                {
                    ushort version = ReadUInt16BE(data, os2.Offset);
                    if (version >= 2)
                    {
                        capHeight = ReadInt16BE(data, os2.Offset + 88);
                    }
                }

                // name table (optional PostScript name)
                string psName = "JxlsUnicodeFont";
                if (tables.TryGetValue("name", out var nameTable))
                {
                    string? parsedName = TryReadPostScriptName(data, nameTable.Offset, nameTable.Length);
                    if (!string.IsNullOrWhiteSpace(parsedName))
                    {
                        psName = SanitizePdfName(parsedName!);
                    }
                }

                // cmap table
                var cmap = ParseCmap(data, cmapTable.Offset, cmapTable.Length);
                if (cmap.Count == 0)
                {
                    return null;
                }

                return new TrueTypeFontData(
                    data,
                    psName,
                    unitsPerEm,
                    ascent,
                    descent,
                    capHeight,
                    xMin,
                    yMin,
                    xMax,
                    yMax,
                    cmap,
                    advanceWidths);
            }
            catch
            {
                return null;
            }
        }

        public static TrueTypeFontData? TryLoadFromFile(string path)
        {
            if (string.IsNullOrWhiteSpace(path) || !File.Exists(path))
            {
                return null;
            }

            try
            {
                byte[] bytes = File.ReadAllBytes(path);
                return TryParse(bytes);
            }
            catch
            {
                return null;
            }
        }

        public static TrueTypeFontData? TryLoadFromStream(Stream stream)
        {
            if (stream == null)
            {
                return null;
            }

            try
            {
                using var ms = new MemoryStream();
                stream.CopyTo(ms);
                return TryParse(ms.ToArray());
            }
            catch
            {
                return null;
            }
        }

        public static TrueTypeFontData? TryDiscoverSystemUnicodeFont()
        {
            string[] candidates =
            {
                // Windows
                @"C:\Windows\Fonts\arial.ttf",
                @"C:\Windows\Fonts\segoeui.ttf",
                @"C:\Windows\Fonts\tahoma.ttf",
                @"C:\Windows\Fonts\calibri.ttf",
                // Linux
                "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
                "/usr/share/fonts/truetype/noto/NotoSans-Regular.ttf",
                "/usr/share/fonts/truetype/liberation/LiberationSans-Regular.ttf",
                "/usr/share/fonts/TTF/DejaVuSans.ttf",
                "/usr/share/fonts/dejavu/DejaVuSans.ttf",
                // macOS
                "/System/Library/Fonts/Supplemental/Arial.ttf",
                "/Library/Fonts/Arial.ttf",
                "/System/Library/Fonts/Supplemental/Arial Unicode.ttf"
            };

            foreach (string path in candidates)
            {
                if (File.Exists(path))
                {
                    var font = TryLoadFromFile(path);
                    if (font != null)
                    {
                        return font;
                    }
                }
            }

            return null;
        }

        private static Dictionary<int, ushort> ParseCmap(byte[] data, int tableOffset, int tableLength)
        {
            var result = new Dictionary<int, ushort>();
            if (tableLength < 4) return result;

            ushort numSubtables = ReadUInt16BE(data, tableOffset + 2);
            int bestFormat12Offset = -1;
            int bestFormat4Offset = -1;

            for (int i = 0; i < numSubtables; i++)
            {
                int recOffset = tableOffset + 4 + (i * 8);
                if (recOffset + 8 > tableOffset + tableLength) break;

                ushort platformId = ReadUInt16BE(data, recOffset);
                ushort encodingId = ReadUInt16BE(data, recOffset + 2);
                int subOffset = tableOffset + (int)ReadUInt32BE(data, recOffset + 4);
                if (subOffset < tableOffset || subOffset + 2 > tableOffset + tableLength) continue;

                ushort format = ReadUInt16BE(data, subOffset);
                bool isUnicodePlatform = (platformId == 3 && (encodingId == 10 || encodingId == 1)) ||
                                         (platformId == 0);
                if (!isUnicodePlatform) continue;

                if (format == 12 && bestFormat12Offset < 0)
                {
                    bestFormat12Offset = subOffset;
                }
                else if (format == 4 && bestFormat4Offset < 0)
                {
                    bestFormat4Offset = subOffset;
                }
            }

            if (bestFormat12Offset >= 0)
            {
                ParseCmapFormat12(data, bestFormat12Offset, result);
            }
            else if (bestFormat4Offset >= 0)
            {
                ParseCmapFormat4(data, bestFormat4Offset, result);
            }

            return result;
        }

        private static void ParseCmapFormat4(byte[] data, int offset, Dictionary<int, ushort> map)
        {
            if (offset + 14 > data.Length) return;
            int segCount = ReadUInt16BE(data, offset + 6) / 2;
            int endCodesOffset = offset + 14;
            int startCodesOffset = endCodesOffset + (segCount * 2) + 2;
            int idDeltaOffset = startCodesOffset + (segCount * 2);
            int idRangeOffsetStart = idDeltaOffset + (segCount * 2);

            if (idRangeOffsetStart + (segCount * 2) > data.Length) return;

            for (int i = 0; i < segCount; i++)
            {
                int endCode = ReadUInt16BE(data, endCodesOffset + (i * 2));
                int startCode = ReadUInt16BE(data, startCodesOffset + (i * 2));
                short idDelta = ReadInt16BE(data, idDeltaOffset + (i * 2));
                int idRangeOffsetPos = idRangeOffsetStart + (i * 2);
                int idRangeOffset = ReadUInt16BE(data, idRangeOffsetPos);

                if (startCode == 0xFFFF && endCode == 0xFFFF) break;

                for (int code = startCode; code <= endCode; code++)
                {
                    ushort glyphId;
                    if (idRangeOffset == 0)
                    {
                        glyphId = (ushort)((code + idDelta) & 0xFFFF);
                    }
                    else
                    {
                        int glyphIndexAddr = idRangeOffsetPos + idRangeOffset + ((code - startCode) * 2);
                        if (glyphIndexAddr + 2 > data.Length) continue;
                        ushort raw = ReadUInt16BE(data, glyphIndexAddr);
                        glyphId = raw == 0 ? (ushort)0 : (ushort)((raw + idDelta) & 0xFFFF);
                    }

                    if (glyphId != 0 && !map.ContainsKey(code))
                    {
                        map[code] = glyphId;
                    }
                }
            }
        }

        private static void ParseCmapFormat12(byte[] data, int offset, Dictionary<int, ushort> map)
        {
            if (offset + 16 > data.Length) return;
            uint numGroups = ReadUInt32BE(data, offset + 12);
            int groupOffset = offset + 16;

            for (uint i = 0; i < numGroups; i++)
            {
                int pos = groupOffset + (int)(i * 12);
                if (pos + 12 > data.Length) break;

                uint startChar = ReadUInt32BE(data, pos);
                uint endChar = ReadUInt32BE(data, pos + 4);
                uint startGlyph = ReadUInt32BE(data, pos + 8);

                // Cap absurd ranges for safety
                if (endChar < startChar || endChar - startChar > 0x20000) continue;

                for (uint c = startChar; c <= endChar; c++)
                {
                    uint gid = startGlyph + (c - startChar);
                    if (gid > 0 && gid <= ushort.MaxValue && c <= int.MaxValue)
                    {
                        map[(int)c] = (ushort)gid;
                    }
                }
            }
        }

        private static string? TryReadPostScriptName(byte[] data, int offset, int length)
        {
            if (length < 6) return null;
            ushort count = ReadUInt16BE(data, offset + 2);
            ushort stringOffset = ReadUInt16BE(data, offset + 4);
            int storageBase = offset + stringOffset;

            for (int i = 0; i < count; i++)
            {
                int recPos = offset + 6 + (i * 12);
                if (recPos + 12 > offset + length) break;

                ushort platformId = ReadUInt16BE(data, recPos);
                ushort nameId = ReadUInt16BE(data, recPos + 6);
                ushort strLen = ReadUInt16BE(data, recPos + 8);
                ushort strOff = ReadUInt16BE(data, recPos + 10);

                if (nameId != 6) continue; // 6 = PostScript name
                int pos = storageBase + strOff;
                if (pos < offset || pos + strLen > offset + length) continue;

                if (platformId == 3 || platformId == 0)
                {
                    return Encoding.BigEndianUnicode.GetString(data, pos, strLen);
                }
                if (platformId == 1)
                {
                    return Encoding.ASCII.GetString(data, pos, strLen);
                }
            }

            return null;
        }

        private static string SanitizePdfName(string name)
        {
            var sb = new StringBuilder(name.Length);
            foreach (char ch in name)
            {
                if ((ch >= 'A' && ch <= 'Z') || (ch >= 'a' && ch <= 'z') || (ch >= '0' && ch <= '9') || ch == '-' || ch == '_')
                {
                    sb.Append(ch);
                }
            }
            return sb.Length > 0 ? sb.ToString() : "JxlsUnicodeFont";
        }

        private static int ScaleTo1000(int value, int unitsPerEm)
            => (int)Math.Round(value * 1000.0 / unitsPerEm);

        private static ushort ReadUInt16BE(byte[] b, int o)
            => (ushort)((b[o] << 8) | b[o + 1]);

        private static short ReadInt16BE(byte[] b, int o)
            => (short)((b[o] << 8) | b[o + 1]);

        private static uint ReadUInt32BE(byte[] b, int o)
            => ((uint)b[o] << 24) | ((uint)b[o + 1] << 16) | ((uint)b[o + 2] << 8) | b[o + 3];
    }
}
