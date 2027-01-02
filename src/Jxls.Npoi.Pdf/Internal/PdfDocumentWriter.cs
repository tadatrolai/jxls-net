using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Text;

namespace Jxls.Npoi.Pdf.Internal
{
    /// <summary>
    /// Pure-managed, zero-dependency PDF 1.4 writer supporting Type1 Helvetica font family,
    /// rectangles, borders, clipped text, multi-page layouts, and optional zlib FlateDecode streams.
    /// </summary>
    internal sealed class PdfDocumentWriter
    {
        private readonly List<PdfPage> _pages = new();
        private readonly bool _compressStreams;

        public PdfDocumentWriter(bool compressStreams)
        {
            _compressStreams = compressStreams;
        }

        public int PageCount => _pages.Count;

        public PdfPage AddPage(float widthPt, float heightPt)
        {
            var page = new PdfPage(widthPt, heightPt);
            _pages.Add(page);
            return page;
        }

        public PdfPage GetPage(int index) => _pages[index];

        public void WriteTo(Stream output)
        {
            if (output == null) throw new ArgumentNullException(nameof(output));

            // Ensure at least one blank page so the PDF is always structurally valid
            if (_pages.Count == 0)
            {
                AddPage(595.28f, 841.89f);
            }

            // Object numbering:
            // 1 = Catalog
            // 2 = Pages
            // 3 = Helvetica (/F1)
            // 4 = Helvetica-Bold (/F2)
            // 5 = Helvetica-Oblique (/F3)
            // 6 = Helvetica-BoldOblique (/F4)
            // For each page i (0..N-1):
            //   pageObjId    = 7 + i * 2
            //   contentObjId = 8 + i * 2
            int totalObjects = 6 + (_pages.Count * 2);
            var offsets = new long[totalObjects + 1];

            using var buffer = new MemoryStream();

            void WriteAscii(string s)
            {
                var bytes = Encoding.ASCII.GetBytes(s);
                buffer.Write(bytes, 0, bytes.Length);
            }

            void WriteBytes(byte[] data)
            {
                buffer.Write(data, 0, data.Length);
            }

            // Header + binary marker
            WriteAscii("%PDF-1.4\n");
            WriteBytes(new byte[] { (byte)'%', 0xE2, 0xE3, 0xCF, 0xD3, (byte)'\n' });

            // 1: Catalog
            offsets[1] = buffer.Position;
            WriteAscii("1 0 obj\n<< /Type /Catalog /Pages 2 0 R >>\nendobj\n");

            // 2: Pages
            offsets[2] = buffer.Position;
            var kids = new StringBuilder();
            for (int i = 0; i < _pages.Count; i++)
            {
                if (i > 0) kids.Append(' ');
                kids.Append(7 + (i * 2)).Append(" 0 R");
            }
            WriteAscii($"2 0 obj\n<< /Type /Pages /Kids [ {kids} ] /Count {_pages.Count} >>\nendobj\n");

            // 3..6: Standard Type1 Fonts
            WriteFontObj(3, "Helvetica");
            WriteFontObj(4, "Helvetica-Bold");
            WriteFontObj(5, "Helvetica-Oblique");
            WriteFontObj(6, "Helvetica-BoldOblique");

            void WriteFontObj(int objId, string baseFont)
            {
                offsets[objId] = buffer.Position;
                WriteAscii($"{objId} 0 obj\n<< /Type /Font /Subtype /Type1 /BaseFont /{baseFont} /Encoding /WinAnsiEncoding >>\nendobj\n");
            }

            // Pages & Content streams
            for (int i = 0; i < _pages.Count; i++)
            {
                var page = _pages[i];
                int pageObjId = 7 + (i * 2);
                int contentObjId = 8 + (i * 2);

                offsets[pageObjId] = buffer.Position;
                WriteAscii(
                    $"{pageObjId} 0 obj\n" +
                    $"<< /Type /Page /Parent 2 0 R " +
                    $"/MediaBox [ 0 0 {Fmt(page.WidthPt)} {Fmt(page.HeightPt)} ] " +
                    $"/Resources << /Font << /F1 3 0 R /F2 4 0 R /F3 5 0 R /F4 6 0 R >> >> " +
                    $"/Contents {contentObjId} 0 R >>\nendobj\n");

                byte[] rawContent = Encoding.ASCII.GetBytes(page.GetContentStream());
                byte[] streamBytes = _compressStreams ? ZlibCompress(rawContent) : rawContent;

                offsets[contentObjId] = buffer.Position;
                if (_compressStreams)
                {
                    WriteAscii($"{contentObjId} 0 obj\n<< /Length {streamBytes.Length} /Filter /FlateDecode >>\nstream\n");
                }
                else
                {
                    WriteAscii($"{contentObjId} 0 obj\n<< /Length {streamBytes.Length} >>\nstream\n");
                }
                WriteBytes(streamBytes);
                WriteAscii("\nendstream\nendobj\n");
            }

            // Cross-reference table
            long xrefPos = buffer.Position;
            WriteAscii($"xref\n0 {totalObjects + 1}\n");
            WriteAscii("0000000000 65535 f \n");
            for (int id = 1; id <= totalObjects; id++)
            {
                WriteAscii($"{offsets[id]:D10} 00000 n \n");
            }

            // Trailer
            WriteAscii(
                $"trailer\n<< /Size {totalObjects + 1} /Root 1 0 R >>\n" +
                $"startxref\n{xrefPos}\n%%EOF\n");

            buffer.Position = 0;
            buffer.CopyTo(output);
        }

        private static byte[] ZlibCompress(byte[] input)
        {
            using var ms = new MemoryStream();
            // RFC 1950 zlib header (CMF=0x78, FLG=0x9C)
            ms.WriteByte(0x78);
            ms.WriteByte(0x9C);

            using (var deflate = new DeflateStream(ms, CompressionLevel.Optimal, leaveOpen: true))
            {
                deflate.Write(input, 0, input.Length);
            }

            // Adler-32 checksum (big-endian)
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

        internal static string Fmt(float v) => v.ToString("0.##", CultureInfo.InvariantCulture);
    }

    internal sealed class PdfPage
    {
        private readonly StringBuilder _sb = new(4096);

        public float WidthPt { get; }
        public float HeightPt { get; }

        public PdfPage(float widthPt, float heightPt)
        {
            WidthPt = widthPt;
            HeightPt = heightPt;
        }

        public void FillRect(float x, float yTop, float w, float h, float r, float g, float b)
        {
            float yPdf = HeightPt - yTop - h;
            _sb.Append("q ")
               .Append(PdfDocumentWriter.Fmt(r)).Append(' ')
               .Append(PdfDocumentWriter.Fmt(g)).Append(' ')
               .Append(PdfDocumentWriter.Fmt(b)).Append(" rg ")
               .Append(PdfDocumentWriter.Fmt(x)).Append(' ')
               .Append(PdfDocumentWriter.Fmt(yPdf)).Append(' ')
               .Append(PdfDocumentWriter.Fmt(w)).Append(' ')
               .Append(PdfDocumentWriter.Fmt(h)).Append(" re f Q\n");
        }

        public void DrawLine(float x1, float yTop1, float x2, float yTop2, float lineWidth, float r, float g, float b)
        {
            float yPdf1 = HeightPt - yTop1;
            float yPdf2 = HeightPt - yTop2;
            _sb.Append("q ")
               .Append(PdfDocumentWriter.Fmt(lineWidth)).Append(" w ")
               .Append(PdfDocumentWriter.Fmt(r)).Append(' ')
               .Append(PdfDocumentWriter.Fmt(g)).Append(' ')
               .Append(PdfDocumentWriter.Fmt(b)).Append(" RG ")
               .Append(PdfDocumentWriter.Fmt(x1)).Append(' ')
               .Append(PdfDocumentWriter.Fmt(yPdf1)).Append(" m ")
               .Append(PdfDocumentWriter.Fmt(x2)).Append(' ')
               .Append(PdfDocumentWriter.Fmt(yPdf2)).Append(" l S Q\n");
        }

        public void DrawText(
            string text,
            float x,
            float yTopBaseline,
            string fontKey,
            float fontSize,
            float r,
            float g,
            float b,
            float clipX,
            float clipYTop,
            float clipW,
            float clipH)
        {
            if (string.IsNullOrEmpty(text))
            {
                return;
            }

            float clipYPdf = HeightPt - clipYTop - clipH;
            float yPdf = HeightPt - yTopBaseline;
            string encoded = EncodePdfString(text);

            _sb.Append("q ")
               .Append(PdfDocumentWriter.Fmt(clipX)).Append(' ')
               .Append(PdfDocumentWriter.Fmt(clipYPdf)).Append(' ')
               .Append(PdfDocumentWriter.Fmt(clipW)).Append(' ')
               .Append(PdfDocumentWriter.Fmt(clipH)).Append(" re W n ")
               .Append("BT /").Append(fontKey).Append(' ')
               .Append(PdfDocumentWriter.Fmt(fontSize)).Append(" Tf ")
               .Append(PdfDocumentWriter.Fmt(r)).Append(' ')
               .Append(PdfDocumentWriter.Fmt(g)).Append(' ')
               .Append(PdfDocumentWriter.Fmt(b)).Append(" rg ")
               .Append("1 0 0 1 ")
               .Append(PdfDocumentWriter.Fmt(x)).Append(' ')
               .Append(PdfDocumentWriter.Fmt(yPdf)).Append(" Tm (")
               .Append(encoded).Append(") Tj ET Q\n");
        }

        public void DrawUnclippedText(string text, float x, float yTopBaseline, string fontKey, float fontSize, float r, float g, float b)
        {
            if (string.IsNullOrEmpty(text))
            {
                return;
            }

            float yPdf = HeightPt - yTopBaseline;
            string encoded = EncodePdfString(text);

            _sb.Append("BT /").Append(fontKey).Append(' ')
               .Append(PdfDocumentWriter.Fmt(fontSize)).Append(" Tf ")
               .Append(PdfDocumentWriter.Fmt(r)).Append(' ')
               .Append(PdfDocumentWriter.Fmt(g)).Append(' ')
               .Append(PdfDocumentWriter.Fmt(b)).Append(" rg ")
               .Append("1 0 0 1 ")
               .Append(PdfDocumentWriter.Fmt(x)).Append(' ')
               .Append(PdfDocumentWriter.Fmt(yPdf)).Append(" Tm (")
               .Append(encoded).Append(") Tj ET\n");
        }

        internal static float EstimateTextWidth(string text, float fontSize, bool bold)
        {
            if (string.IsNullOrEmpty(text)) return 0f;
            float avgFactor = bold ? 0.56f : 0.52f;
            return text.Length * fontSize * avgFactor;
        }

        internal string GetContentStream() => _sb.ToString();

        private static string EncodePdfString(string input)
        {
            // Normalize Unicode characters outside WinAnsi Latin-1 to clean ASCII equivalents
            // so standard Type1 Helvetica always renders legible text without corrupt PDF bytes.
            string normalized = input.Normalize(NormalizationForm.FormD);
            var sb = new StringBuilder(input.Length + 8);
            for (int i = 0; i < normalized.Length; i++)
            {
                char ch = normalized[i];
                if (CharUnicodeInfo.GetUnicodeCategory(ch) == UnicodeCategory.NonSpacingMark)
                {
                    continue;
                }

                if (ch == 'đ') ch = 'd';
                else if (ch == 'Đ') ch = 'D';
                else if (ch == '\r' || ch == '\n' || ch == '\t') ch = ' ';

                if (ch == '(' || ch == ')' || ch == '\\')
                {
                    sb.Append('\\').Append(ch);
                }
                else if (ch >= 32 && ch <= 126)
                {
                    sb.Append(ch);
                }
                else if (ch <= 255)
                {
                    sb.Append('\\').Append(Convert.ToString((int)ch, 8).PadLeft(3, '0'));
                }
                else
                {
                    sb.Append('?');
                }
            }
            return sb.ToString();
        }
    }
}
