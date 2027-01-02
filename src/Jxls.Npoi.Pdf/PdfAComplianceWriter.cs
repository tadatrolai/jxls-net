using System;
using System.Globalization;
using System.IO;
using System.Security;
using System.Text;

namespace Jxls.Npoi.Pdf.Internal
{
    /// <summary>
    /// Generates ISO 19005-2 (PDF/A-2b) archival compliance artifacts:
    /// XMP Metadata packet (<c>pdfaid:part=2</c>, <c>pdfaid:conformance=B</c>) and
    /// a compact, valid sRGB IEC61966-2.1 ICC v2 OutputIntent profile.
    /// </summary>
    internal static class PdfAComplianceWriter
    {
        public static byte[] BuildXmpMetadata(
            string? title,
            string? author,
            string? subject,
            string? keywords,
            bool includePdfA = true,
            bool includePdfUa = false)
        {
            string isoNow = DateTime.UtcNow.ToString("yyyy-MM-ddTHH:mm:ssZ", CultureInfo.InvariantCulture);
            string escTitle = SecurityElement.Escape(string.IsNullOrWhiteSpace(title) ? "Excel Report" : title!) ?? "Excel Report";
            string escAuthor = SecurityElement.Escape(author ?? "Jxls.Net") ?? "Jxls.Net";
            string escSubject = SecurityElement.Escape(subject ?? string.Empty) ?? string.Empty;
            string escKeywords = SecurityElement.Escape(keywords ?? string.Empty) ?? string.Empty;

            var sb = new StringBuilder(2048);
            sb.Append("<?xpacket begin=\"\uFEFF\" id=\"W5M0MpCehiHzreSzNTczkc9d\"?>\n");
            sb.Append("<x:xmpmeta xmlns:x=\"adobe:ns:meta/\">\n");
            sb.Append("  <rdf:RDF xmlns:rdf=\"http://www.w3.org/1999/02/22-rdf-syntax-ns#\">\n");
            if (includePdfA)
            {
                sb.Append("    <rdf:Description rdf:about=\"\" xmlns:pdfaid=\"http://www.aiim.org/pdfa/ns/id/\">\n");
                sb.Append("      <pdfaid:part>2</pdfaid:part>\n");
                sb.Append("      <pdfaid:conformance>B</pdfaid:conformance>\n");
                sb.Append("    </rdf:Description>\n");
            }
            if (includePdfUa)
            {
                sb.Append("    <rdf:Description rdf:about=\"\" xmlns:pdfuaid=\"http://www.aiim.org/pdfua/ns/id/\">\n");
                sb.Append("      <pdfuaid:part>1</pdfuaid:part>\n");
                sb.Append("    </rdf:Description>\n");
            }
            sb.Append("    <rdf:Description rdf:about=\"\" xmlns:dc=\"http://purl.org/dc/elements/1.1/\">\n");
            sb.Append("      <dc:format>application/pdf</dc:format>\n");
            sb.Append("      <dc:title><rdf:Alt><rdf:li xml:lang=\"x-default\">").Append(escTitle).Append("</rdf:li></rdf:Alt></dc:title>\n");
            sb.Append("      <dc:creator><rdf:Seq><rdf:li>").Append(escAuthor).Append("</rdf:li></rdf:Seq></dc:creator>\n");
            if (!string.IsNullOrEmpty(escSubject))
            {
                sb.Append("      <dc:description><rdf:Alt><rdf:li xml:lang=\"x-default\">").Append(escSubject).Append("</rdf:li></rdf:Alt></dc:description>\n");
            }
            sb.Append("    </rdf:Description>\n");
            sb.Append("    <rdf:Description rdf:about=\"\" xmlns:xmp=\"http://ns.adobe.com/xap/1.0/\">\n");
            sb.Append("      <xmp:CreateDate>").Append(isoNow).Append("</xmp:CreateDate>\n");
            sb.Append("      <xmp:ModifyDate>").Append(isoNow).Append("</xmp:ModifyDate>\n");
            sb.Append("      <xmp:CreatorTool>Jxls.Npoi.Pdf</xmp:CreatorTool>\n");
            sb.Append("    </rdf:Description>\n");
            sb.Append("    <rdf:Description rdf:about=\"\" xmlns:pdf=\"http://ns.adobe.com/pdf/1.3/\">\n");
            sb.Append("      <pdf:Producer>Jxls.Npoi.Pdf</pdf:Producer>\n");
            if (!string.IsNullOrEmpty(escKeywords))
            {
                sb.Append("      <pdf:Keywords>").Append(escKeywords).Append("</pdf:Keywords>\n");
            }
            sb.Append("    </rdf:Description>\n");
            sb.Append("  </rdf:RDF>\n");
            sb.Append("</x:xmpmeta>\n");
            sb.Append("<?xpacket end=\"w\"?>\n");

            return new UTF8Encoding(encoderShouldEmitUTF8Identifier: false).GetBytes(sb.ToString());
        }

        /// <summary>
        /// Builds a compact, structurally valid ICC v2.1 sRGB profile (RGB / XYZ / D50 PCS)
        /// for PDF/A-2b <c>/OutputIntents</c> (<c>/N 3</c>).
        /// </summary>
        public static byte[] BuildMinimalSrgbIccProfile()
        {
            using var ms = new MemoryStream();
            // 128-byte ICC header (placeholder size at offset 0)
            byte[] header = new byte[128];
            WriteAscii(header, 4, "JXLS");             // CMM
            header[8] = 2; header[9] = 0x10;           // Version 2.1.0.0
            WriteAscii(header, 12, "mntr");            // Device class: monitor
            WriteAscii(header, 16, "RGB ");            // Data color space
            WriteAscii(header, 20, "XYZ ");            // PCS
            WriteBeU16(header, 24, 2026);              // Year
            WriteBeU16(header, 26, 1);                 // Month
            WriteBeU16(header, 28, 1);                 // Day
            WriteAscii(header, 36, "acsp");            // Profile file signature
            WriteAscii(header, 40, "MSFT");            // Primary platform
            // D50 illuminant (0.9642, 1.0000, 0.8249 in s15Fixed16Number)
            WriteBeU32(header, 68, 0x0000F6D6);
            WriteBeU32(header, 72, 0x00010000);
            WriteBeU32(header, 76, 0x0000D32D);
            WriteAscii(header, 80, "JXLS");            // Creator

            // Required sRGB tags (9 tags)
            byte[] descData = BuildTextDescTag("sRGB IEC61966-2.1");
            byte[] cprtData = BuildTextTag("Public Domain");
            byte[] wtptData = BuildXyzTag(0.95045, 1.00000, 1.08905);
            byte[] rXyzData = BuildXyzTag(0.43607, 0.22249, 0.01392);
            byte[] gXyzData = BuildXyzTag(0.38515, 0.71687, 0.09708);
            byte[] bXyzData = BuildXyzTag(0.14307, 0.06061, 0.71410);
            byte[] trcData = BuildGammaCurveTag(2.2);

            var tags = new (string Sig, byte[] Data)[]
            {
                ("desc", descData),
                ("cprt", cprtData),
                ("wtpt", wtptData),
                ("rXYZ", rXyzData),
                ("gXYZ", gXyzData),
                ("bXYZ", bXyzData),
                ("rTRC", trcData),
                ("gTRC", trcData),
                ("bTRC", trcData)
            };

            int tagTableSize = 4 + (tags.Length * 12);
            int dataOffset = 128 + tagTableSize;
            var offsets = new int[tags.Length];
            int cursor = dataOffset;
            for (int i = 0; i < tags.Length; i++)
            {
                offsets[i] = cursor;
                cursor += Pad4(tags[i].Data.Length);
            }

            WriteBeU32(header, 0, (uint)cursor);
            ms.Write(header, 0, header.Length);

            byte[] countBuf = new byte[4];
            WriteBeU32(countBuf, 0, (uint)tags.Length);
            ms.Write(countBuf, 0, 4);

            for (int i = 0; i < tags.Length; i++)
            {
                byte[] entry = new byte[12];
                WriteAscii(entry, 0, tags[i].Sig);
                WriteBeU32(entry, 4, (uint)offsets[i]);
                WriteBeU32(entry, 8, (uint)tags[i].Data.Length);
                ms.Write(entry, 0, 12);
            }

            for (int i = 0; i < tags.Length; i++)
            {
                ms.Write(tags[i].Data, 0, tags[i].Data.Length);
                int pad = Pad4(tags[i].Data.Length) - tags[i].Data.Length;
                for (int p = 0; p < pad; p++) ms.WriteByte(0);
            }

            return ms.ToArray();
        }

        private static byte[] BuildTextDescTag(string text)
        {
            byte[] ascii = Encoding.ASCII.GetBytes(text + "\0");
            // 'desc' (4) + reserved (4) + asciiLen (4) + ascii + unicode (8) + scriptcode (67)
            byte[] buf = new byte[12 + ascii.Length + 75];
            WriteAscii(buf, 0, "desc");
            WriteBeU32(buf, 8, (uint)ascii.Length);
            Buffer.BlockCopy(ascii, 0, buf, 12, ascii.Length);
            return buf;
        }

        private static byte[] BuildTextTag(string text)
        {
            byte[] ascii = Encoding.ASCII.GetBytes(text + "\0");
            byte[] buf = new byte[8 + ascii.Length];
            WriteAscii(buf, 0, "text");
            Buffer.BlockCopy(ascii, 0, buf, 8, ascii.Length);
            return buf;
        }

        private static byte[] BuildXyzTag(double x, double y, double z)
        {
            byte[] buf = new byte[20];
            WriteAscii(buf, 0, "XYZ ");
            WriteBeU32(buf, 8, (uint)(int)Math.Round(x * 65536.0));
            WriteBeU32(buf, 12, (uint)(int)Math.Round(y * 65536.0));
            WriteBeU32(buf, 16, (uint)(int)Math.Round(z * 65536.0));
            return buf;
        }

        private static byte[] BuildGammaCurveTag(double gamma)
        {
            byte[] buf = new byte[14];
            WriteAscii(buf, 0, "curv");
            WriteBeU32(buf, 8, 1); // count = 1 => u8Fixed8Number gamma
            WriteBeU16(buf, 12, (ushort)Math.Round(gamma * 256.0));
            return buf;
        }

        private static int Pad4(int len) => (len + 3) & ~3;

        private static void WriteAscii(byte[] buf, int offset, string s)
        {
            for (int i = 0; i < s.Length && offset + i < buf.Length; i++)
            {
                buf[offset + i] = (byte)s[i];
            }
        }

        private static void WriteBeU16(byte[] buf, int offset, ushort v)
        {
            buf[offset] = (byte)((v >> 8) & 0xFF);
            buf[offset + 1] = (byte)(v & 0xFF);
        }

        private static void WriteBeU32(byte[] buf, int offset, uint v)
        {
            buf[offset] = (byte)((v >> 24) & 0xFF);
            buf[offset + 1] = (byte)((v >> 16) & 0xFF);
            buf[offset + 2] = (byte)((v >> 8) & 0xFF);
            buf[offset + 3] = (byte)(v & 0xFF);
        }
    }
}
