using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Security.Cryptography.X509Certificates;
using System.Text;

namespace Jxls.Npoi.Pdf.Internal
{
    /// <summary>
    /// Pure-managed, zero-dependency PDF 1.4 writer supporting:
    /// <list type="bullet">
    ///   <item>Standard Type1 Helvetica font family (<c>/F1..F4</c>) as zero-config fallback.</item>
    ///   <item>Embedded Unicode TrueType font (<c>/F5</c>, Type0 CIDFontType2 + <c>/Identity-H</c> + <c>/ToUnicode</c> CMap) for Vietnamese, CJK, Cyrillic, and full Unicode text.</item>
    ///   <item>JPEG (<c>/DCTDecode</c>) and PNG (<c>/FlateDecode</c> + <c>/SMask</c>) image XObjects.</item>
    ///   <item>Rectangles, borders, clipped text, rotated watermarks, multi-page layouts, and RFC 1950 zlib FlateDecode streams.</item>
    /// </list>
    /// </summary>
    internal sealed class PdfDocumentWriter
    {
        private readonly List<PdfPage> _pages = new();
        private readonly List<(string Title, int PageIndex)> _bookmarks = new();
        private readonly Dictionary<string, int> _sheetStartPages = new(StringComparer.OrdinalIgnoreCase);
        private readonly bool _compressStreams;
        private readonly List<(string Key, PdfImageData Image)> _images = new();
        private readonly Dictionary<ushort, int> _usedUnicodeGlyphs = new();
        private readonly TrueTypeFontData? _unicodeFont;
        private readonly bool _forceUnicodeForAscii;

        public string? Title { get; set; }
        public string? Author { get; set; }
        public string? Subject { get; set; }
        public string? Keywords { get; set; }
        public PdfCompliance Compliance { get; set; } = PdfCompliance.Standard;
        public PdfEncryption? Encryption { get; set; }
        public bool EnablePdfUa { get; set; }
        public bool EnableFontSubsetting { get; set; } = true;
        public string DocumentLanguage { get; set; } = "en-US";
        public PdfUaStructureCollector UaStructure { get; } = new();
        public X509Certificate2? SigningCertificate { get; set; }
        public string? SignatureReason { get; set; }
        public string? SignatureLocation { get; set; }
        public string? SignatureContactInfo { get; set; }
        public string? SignatureSignerName { get; set; }

        public PdfDocumentWriter(bool compressStreams, TrueTypeFontData? unicodeFont = null, bool forceUnicodeForAscii = false)
        {
            _compressStreams = compressStreams;
            _unicodeFont = unicodeFont;
            _forceUnicodeForAscii = forceUnicodeForAscii;
        }

        public bool HasUnicodeFont => _unicodeFont != null;
        public TrueTypeFontData? UnicodeFont => _unicodeFont;
        public int PageCount => _pages.Count;

        public void AddBookmark(string title, int pageIndex)
        {
            if (string.IsNullOrWhiteSpace(title) || pageIndex < 0)
            {
                return;
            }
            _bookmarks.Add((title.Trim(), pageIndex));
        }

        public void RegisterSheetStartPage(string sheetName, int pageIndex)
        {
            if (!string.IsNullOrWhiteSpace(sheetName) && pageIndex >= 0 && !_sheetStartPages.ContainsKey(sheetName))
            {
                _sheetStartPages[sheetName] = pageIndex;
            }
        }

        public PdfPage AddPage(float widthPt, float heightPt)
        {
            var page = new PdfPage(widthPt, heightPt, _unicodeFont, RegisterGlyph, _forceUnicodeForAscii);
            _pages.Add(page);
            return page;
        }

        public PdfPage GetPage(int index) => _pages[index];

        public string RegisterImage(PdfImageData image)
        {
            string key = $"Im{_images.Count + 1}";
            _images.Add((key, image));
            return key;
        }

        private void RegisterGlyph(ushort glyphId, int codePoint)
        {
            if (!_usedUnicodeGlyphs.ContainsKey(glyphId))
            {
                _usedUnicodeGlyphs[glyphId] = codePoint;
            }
        }

        public void WriteTo(Stream output)
        {
            if (output == null) throw new ArgumentNullException(nameof(output));

            if (_pages.Count == 0)
            {
                AddPage(595.28f, 841.89f);
            }

            // Dynamic object ID allocation:
            // 1 = Catalog
            // 2 = Pages
            // 3..6 = Helvetica Type1 fonts (/F1..F4)
            // Optional Unicode Font (5 objects: Type0, CIDFont, FontDescriptor, FontFile2, ToUnicode)
            // Optional Images (1 or 2 objects each: Image XObject + optional SMask)
            // Pages (2 objects each: Page + Content stream)
            int nextObjId = 7;

            bool emitUnicodeFont = _unicodeFont != null && _usedUnicodeGlyphs.Count > 0;
            int uniType0Id = 0, uniCidId = 0, uniDescId = 0, uniFileId = 0, uniCmapId = 0;
            if (emitUnicodeFont)
            {
                uniType0Id = nextObjId++;
                uniCidId = nextObjId++;
                uniDescId = nextObjId++;
                uniFileId = nextObjId++;
                uniCmapId = nextObjId++;
            }

            var imageObjIds = new List<(string Key, int ImgObjId, int SmaskObjId, PdfImageData Image)>(_images.Count);
            foreach (var img in _images)
            {
                int imgId = nextObjId++;
                int smaskId = img.Image.AlphaMaskCompressedBytes != null ? nextObjId++ : 0;
                imageObjIds.Add((img.Key, imgId, smaskId, img.Image));
            }

            var pageObjIds = new List<(int PageId, int ContentId, List<int> LinkAnnotIds, List<int> WidgetAnnotIds)>(_pages.Count);
            var allAcroFormFieldIds = new List<int>();
            for (int i = 0; i < _pages.Count; i++)
            {
                int pageId = nextObjId++;
                int contentId = nextObjId++;
                var linkAnnotIds = new List<int>(_pages[i].Links.Count);
                for (int a = 0; a < _pages[i].Links.Count; a++)
                {
                    linkAnnotIds.Add(nextObjId++);
                }
                var widgetAnnotIds = new List<int>(_pages[i].FormWidgets.Count);
                for (int w = 0; w < _pages[i].FormWidgets.Count; w++)
                {
                    int wId = nextObjId++;
                    widgetAnnotIds.Add(wId);
                    allAcroFormFieldIds.Add(wId);
                }
                pageObjIds.Add((pageId, contentId, linkAnnotIds, widgetAnnotIds));
            }

            // Optional PAdES / PKCS#7 Digital Signature objects (Widget + Signature Dictionary)
            bool hasSignature = SigningCertificate != null;
            int sigFieldObjId = 0;
            int sigValueObjId = 0;
            if (hasSignature)
            {
                sigFieldObjId = nextObjId++;
                sigValueObjId = nextObjId++;
                allAcroFormFieldIds.Add(sigFieldObjId);
            }

            // Optional Outlines (Bookmarks)
            var validBookmarks = new List<(string Title, int PageObjId)>();
            foreach (var bm in _bookmarks)
            {
                if (bm.PageIndex >= 0 && bm.PageIndex < pageObjIds.Count)
                {
                    validBookmarks.Add((bm.Title, pageObjIds[bm.PageIndex].PageId));
                }
            }

            int outlinesRootId = 0;
            var outlineItemIds = new List<int>(validBookmarks.Count);
            if (validBookmarks.Count > 0)
            {
                outlinesRootId = nextObjId++;
                for (int i = 0; i < validBookmarks.Count; i++)
                {
                    outlineItemIds.Add(nextObjId++);
                }
            }

            // Optional PDF/UA-1 Structure Tree
            PdfUaTagWriter.StructureLayout? uaLayout = null;
            if (EnablePdfUa)
            {
                uaLayout = PdfUaTagWriter.AllocateIds(UaStructure, ref nextObjId);
            }

            // Optional PDF/A-2b and/or PDF/UA-1 XMP Metadata & sRGB OutputIntent ICC profile
            bool isPdfA = Compliance == PdfCompliance.PdfA2b;
            bool emitXmp = isPdfA || EnablePdfUa;
            int xmpObjId = emitXmp ? nextObjId++ : 0;
            int iccObjId = isPdfA ? nextObjId++ : 0;

            // Optional Encryption dictionary
            int encryptObjId = Encryption != null ? nextObjId++ : 0;

            // Document Info dictionary (always emitted for Producer + optional Title/Author/Subject/Keywords)
            int infoObjId = nextObjId++;

            int totalObjects = nextObjId - 1;
            var offsets = new long[totalObjects + 1];
            byte[] fileId = Encryption?.FileId ?? Guid.NewGuid().ToByteArray();

            byte[] MaybeEncryptStream(int objId, byte[] raw)
                => Encryption != null ? Encryption.EncryptBytes(objId, 0, raw) : raw;

            string EncodeMeta(int objId, string text)
                => Encryption != null ? Encryption.EncryptMetaStringToHex(objId, 0, text) : EncodePdfMetaString(text);

            string EncodeAsciiStr(int objId, string text)
                => Encryption != null ? Encryption.EncryptAsciiToHex(objId, 0, text) : $"({EscapeAsciiString(text)})";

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
            bool isAes256 = Encryption?.Algorithm == PdfEncryptionAlgorithm.Aes256;
            string pdfVersion = isAes256 ? "%PDF-2.0\n" : (isPdfA || EnablePdfUa || hasSignature ? "%PDF-1.7\n" : "%PDF-1.4\n");
            WriteAscii(pdfVersion);
            WriteBytes(new byte[] { (byte)'%', 0xE2, 0xE3, 0xCF, 0xD3, (byte)'\n' });

            // 1: Catalog
            offsets[1] = buffer.Position;
            string outlinesRef = outlinesRootId > 0 ? $" /Outlines {outlinesRootId} 0 R /PageMode /UseOutlines" : string.Empty;
            string xmpRef = xmpObjId > 0 ? $" /Metadata {xmpObjId} 0 R" : string.Empty;
            string pdfAIntentRef = isPdfA
                ? $" /OutputIntents [ << /Type /OutputIntent /S /GTS_PDFA1 /OutputConditionIdentifier (sRGB IEC61966-2.1) /RegistryName (http://www.color.org) /Info (sRGB IEC61966-2.1) /DestOutputProfile {iccObjId} 0 R >> ]"
                : string.Empty;
            string uaCatalogRef = EnablePdfUa && uaLayout != null
                ? $" /MarkInfo << /Marked true >> /Lang ({EscapeAsciiString(string.IsNullOrWhiteSpace(DocumentLanguage) ? "en-US" : DocumentLanguage)}) /ViewerPreferences << /DisplayDocTitle true >> /StructTreeRoot {uaLayout.StructTreeRootId} 0 R"
                : string.Empty;
            string acroFormRef = string.Empty;
            if (allAcroFormFieldIds.Count > 0)
            {
                var afSb = new StringBuilder(" /AcroForm << /Fields [ ");
                foreach (int fid in allAcroFormFieldIds)
                {
                    afSb.Append(fid).Append(" 0 R ");
                }
                afSb.Append("] /NeedAppearances true");
                if (hasSignature)
                {
                    afSb.Append(" /SigFlags 3");
                }
                afSb.Append(" /DR << /Font << /F1 3 0 R >> >> >>");
                acroFormRef = afSb.ToString();
            }
            WriteAscii($"1 0 obj\n<< /Type /Catalog /Pages 2 0 R{outlinesRef}{xmpRef}{pdfAIntentRef}{uaCatalogRef}{acroFormRef} >>\nendobj\n");

            // 2: Pages
            offsets[2] = buffer.Position;
            var kids = new StringBuilder();
            for (int i = 0; i < pageObjIds.Count; i++)
            {
                if (i > 0) kids.Append(' ');
                kids.Append(pageObjIds[i].PageId).Append(" 0 R");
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

            // Optional Unicode TrueType Font objects
            if (emitUnicodeFont && _unicodeFont != null)
            {
                string fontName = _unicodeFont.PostScriptName;

                // Type0 Font
                offsets[uniType0Id] = buffer.Position;
                WriteAscii(
                    $"{uniType0Id} 0 obj\n" +
                    $"<< /Type /Font /Subtype /Type0 /BaseFont /{fontName} /Encoding /Identity-H " +
                    $"/DescendantFonts [ {uniCidId} 0 R ] /ToUnicode {uniCmapId} 0 R >>\nendobj\n");

                // CIDFontType2 with /W glyph widths
                var widthsSb = new StringBuilder();
                var sortedGids = new List<ushort>(_usedUnicodeGlyphs.Keys);
                sortedGids.Sort();
                foreach (ushort gid in sortedGids)
                {
                    int w1000 = _unicodeFont.GetGlyphWidth1000(gid);
                    widthsSb.Append(gid).Append(" [").Append(w1000).Append("] ");
                }

                offsets[uniCidId] = buffer.Position;
                WriteAscii(
                    $"{uniCidId} 0 obj\n" +
                    $"<< /Type /Font /Subtype /CIDFontType2 /BaseFont /{fontName} " +
                    $"/CIDSystemInfo << /Registry (Adobe) /Ordering (Identity) /Supplement 0 >> " +
                    $"/FontDescriptor {uniDescId} 0 R /DW {_unicodeFont.DefaultWidth1000} " +
                    $"/W [ {widthsSb}] /CIDToGIDMap /Identity >>\nendobj\n");

                // FontDescriptor
                offsets[uniDescId] = buffer.Position;
                WriteAscii(
                    $"{uniDescId} 0 obj\n" +
                    $"<< /Type /FontDescriptor /FontName /{fontName} /Flags 32 " +
                    $"/FontBBox [ {_unicodeFont.XMin} {_unicodeFont.YMin} {_unicodeFont.XMax} {_unicodeFont.YMax} ] " +
                    $"/ItalicAngle 0 /Ascent {_unicodeFont.Ascent} /Descent {_unicodeFont.Descent} " +
                    $"/CapHeight {_unicodeFont.CapHeight} /StemV 80 /FontFile2 {uniFileId} 0 R >>\nendobj\n");

                // FontFile2 (compressed TTF stream, optionally subsetted in pure C#)
                byte[] fontPayload = EnableFontSubsetting
                    ? TrueTypeFontSubsetter.Subset(_unicodeFont.RawBytes, sortedGids)
                    : _unicodeFont.RawBytes;
                byte[] compressedFont = MaybeEncryptStream(uniFileId, ZlibCompress(fontPayload));
                offsets[uniFileId] = buffer.Position;
                WriteAscii(
                    $"{uniFileId} 0 obj\n" +
                    $"<< /Length {compressedFont.Length} /Length1 {fontPayload.Length} /Filter /FlateDecode >>\nstream\n");
                WriteBytes(compressedFont);
                WriteAscii("\nendstream\nendobj\n");

                // ToUnicode CMap
                byte[] cmapBytes = Encoding.ASCII.GetBytes(BuildToUnicodeCMap(sortedGids));
                byte[] cmapStream = MaybeEncryptStream(uniCmapId, _compressStreams ? ZlibCompress(cmapBytes) : cmapBytes);
                offsets[uniCmapId] = buffer.Position;
                if (_compressStreams)
                {
                    WriteAscii($"{uniCmapId} 0 obj\n<< /Length {cmapStream.Length} /Filter /FlateDecode >>\nstream\n");
                }
                else
                {
                    WriteAscii($"{uniCmapId} 0 obj\n<< /Length {cmapStream.Length} >>\nstream\n");
                }
                WriteBytes(cmapStream);
                WriteAscii("\nendstream\nendobj\n");
            }

            // Image XObjects
            foreach (var imgEntry in imageObjIds)
            {
                var img = imgEntry.Image;
                string smaskRef = imgEntry.SmaskObjId > 0 ? $" /SMask {imgEntry.SmaskObjId} 0 R" : string.Empty;
                byte[] imgStream = MaybeEncryptStream(imgEntry.ImgObjId, img.StreamBytes);

                offsets[imgEntry.ImgObjId] = buffer.Position;
                WriteAscii(
                    $"{imgEntry.ImgObjId} 0 obj\n" +
                    $"<< /Type /XObject /Subtype /Image /Width {img.Width} /Height {img.Height} " +
                    $"/ColorSpace {img.ColorSpace} /BitsPerComponent 8 /Filter {img.Filter}{smaskRef} " +
                    $"/Length {imgStream.Length} >>\nstream\n");
                WriteBytes(imgStream);
                WriteAscii("\nendstream\nendobj\n");

                if (imgEntry.SmaskObjId > 0 && img.AlphaMaskCompressedBytes != null)
                {
                    byte[] smaskStream = MaybeEncryptStream(imgEntry.SmaskObjId, img.AlphaMaskCompressedBytes);
                    offsets[imgEntry.SmaskObjId] = buffer.Position;
                    WriteAscii(
                        $"{imgEntry.SmaskObjId} 0 obj\n" +
                        $"<< /Type /XObject /Subtype /Image /Width {img.Width} /Height {img.Height} " +
                        $"/ColorSpace /DeviceGray /BitsPerComponent 8 /Filter /FlateDecode " +
                        $"/Length {smaskStream.Length} >>\nstream\n");
                    WriteBytes(smaskStream);
                    WriteAscii("\nendstream\nendobj\n");
                }
            }

            // Shared resource dictionary fragments
            string fontRes = emitUnicodeFont
                ? $"/F1 3 0 R /F2 4 0 R /F3 5 0 R /F4 6 0 R /F5 {uniType0Id} 0 R"
                : "/F1 3 0 R /F2 4 0 R /F3 5 0 R /F4 6 0 R";

            var xobjResSb = new StringBuilder();
            if (imageObjIds.Count > 0)
            {
                xobjResSb.Append(" /XObject << ");
                foreach (var imgEntry in imageObjIds)
                {
                    xobjResSb.Append('/').Append(imgEntry.Key).Append(' ').Append(imgEntry.ImgObjId).Append(" 0 R ");
                }
                xobjResSb.Append(">>");
            }
            string xobjRes = xobjResSb.ToString();

            // Pages, Content streams, Link Annotations & AcroForm Widget Annotations
            for (int i = 0; i < _pages.Count; i++)
            {
                var page = _pages[i];
                int pageObjId = pageObjIds[i].PageId;
                int contentObjId = pageObjIds[i].ContentId;
                var linkAnnotIds = pageObjIds[i].LinkAnnotIds;
                var widgetAnnotIds = pageObjIds[i].WidgetAnnotIds;
                bool attachSigField = hasSignature && i == 0;

                string annotsRef = string.Empty;
                if (linkAnnotIds.Count > 0 || widgetAnnotIds.Count > 0 || attachSigField)
                {
                    var aSb = new StringBuilder(" /Annots [ ");
                    for (int a = 0; a < linkAnnotIds.Count; a++)
                    {
                        aSb.Append(linkAnnotIds[a]).Append(" 0 R ");
                    }
                    for (int w = 0; w < widgetAnnotIds.Count; w++)
                    {
                        aSb.Append(widgetAnnotIds[w]).Append(" 0 R ");
                    }
                    if (attachSigField)
                    {
                        aSb.Append(sigFieldObjId).Append(" 0 R ");
                    }
                    aSb.Append(']');
                    annotsRef = aSb.ToString();
                }

                string tabsRef = EnablePdfUa ? " /Tabs /S" : string.Empty;
                offsets[pageObjId] = buffer.Position;
                WriteAscii(
                    $"{pageObjId} 0 obj\n" +
                    $"<< /Type /Page /Parent 2 0 R " +
                    $"/MediaBox [ 0 0 {Fmt(page.WidthPt)} {Fmt(page.HeightPt)} ] " +
                    $"/Resources << /Font << {fontRes} >>{xobjRes} >> " +
                    $"/Contents {contentObjId} 0 R{annotsRef}{tabsRef} >>\nendobj\n");

                byte[] rawContent = Encoding.ASCII.GetBytes(page.GetContentStream());
                byte[] streamBytes = MaybeEncryptStream(contentObjId, _compressStreams ? ZlibCompress(rawContent) : rawContent);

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

                for (int a = 0; a < linkAnnotIds.Count; a++)
                {
                    int annotObjId = linkAnnotIds[a];
                    var link = page.Links[a];
                    float y1 = page.HeightPt - link.YTop - link.Height;
                    float y2 = page.HeightPt - link.YTop;
                    string rect = $"[ {Fmt(link.X)} {Fmt(y1)} {Fmt(link.X + link.Width)} {Fmt(y2)} ]";

                    offsets[annotObjId] = buffer.Position;
                    if (!string.IsNullOrEmpty(link.Uri))
                    {
                        string uriVal = EncodeAsciiStr(annotObjId, link.Uri!);
                        WriteAscii(
                            $"{annotObjId} 0 obj\n" +
                            $"<< /Type /Annot /Subtype /Link /Rect {rect} /Border [ 0 0 0 ] " +
                            $"/A << /Type /Action /S /URI /URI {uriVal} >> >>\nendobj\n");
                    }
                    else if (!string.IsNullOrEmpty(link.TargetSheetName) &&
                             _sheetStartPages.TryGetValue(link.TargetSheetName!, out int targetPageIdx) &&
                             targetPageIdx >= 0 && targetPageIdx < pageObjIds.Count)
                    {
                        int targetPageObjId = pageObjIds[targetPageIdx].PageId;
                        WriteAscii(
                            $"{annotObjId} 0 obj\n" +
                            $"<< /Type /Annot /Subtype /Link /Rect {rect} /Border [ 0 0 0 ] " +
                            $"/Dest [ {targetPageObjId} 0 R /Fit ] >>\nendobj\n");
                    }
                    else
                    {
                        WriteAscii(
                            $"{annotObjId} 0 obj\n" +
                            $"<< /Type /Annot /Subtype /Link /Rect {rect} /Border [ 0 0 0 ] >>\nendobj\n");
                    }
                }

                for (int w = 0; w < widgetAnnotIds.Count; w++)
                {
                    int wObjId = widgetAnnotIds[w];
                    var widget = page.FormWidgets[w];
                    offsets[wObjId] = buffer.Position;
                    string dict = PdfAcroFormWriter.BuildWidgetDictionary(
                        wObjId, pageObjId, page.HeightPt, widget, EncodeMeta, EncodeAsciiStr);
                    WriteAscii($"{wObjId} 0 obj\n{dict}\nendobj\n");
                }
            }

            // Optional PAdES / PKCS#7 Signature Field & Signature Value Dictionary (placeholders patched after EOF)
            long byteRangePos = -1;
            int byteRangePlaceholderLen = 0;
            long contentsHexStartPos = -1; // position of '<'
            long contentsHexEndPos = -1;   // position right after '>'
            if (hasSignature && SigningCertificate != null)
            {
                int firstPageId = pageObjIds[0].PageId;
                offsets[sigFieldObjId] = buffer.Position;
                WriteAscii(
                    $"{sigFieldObjId} 0 obj\n" +
                    $"<< /Type /Annot /Subtype /Widget /FT /Sig /T (Signature1) /V {sigValueObjId} 0 R " +
                    $"/P {firstPageId} 0 R /Rect [ 0 0 0 0 ] /F 132 >>\nendobj\n");

                offsets[sigValueObjId] = buffer.Position;
                string sigTime = $"D:{DateTime.UtcNow:yyyyMMddHHmmss}Z";
                string signerName = string.IsNullOrWhiteSpace(SignatureSignerName)
                    ? (SigningCertificate.GetNameInfo(X509NameType.SimpleName, false) ?? "Jxls.Net Signer")
                    : SignatureSignerName!;
                WriteAscii($"{sigValueObjId} 0 obj\n<< /Type /Sig /Filter /Adobe.PPKLite /SubFilter /adbe.pkcs7.detached /ByteRange ");
                byteRangePos = buffer.Position;
                const string brPlaceholder = "[0 0000000000 0000000000 0000000000]";
                byteRangePlaceholderLen = brPlaceholder.Length;
                WriteAscii(brPlaceholder);
                WriteAscii(" /Contents ");
                contentsHexStartPos = buffer.Position;
                WriteAscii("<");
                WriteAscii(new string('0', PdfDigitalSigner.ReservedSignatureBytes * 2));
                WriteAscii(">");
                contentsHexEndPos = buffer.Position;
                WriteAscii($" /M ({EscapeAsciiString(sigTime)}) /Name {EncodePdfMetaString(signerName)}");
                if (!string.IsNullOrWhiteSpace(SignatureReason))
                {
                    WriteAscii($" /Reason {EncodePdfMetaString(SignatureReason!)}");
                }
                if (!string.IsNullOrWhiteSpace(SignatureLocation))
                {
                    WriteAscii($" /Location {EncodePdfMetaString(SignatureLocation!)}");
                }
                if (!string.IsNullOrWhiteSpace(SignatureContactInfo))
                {
                    WriteAscii($" /ContactInfo {EncodePdfMetaString(SignatureContactInfo!)}");
                }
                WriteAscii(" >>\nendobj\n");
            }

            // Optional Outlines (PDF Bookmarks)
            if (outlinesRootId > 0 && validBookmarks.Count > 0)
            {
                offsets[outlinesRootId] = buffer.Position;
                WriteAscii(
                    $"{outlinesRootId} 0 obj\n" +
                    $"<< /Type /Outlines /First {outlineItemIds[0]} 0 R /Last {outlineItemIds[outlineItemIds.Count - 1]} 0 R /Count {validBookmarks.Count} >>\nendobj\n");

                for (int i = 0; i < validBookmarks.Count; i++)
                {
                    int itemId = outlineItemIds[i];
                    var bm = validBookmarks[i];
                    string prevRef = i > 0 ? $" /Prev {outlineItemIds[i - 1]} 0 R" : string.Empty;
                    string nextRef = i + 1 < validBookmarks.Count ? $" /Next {outlineItemIds[i + 1]} 0 R" : string.Empty;
                    string encodedTitle = EncodeMeta(itemId, bm.Title);

                    offsets[itemId] = buffer.Position;
                    WriteAscii(
                        $"{itemId} 0 obj\n" +
                        $"<< /Title {encodedTitle} /Parent {outlinesRootId} 0 R{prevRef}{nextRef} /Dest [ {bm.PageObjId} 0 R /Fit ] >>\nendobj\n");
                }
            }

            // Optional PDF/UA-1 Structure Tree objects
            if (EnablePdfUa && uaLayout != null)
            {
                var pageIdList = new List<int>(pageObjIds.Count);
                for (int i = 0; i < pageObjIds.Count; i++) pageIdList.Add(pageObjIds[i].PageId);

                PdfUaTagWriter.WriteObjects(
                    uaLayout,
                    pageIdList,
                    EncodeMeta,
                    (objId, dictBody) =>
                    {
                        offsets[objId] = buffer.Position;
                        WriteAscii($"{objId} 0 obj\n{dictBody}\nendobj\n");
                    });
            }

            // Optional PDF/A-2b and/or PDF/UA-1 XMP Metadata & sRGB ICC OutputIntent Profile
            if (emitXmp && xmpObjId > 0)
            {
                byte[] xmpBytes = PdfAComplianceWriter.BuildXmpMetadata(Title, Author, Subject, Keywords, includePdfA: isPdfA, includePdfUa: EnablePdfUa);
                offsets[xmpObjId] = buffer.Position;
                WriteAscii($"{xmpObjId} 0 obj\n<< /Type /Metadata /Subtype /XML /Length {xmpBytes.Length} >>\nstream\n");
                WriteBytes(xmpBytes);
                WriteAscii("\nendstream\nendobj\n");
            }
            if (isPdfA && iccObjId > 0)
            {
                byte[] iccRaw = PdfAComplianceWriter.BuildMinimalSrgbIccProfile();
                byte[] iccCompressed = ZlibCompress(iccRaw);
                offsets[iccObjId] = buffer.Position;
                WriteAscii($"{iccObjId} 0 obj\n<< /N 3 /Length {iccCompressed.Length} /Filter /FlateDecode >>\nstream\n");
                WriteBytes(iccCompressed);
                WriteAscii("\nendstream\nendobj\n");
            }

            // Optional Encrypt dictionary (never encrypted itself per PDF spec)
            if (encryptObjId > 0 && Encryption != null)
            {
                offsets[encryptObjId] = buffer.Position;
                WriteAscii($"{encryptObjId} 0 obj\n{Encryption.BuildEncryptDictionary()}\nendobj\n");
            }

            // Info Dictionary
            offsets[infoObjId] = buffer.Position;
            var infoSb = new StringBuilder();
            infoSb.Append($"{infoObjId} 0 obj\n<< /Producer {EncodeMeta(infoObjId, "Jxls.Npoi.Pdf")}");
            infoSb.Append($" /CreationDate {EncodeAsciiStr(infoObjId, $"D:{DateTime.UtcNow:yyyyMMddHHmmss}Z")}");
            if (!string.IsNullOrWhiteSpace(Title)) infoSb.Append($" /Title {EncodeMeta(infoObjId, Title!)}");
            if (!string.IsNullOrWhiteSpace(Author)) infoSb.Append($" /Author {EncodeMeta(infoObjId, Author!)}");
            if (!string.IsNullOrWhiteSpace(Subject)) infoSb.Append($" /Subject {EncodeMeta(infoObjId, Subject!)}");
            if (!string.IsNullOrWhiteSpace(Keywords)) infoSb.Append($" /Keywords {EncodeMeta(infoObjId, Keywords!)}");
            infoSb.Append(" >>\nendobj\n");
            WriteAscii(infoSb.ToString());

            // Cross-reference table
            long xrefPos = buffer.Position;
            WriteAscii($"xref\n0 {totalObjects + 1}\n");
            WriteAscii("0000000000 65535 f \n");
            for (int id = 1; id <= totalObjects; id++)
            {
                WriteAscii($"{offsets[id]:D10} 00000 n \n");
            }

            // Trailer
            string idHex = PdfEncryption.ToHexString(fileId);
            string encryptRef = encryptObjId > 0 ? $" /Encrypt {encryptObjId} 0 R" : string.Empty;
            WriteAscii(
                $"trailer\n<< /Size {totalObjects + 1} /Root 1 0 R /Info {infoObjId} 0 R{encryptRef} /ID [ {idHex} {idHex} ] >>\n" +
                $"startxref\n{xrefPos}\n%%EOF\n");

            if (hasSignature && SigningCertificate != null && byteRangePos >= 0 && contentsHexStartPos > 0)
            {
                byte[] pdfBytes = buffer.ToArray();
                int r1Offset = 0;
                int r1Len = (int)contentsHexStartPos;
                int r2Offset = (int)contentsHexEndPos;
                int r2Len = pdfBytes.Length - r2Offset;

                string actualBr = $"[0 {r1Len} {r2Offset} {r2Len}]";
                if (actualBr.Length > byteRangePlaceholderLen)
                {
                    throw new InvalidOperationException("PDF file exceeds ByteRange placeholder width.");
                }
                string paddedBr = actualBr.PadRight(byteRangePlaceholderLen, ' ');
                byte[] brBytes = Encoding.ASCII.GetBytes(paddedBr);
                Buffer.BlockCopy(brBytes, 0, pdfBytes, (int)byteRangePos, brBytes.Length);

                byte[] pkcs7 = PdfDigitalSigner.CreateDetachedPkcs7Signature(
                    SigningCertificate, pdfBytes, r1Offset, r1Len, r2Offset, r2Len);
                if (pkcs7.Length > PdfDigitalSigner.ReservedSignatureBytes)
                {
                    throw new InvalidOperationException($"Detached PKCS#7 signature ({pkcs7.Length} bytes) exceeds reserved buffer ({PdfDigitalSigner.ReservedSignatureBytes} bytes).");
                }

                var hexSb = new StringBuilder(pkcs7.Length * 2);
                for (int i = 0; i < pkcs7.Length; i++)
                {
                    hexSb.Append(pkcs7[i].ToString("X2", CultureInfo.InvariantCulture));
                }
                byte[] sigHexBytes = Encoding.ASCII.GetBytes(hexSb.ToString());
                Buffer.BlockCopy(sigHexBytes, 0, pdfBytes, (int)contentsHexStartPos + 1, sigHexBytes.Length);

                output.Write(pdfBytes, 0, pdfBytes.Length);
                return;
            }

            buffer.Position = 0;
            buffer.CopyTo(output);
        }

        private string BuildToUnicodeCMap(List<ushort> sortedGids)
        {
            var sb = new StringBuilder();
            sb.Append("/CIDInit /ProcSet findresource begin\n");
            sb.Append("12 dict begin\n");
            sb.Append("begincmap\n");
            sb.Append("/CIDSystemInfo << /Registry (Adobe) /Ordering (UCS) /Supplement 0 >> def\n");
            sb.Append("/CMapName /Adobe-Identity-UCS def\n");
            sb.Append("/CMapType 2 def\n");
            sb.Append("1 begincodespacerange\n<0000> <FFFF>\nendcodespacerange\n");

            // PDF spec requires <= 100 entries per beginbfchar block
            const int chunkSize = 100;
            for (int start = 0; start < sortedGids.Count; start += chunkSize)
            {
                int count = Math.Min(chunkSize, sortedGids.Count - start);
                sb.Append(count).Append(" beginbfchar\n");
                for (int i = 0; i < count; i++)
                {
                    ushort gid = sortedGids[start + i];
                    int cp = _usedUnicodeGlyphs[gid];
                    sb.Append('<').Append(gid.ToString("X4", CultureInfo.InvariantCulture)).Append("> <");
                    if (cp <= 0xFFFF)
                    {
                        sb.Append(cp.ToString("X4", CultureInfo.InvariantCulture));
                    }
                    else
                    {
                        // UTF-16BE surrogate pair
                        int adj = cp - 0x10000;
                        int hi = 0xD800 | (adj >> 10);
                        int lo = 0xDC00 | (adj & 0x3FF);
                        sb.Append(hi.ToString("X4", CultureInfo.InvariantCulture))
                          .Append(lo.ToString("X4", CultureInfo.InvariantCulture));
                    }
                    sb.Append(">\n");
                }
                sb.Append("endbfchar\n");
            }

            sb.Append("endcmap\nCMapName currentdict /CMap defineresource pop\nend\nend\n");
            return sb.ToString();
        }

        internal static byte[] ZlibCompress(byte[] input)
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

        private static string EscapeAsciiString(string text)
        {
            var sb = new StringBuilder(text.Length);
            foreach (char c in text)
            {
                if (c == '\\' || c == '(' || c == ')') sb.Append('\\');
                sb.Append(c <= 0x7E && c >= 0x20 ? c : '?');
            }
            return sb.ToString();
        }

        private static string EncodePdfMetaString(string text)
        {
            bool isAscii = true;
            foreach (char c in text)
            {
                if (c < 0x20 || c > 0x7E)
                {
                    isAscii = false;
                    break;
                }
            }

            if (isAscii)
            {
                var sb = new StringBuilder(text.Length + 2);
                sb.Append('(');
                foreach (char c in text)
                {
                    if (c == '\\' || c == '(' || c == ')') sb.Append('\\');
                    sb.Append(c);
                }
                sb.Append(')');
                return sb.ToString();
            }

            // PDF UTF-16BE hex string with BOM (FEFF) for full Unicode metadata & bookmark titles
            byte[] utf16 = Encoding.BigEndianUnicode.GetBytes(text);
            var hex = new StringBuilder((utf16.Length * 2) + 6);
            hex.Append("<FEFF");
            foreach (byte b in utf16)
            {
                hex.Append(b.ToString("X2", CultureInfo.InvariantCulture));
            }
            hex.Append('>');
            return hex.ToString();
        }
    }

    internal sealed class PdfLinkAnnotation
    {
        public float X { get; set; }
        public float YTop { get; set; }
        public float Width { get; set; }
        public float Height { get; set; }
        public string? Uri { get; set; }
        public string? TargetSheetName { get; set; }
    }

    internal sealed class PdfPage
    {
        private readonly StringBuilder _sb = new(4096);
        private readonly TrueTypeFontData? _unicodeFont;
        private readonly bool _forceUnicodeForAscii;
        private readonly Action<ushort, int>? _registerGlyph;
        private int _nextMcid;
        public List<PdfLinkAnnotation> Links { get; } = new();
        public List<PdfFormWidgetAnnotation> FormWidgets { get; } = new();

        public float WidthPt { get; }
        public float HeightPt { get; }

        public int BeginMarkedContent(string tag)
        {
            int mcid = _nextMcid++;
            _sb.Append('/').Append(tag).Append(" <</MCID ").Append(mcid).Append(">> BDC\n");
            return mcid;
        }

        public void EndMarkedContent()
        {
            _sb.Append("EMC\n");
        }

        public void StrokeRect(float x, float yTop, float w, float h, float lineWidth, float r, float g, float b)
        {
            float yPdf = HeightPt - yTop - h;
            _sb.Append("q ")
               .Append(PdfDocumentWriter.Fmt(lineWidth)).Append(" w ")
               .Append(PdfDocumentWriter.Fmt(r)).Append(' ')
               .Append(PdfDocumentWriter.Fmt(g)).Append(' ')
               .Append(PdfDocumentWriter.Fmt(b)).Append(" RG ")
               .Append(PdfDocumentWriter.Fmt(x)).Append(' ')
               .Append(PdfDocumentWriter.Fmt(yPdf)).Append(' ')
               .Append(PdfDocumentWriter.Fmt(w)).Append(' ')
               .Append(PdfDocumentWriter.Fmt(h)).Append(" re S Q\n");
        }

        public void AddFormWidget(PdfFormWidgetAnnotation widget)
        {
            if (widget != null && widget.Width > 0f && widget.Height > 0f)
            {
                FormWidgets.Add(widget);
            }
        }

        public PdfPage(
            float widthPt,
            float heightPt,
            TrueTypeFontData? unicodeFont = null,
            Action<ushort, int>? registerGlyph = null,
            bool forceUnicodeForAscii = false)
        {
            WidthPt = widthPt;
            HeightPt = heightPt;
            _unicodeFont = unicodeFont;
            _registerGlyph = registerGlyph;
            _forceUnicodeForAscii = forceUnicodeForAscii;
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

        public void DrawPolyline(IReadOnlyList<(float X, float YTop)> points, float lineWidth, float r, float g, float b)
        {
            if (points == null || points.Count < 2)
            {
                return;
            }

            _sb.Append("q ")
               .Append(PdfDocumentWriter.Fmt(lineWidth)).Append(" w 1 J 1 j ")
               .Append(PdfDocumentWriter.Fmt(r)).Append(' ')
               .Append(PdfDocumentWriter.Fmt(g)).Append(' ')
               .Append(PdfDocumentWriter.Fmt(b)).Append(" RG ")
               .Append(PdfDocumentWriter.Fmt(points[0].X)).Append(' ')
               .Append(PdfDocumentWriter.Fmt(HeightPt - points[0].YTop)).Append(" m ");

            for (int i = 1; i < points.Count; i++)
            {
                _sb.Append(PdfDocumentWriter.Fmt(points[i].X)).Append(' ')
                   .Append(PdfDocumentWriter.Fmt(HeightPt - points[i].YTop)).Append(" l ");
            }

            _sb.Append("S Q\n");
        }

        public void FillPolygon(IReadOnlyList<(float X, float YTop)> points, float r, float g, float b)
        {
            if (points == null || points.Count < 3)
            {
                return;
            }

            _sb.Append("q ")
               .Append(PdfDocumentWriter.Fmt(r)).Append(' ')
               .Append(PdfDocumentWriter.Fmt(g)).Append(' ')
               .Append(PdfDocumentWriter.Fmt(b)).Append(" rg ")
               .Append(PdfDocumentWriter.Fmt(points[0].X)).Append(' ')
               .Append(PdfDocumentWriter.Fmt(HeightPt - points[0].YTop)).Append(" m ");

            for (int i = 1; i < points.Count; i++)
            {
                _sb.Append(PdfDocumentWriter.Fmt(points[i].X)).Append(' ')
                   .Append(PdfDocumentWriter.Fmt(HeightPt - points[i].YTop)).Append(" l ");
            }

            _sb.Append("h f Q\n");
        }

        public void AddExternalLink(float x, float yTop, float width, float height, string uri)
        {
            if (string.IsNullOrWhiteSpace(uri) || width <= 0f || height <= 0f) return;
            Links.Add(new PdfLinkAnnotation { X = x, YTop = yTop, Width = width, Height = height, Uri = uri.Trim() });
        }

        public void AddInternalLink(float x, float yTop, float width, float height, string targetSheetName)
        {
            if (string.IsNullOrWhiteSpace(targetSheetName) || width <= 0f || height <= 0f) return;
            Links.Add(new PdfLinkAnnotation { X = x, YTop = yTop, Width = width, Height = height, TargetSheetName = targetSheetName.Trim() });
        }

        public void DrawImage(string imageKey, float x, float yTop, float w, float h)
        {
            if (string.IsNullOrEmpty(imageKey) || w <= 0f || h <= 0f)
            {
                return;
            }

            float yPdf = HeightPt - yTop - h;
            _sb.Append("q ")
               .Append(PdfDocumentWriter.Fmt(w)).Append(" 0 0 ")
               .Append(PdfDocumentWriter.Fmt(h)).Append(' ')
               .Append(PdfDocumentWriter.Fmt(x)).Append(' ')
               .Append(PdfDocumentWriter.Fmt(yPdf)).Append(" cm /")
               .Append(imageKey).Append(" Do Q\n");
        }

        public void DrawText(
            string text,
            float x,
            float yTopBaseline,
            bool isBold,
            bool isItalic,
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

            _sb.Append("q ")
               .Append(PdfDocumentWriter.Fmt(clipX)).Append(' ')
               .Append(PdfDocumentWriter.Fmt(clipYPdf)).Append(' ')
               .Append(PdfDocumentWriter.Fmt(clipW)).Append(' ')
               .Append(PdfDocumentWriter.Fmt(clipH)).Append(" re W n ");

            AppendTextCommand(text, x, yPdf, isBold, isItalic, fontSize, r, g, b);
            _sb.Append("Q\n");
        }

        public void DrawUnclippedText(
            string text,
            float x,
            float yTopBaseline,
            bool isBold,
            bool isItalic,
            float fontSize,
            float r,
            float g,
            float b)
        {
            if (string.IsNullOrEmpty(text))
            {
                return;
            }

            float yPdf = HeightPt - yTopBaseline;
            _sb.Append("q ");
            AppendTextCommand(text, x, yPdf, isBold, isItalic, fontSize, r, g, b);
            _sb.Append("Q\n");
        }

        public void DrawDiagonalWatermark(string text, float fontSize = 42f)
        {
            if (string.IsNullOrWhiteSpace(text))
            {
                return;
            }

            // 35 degrees counter-clockwise, centered on page, light gray
            const float cos = 0.819f;
            const float sin = 0.574f;
            float textW = MeasureTextWidth(text, fontSize, bold: true);
            float cx = WidthPt / 2f;
            float cy = HeightPt / 2f;
            float startX = cx - (textW * cos * 0.5f);
            float startY = cy - (textW * sin * 0.5f);

            _sb.Append("q ");
            if (ShouldUseUnicodeFont(text))
            {
                string hex = EncodeUnicodeHex(text);
                _sb.Append("BT /F5 ").Append(PdfDocumentWriter.Fmt(fontSize)).Append(" Tf ")
                   .Append("0.86 0.86 0.86 rg ")
                   .Append(PdfDocumentWriter.Fmt(cos)).Append(' ').Append(PdfDocumentWriter.Fmt(sin)).Append(' ')
                   .Append(PdfDocumentWriter.Fmt(-sin)).Append(' ').Append(PdfDocumentWriter.Fmt(cos)).Append(' ')
                   .Append(PdfDocumentWriter.Fmt(startX)).Append(' ').Append(PdfDocumentWriter.Fmt(startY)).Append(" Tm <")
                   .Append(hex).Append("> Tj ET ");
            }
            else
            {
                string encoded = EncodePdfString(text);
                _sb.Append("BT /F2 ").Append(PdfDocumentWriter.Fmt(fontSize)).Append(" Tf ")
                   .Append("0.86 0.86 0.86 rg ")
                   .Append(PdfDocumentWriter.Fmt(cos)).Append(' ').Append(PdfDocumentWriter.Fmt(sin)).Append(' ')
                   .Append(PdfDocumentWriter.Fmt(-sin)).Append(' ').Append(PdfDocumentWriter.Fmt(cos)).Append(' ')
                   .Append(PdfDocumentWriter.Fmt(startX)).Append(' ').Append(PdfDocumentWriter.Fmt(startY)).Append(" Tm (")
                   .Append(encoded).Append(") Tj ET ");
            }
            _sb.Append("Q\n");
        }

        public float MeasureTextWidth(string text, float fontSize, bool bold)
        {
            if (string.IsNullOrEmpty(text)) return 0f;
            if (ShouldUseUnicodeFont(text))
            {
                return _unicodeFont!.MeasureTextWidth(text, fontSize, bold);
            }
            float avgFactor = bold ? 0.56f : 0.52f;
            return text.Length * fontSize * avgFactor;
        }

        private bool ShouldUseUnicodeFont(string text)
        {
            if (_unicodeFont == null) return false;
            if (_forceUnicodeForAscii) return true;
            for (int i = 0; i < text.Length; i++)
            {
                if (text[i] > 126)
                {
                    return true;
                }
            }
            return false;
        }

        internal string GetContentStream() => _sb.ToString();

        private void AppendTextCommand(
            string text,
            float x,
            float yPdf,
            bool isBold,
            bool isItalic,
            float fontSize,
            float r,
            float g,
            float b)
        {
            if (ShouldUseUnicodeFont(text))
            {
                string hex = EncodeUnicodeHex(text);
                string skew = isItalic ? "0.21" : "0";
                _sb.Append("BT /F5 ").Append(PdfDocumentWriter.Fmt(fontSize)).Append(" Tf ")
                   .Append(PdfDocumentWriter.Fmt(r)).Append(' ')
                   .Append(PdfDocumentWriter.Fmt(g)).Append(' ')
                   .Append(PdfDocumentWriter.Fmt(b)).Append(" rg ");

                if (isBold)
                {
                    float strokeW = Math.Max(0.25f, fontSize * 0.032f);
                    _sb.Append(PdfDocumentWriter.Fmt(r)).Append(' ')
                       .Append(PdfDocumentWriter.Fmt(g)).Append(' ')
                       .Append(PdfDocumentWriter.Fmt(b)).Append(" RG ")
                       .Append(PdfDocumentWriter.Fmt(strokeW)).Append(" w 2 Tr ");
                }

                _sb.Append("1 0 ").Append(skew).Append(" 1 ")
                   .Append(PdfDocumentWriter.Fmt(x)).Append(' ')
                   .Append(PdfDocumentWriter.Fmt(yPdf)).Append(" Tm <")
                   .Append(hex).Append("> Tj ET ");
                return;
            }

            string fontKey = (isBold, isItalic) switch
            {
                (true, true) => "F4",
                (true, false) => "F2",
                (false, true) => "F3",
                _ => "F1"
            };
            string encoded = EncodePdfString(text);

            _sb.Append("BT /").Append(fontKey).Append(' ')
               .Append(PdfDocumentWriter.Fmt(fontSize)).Append(" Tf ")
               .Append(PdfDocumentWriter.Fmt(r)).Append(' ')
               .Append(PdfDocumentWriter.Fmt(g)).Append(' ')
               .Append(PdfDocumentWriter.Fmt(b)).Append(" rg ")
               .Append("1 0 0 1 ")
               .Append(PdfDocumentWriter.Fmt(x)).Append(' ')
               .Append(PdfDocumentWriter.Fmt(yPdf)).Append(" Tm (")
               .Append(encoded).Append(") Tj ET ");
        }

        private string EncodeUnicodeHex(string input)
        {
            var sb = new StringBuilder(input.Length * 4);
            for (int i = 0; i < input.Length; i++)
            {
                int cp;
                if (char.IsHighSurrogate(input[i]) && i + 1 < input.Length && char.IsLowSurrogate(input[i + 1]))
                {
                    cp = char.ConvertToUtf32(input[i], input[i + 1]);
                    i++;
                }
                else
                {
                    cp = input[i];
                }

                if (cp == '\r' || cp == '\n' || cp == '\t')
                {
                    cp = ' ';
                }

                ushort gid = _unicodeFont!.GetGlyphId(cp);
                _registerGlyph?.Invoke(gid, cp);
                sb.Append(gid.ToString("X4", CultureInfo.InvariantCulture));
            }
            return sb.ToString();
        }

        private static string EncodePdfString(string input)
        {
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
