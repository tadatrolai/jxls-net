using System;
using System.Collections.Generic;
using System.IO;
using System.Security.Cryptography.X509Certificates;

namespace Jxls.Npoi.Pdf
{
    /// <summary>
    /// Standard PDF page sizes (portrait dimensions in points, 72 pt = 1 inch).
    /// </summary>
    public enum PdfPageSize
    {
        /// <summary>ISO A4 (595.28 x 841.89 pt).</summary>
        A4,
        /// <summary>US Letter (612 x 792 pt).</summary>
        Letter,
        /// <summary>US Legal (612 x 1008 pt).</summary>
        Legal,
        /// <summary>ISO A3 (841.89 x 1190.55 pt).</summary>
        A3,
        /// <summary>Custom dimensions specified via <see cref="PdfExportOptions.CustomWidthPt"/> and <see cref="PdfExportOptions.CustomHeightPt"/>.</summary>
        Custom
    }

    /// <summary>
    /// PDF conformance level emitted by <see cref="NpoiPdfExporter"/>.
    /// </summary>
    public enum PdfCompliance
    {
        /// <summary>Standard PDF output.</summary>
        Standard,
        /// <summary>ISO 19005-2 archival PDF/A-2b with XMP metadata, sRGB OutputIntent ICC profile, and File ID.</summary>
        PdfA2b
    }

    /// <summary>
    /// PDF Standard Security Handler encryption algorithm.
    /// </summary>
    public enum PdfEncryptionAlgorithm
    {
        /// <summary>RC4-128 (ISO 32000-1 V=2, R=3). Broadest legacy compatibility.</summary>
        Rc4_128,
        /// <summary>AES-256 (ISO 32000-2 V=5, R=6, SHA-256/384/512 + AES-256-CBC). Recommended for modern enterprise security.</summary>
        Aes256
    }

    /// <summary>
    /// Configuration options for exporting NPOI Excel workbooks to PDF via <see cref="NpoiPdfExporter"/>.
    /// </summary>
    public sealed class PdfExportOptions
    {
        /// <summary>Page size. Defaults to <see cref="PdfPageSize.A4"/>.</summary>
        public PdfPageSize PageSize { get; set; } = PdfPageSize.A4;

        /// <summary>Custom page width in points (used when <see cref="PageSize"/> is <see cref="PdfPageSize.Custom"/>).</summary>
        public float CustomWidthPt { get; set; } = 595.28f;

        /// <summary>Custom page height in points (used when <see cref="PageSize"/> is <see cref="PdfPageSize.Custom"/>).</summary>
        public float CustomHeightPt { get; set; } = 841.89f;

        /// <summary>
        /// Forces landscape (<c>true</c>) or portrait (<c>false</c>) orientation.
        /// When <c>null</c> (default), reads <c>sheet.PrintSetup.Landscape</c>.
        /// </summary>
        public bool? Landscape { get; set; }

        /// <summary>Top page margin in points (default 36 pt = 0.5 in).</summary>
        public float MarginTopPt { get; set; } = 36f;

        /// <summary>Bottom page margin in points (default 36 pt = 0.5 in).</summary>
        public float MarginBottomPt { get; set; } = 36f;

        /// <summary>Left page margin in points (default 36 pt = 0.5 in).</summary>
        public float MarginLeftPt { get; set; } = 36f;

        /// <summary>Right page margin in points (default 36 pt = 0.5 in).</summary>
        public float MarginRightPt { get; set; } = 36f;

        /// <summary>
        /// Scales column widths proportionally so all populated columns fit within the printable page width.
        /// Defaults to <c>true</c>. Ignored when <see cref="FitToWidth"/> is explicitly set.
        /// </summary>
        public bool FitColumnsToPageWidth { get; set; } = true;

        /// <summary>
        /// Optional horizontal page count target (Fit-to-M-pages wide, e.g. <c>1</c> or <c>2</c>).
        /// When set (&gt; 0), overrides <see cref="FitColumnsToPageWidth"/> and tiles wide sheets across M horizontal pages.
        /// </summary>
        public int? FitToWidth { get; set; }

        /// <summary>
        /// Optional vertical page count target (Fit-to-N-pages tall, e.g. <c>1</c> or <c>2</c>).
        /// When set (&gt; 0), scales row heights and fonts uniformly so the sheet fits within N vertical pages.
        /// </summary>
        public int? FitToHeight { get; set; }

        /// <summary>Draws light gray gridlines around cells without explicit borders. Defaults to <c>false</c>.</summary>
        public bool ShowGridlines { get; set; } = false;

        /// <summary>Renders a subtle page footer (<c>Page X of Y</c>). Defaults to <c>true</c>.</summary>
        public bool ShowPageNumbers { get; set; } = true;

        /// <summary>Evaluates workbook formulas before rendering. Defaults to <c>true</c>.</summary>
        public bool EvaluateFormulas { get; set; } = true;

        /// <summary>Compresses PDF page content streams with RFC 1950 zlib (<c>/FlateDecode</c>). Defaults to <c>true</c>.</summary>
        public bool CompressStreams { get; set; } = true;

        /// <summary>Default font size in points when a cell has no explicit font height. Defaults to 9 pt.</summary>
        public float DefaultFontSizePt { get; set; } = 9f;

        /// <summary>
        /// Optional subset of sheet names to export. When <c>null</c> or empty, exports all visible sheets.
        /// </summary>
        public IReadOnlyList<string>? SheetNames { get; set; }

        /// <summary>
        /// Optional path to a TrueType (<c>.ttf</c>) font file to embed for full Unicode support
        /// (Vietnamese, CJK, Cyrillic, accented Latin). Takes precedence over <see cref="FontStream"/>
        /// and <see cref="AutoDiscoverSystemUnicodeFont"/>.
        /// </summary>
        public string? FontFilePath { get; set; }

        /// <summary>
        /// Optional stream containing a TrueType (<c>.ttf</c>) font to embed for full Unicode support.
        /// </summary>
        public Stream? FontStream { get; set; }

        /// <summary>
        /// Automatically discovers a standard system Unicode TrueType font (e.g. Arial/Segoe UI on Windows,
        /// DejaVu Sans/Noto Sans/Liberation Sans on Linux, Arial on macOS) when neither <see cref="FontFilePath"/>
        /// nor <see cref="FontStream"/> is specified. Falls back cleanly to Type1 Helvetica if none is found.
        /// Defaults to <c>true</c>.
        /// </summary>
        public bool AutoDiscoverSystemUnicodeFont { get; set; } = true;

        /// <summary>
        /// Subsets embedded TrueType (<c>.ttf</c>) fonts in pure managed C# so only glyphs actually used
        /// in the document (plus composite components) are stored in <c>/FontFile2</c>, typically shrinking
        /// Unicode PDFs by 70%–92%. Defaults to <c>true</c>.
        /// </summary>
        public bool EnableFontSubsetting { get; set; } = true;

        /// <summary>
        /// Renders embedded Excel images (PNG/JPEG pictures, <c>jx:image</c>, <c>jx:qr</c>, <c>jx:barcode</c>)
        /// positioned via sheet anchors. Defaults to <c>true</c>.
        /// </summary>
        public bool IncludeImages { get; set; } = true;

        /// <summary>
        /// Renders Excel worksheet print headers and footers (supporting <c>&amp;P</c>, <c>&amp;N</c>, <c>&amp;D</c>).
        /// Defaults to <c>true</c>.
        /// </summary>
        public bool IncludeHeaderFooter { get; set; } = true;

        /// <summary>
        /// Optional diagonal text watermark drawn across every exported PDF page (e.g. <c>"CONFIDENTIAL"</c>).
        /// </summary>
        public string? WatermarkText { get; set; }

        /// <summary>
        /// Emits PDF Bookmarks / Outlines (one entry per exported worksheet) in the PDF navigation panel.
        /// Defaults to <c>true</c>.
        /// </summary>
        public bool IncludeBookmarks { get; set; } = true;

        /// <summary>
        /// Renders Excel 2010+ Sparklines (<c>&lt;x14:sparklineGroups&gt;</c> / <c>jx:sparkline</c>) as crisp
        /// vector line, column, or stacked (win/loss) graphics inside their target cells.
        /// Defaults to <c>true</c>.
        /// </summary>
        public bool IncludeSparklines { get; set; } = true;

        /// <summary>
        /// Renders DrawingML shapes (<c>jx:shape</c> / <see cref="NPOI.XSSF.UserModel.XSSFSimpleShape"/>) as PDF vectors.
        /// Defaults to <c>true</c>.
        /// </summary>
        public bool IncludeShapes { get; set; } = true;

        /// <summary>
        /// Renders Conditional Formatting DataBars (<c>jx:format</c> / <see cref="NPOI.SS.UserModel.IDataBarFormatting"/>) inside numeric cells.
        /// Defaults to <c>true</c>.
        /// </summary>
        public bool IncludeDataBars { get; set; } = true;

        /// <summary>
        /// Optional PDF Document Title metadata (<c>/Info /Title</c>). When <c>null</c>, auto-populated from
        /// workbook CoreProperties (<c>Title</c>) if available.
        /// </summary>
        public string? Title { get; set; }

        /// <summary>
        /// Optional PDF Document Author metadata (<c>/Info /Author</c>). When <c>null</c>, auto-populated from
        /// workbook CoreProperties (<c>Creator</c>) if available.
        /// </summary>
        public string? Author { get; set; }

        /// <summary>
        /// Optional PDF Document Subject metadata (<c>/Info /Subject</c>). When <c>null</c>, auto-populated from
        /// workbook CoreProperties (<c>Subject</c>) if available.
        /// </summary>
        public string? Subject { get; set; }

        /// <summary>
        /// Optional PDF Document Keywords metadata (<c>/Info /Keywords</c>). When <c>null</c>, auto-populated from
        /// workbook CoreProperties (<c>Keywords</c>) if available.
        /// </summary>
        public string? Keywords { get; set; }

        /// <summary>
        /// PDF compliance profile (<see cref="PdfCompliance.Standard"/> or <see cref="PdfCompliance.PdfA2b"/>).
        /// Defaults to <see cref="PdfCompliance.Standard"/>.
        /// </summary>
        public PdfCompliance Compliance { get; set; } = PdfCompliance.Standard;

        /// <summary>
        /// Optional user (open) password to encrypt the PDF.
        /// Cannot be combined with <see cref="PdfCompliance.PdfA2b"/>.
        /// </summary>
        public string? UserPassword { get; set; }

        /// <summary>
        /// Optional owner (permissions) password for PDF encryption. Defaults to <see cref="UserPassword"/> if omitted.
        /// </summary>
        public string? OwnerPassword { get; set; }

        /// <summary>
        /// Encryption algorithm used when <see cref="UserPassword"/> or <see cref="OwnerPassword"/> is specified.
        /// Defaults to <see cref="PdfEncryptionAlgorithm.Rc4_128"/> for backward compatibility; set to
        /// <see cref="PdfEncryptionAlgorithm.Aes256"/> for PDF 2.0 AES-256 (V=5, R=6).
        /// </summary>
        public PdfEncryptionAlgorithm EncryptionAlgorithm { get; set; } = PdfEncryptionAlgorithm.Rc4_128;

        /// <summary>Allows printing when PDF encryption is enabled. Defaults to <c>true</c>.</summary>
        public bool AllowPrint { get; set; } = true;

        /// <summary>Allows text/graphics copying when PDF encryption is enabled. Defaults to <c>true</c>.</summary>
        public bool AllowCopy { get; set; } = true;

        /// <summary>Allows document modification when PDF encryption is enabled. Defaults to <c>true</c>.</summary>
        public bool AllowModify { get; set; } = true;

        /// <summary>
        /// Optional X.509 certificate with private key (RSA or ECDSA) used to apply a PAdES/PKCS#7 detached digital signature
        /// (<c>/SubFilter /adbe.pkcs7.detached</c> + <c>/ByteRange</c> + <c>/Contents</c>) to the exported PDF.
        /// </summary>
        public X509Certificate2? SigningCertificate { get; set; }

        /// <summary>Optional reason recorded in the PDF digital signature dictionary (<c>/Reason</c>).</summary>
        public string? SignatureReason { get; set; }

        /// <summary>Optional signing location recorded in the PDF digital signature dictionary (<c>/Location</c>).</summary>
        public string? SignatureLocation { get; set; }

        /// <summary>Optional contact information recorded in the PDF digital signature dictionary (<c>/ContactInfo</c>).</summary>
        public string? SignatureContactInfo { get; set; }

        /// <summary>Optional signer display name (<c>/Name</c>). Defaults to the certificate subject CN.</summary>
        public string? SignatureSignerName { get; set; }

        /// <summary>
        /// Emits ISO 14289-1 (PDF/UA-1) accessibility tagging: <c>/StructTreeRoot</c>, <c>/MarkInfo &lt;&lt;/Marked true&gt;&gt;</c>,
        /// <c>/Lang</c>, <c>Table/TR/TH/TD</c> and <c>Figure</c> with <c>/Alt</c> text, plus <c>pdfuaid:part=1</c> XMP metadata.
        /// Defaults to <c>false</c>.
        /// </summary>
        public bool EnablePdfUa { get; set; } = false;

        /// <summary>
        /// BCP-47 document language tag emitted in <c>/Catalog /Lang</c> when <see cref="EnablePdfUa"/> is enabled.
        /// Defaults to <c>"en-US"</c>.
        /// </summary>
        public string DocumentLanguage { get; set; } = "en-US";

        /// <summary>
        /// Emits interactive PDF AcroForm widgets (<c>/AcroForm</c> + <c>/Subtype /Widget</c> for <c>/FT /Tx</c>,
        /// <c>/FT /Btn</c>, and <c>/FT /Ch</c>) for Excel form controls (<c>jx:formControl</c>), checkboxes, and list validations.
        /// Defaults to <c>false</c>.
        /// </summary>
        public bool EnableAcroForm { get; set; } = false;

        /// <summary>Renders native Excel charts (<c>jx:chart</c> / <c>XSSFChart</c>) as crisp vector PDF charts. Defaults to <c>true</c>.</summary>
        public bool IncludeCharts { get; set; } = true;

        /// <summary>Emits clickable PDF link annotations (<c>/Subtype /Link</c>) for external URLs and internal sheet links. Defaults to <c>true</c>.</summary>
        public bool IncludeHyperlinks { get; set; } = true;

        internal (float Width, float Height) ResolveDimensions(bool isLandscape)
        {
            float w, h;
            switch (PageSize)
            {
                case PdfPageSize.Letter:
                    w = 612f; h = 792f;
                    break;
                case PdfPageSize.Legal:
                    w = 612f; h = 1008f;
                    break;
                case PdfPageSize.A3:
                    w = 841.89f; h = 1190.55f;
                    break;
                case PdfPageSize.Custom:
                    w = CustomWidthPt > 72f ? CustomWidthPt : 595.28f;
                    h = CustomHeightPt > 72f ? CustomHeightPt : 841.89f;
                    break;
                case PdfPageSize.A4:
                default:
                    w = 595.28f; h = 841.89f;
                    break;
            }
            return isLandscape ? (h, w) : (w, h);
        }
    }
}
