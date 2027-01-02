using System;
using System.IO;
using System.Security.Cryptography;
using System.Security.Cryptography.X509Certificates;
using System.Text;
using System.Text.RegularExpressions;
using Jxls.Npoi.Pdf;
using NPOI.SS.UserModel;
using NPOI.SS.Util;
using NPOI.XSSF.UserModel;
using Xunit;

namespace Jxls.Tests
{
    public class V80PdfSecurityUaAcroFormTests
    {
        private static X509Certificate2 CreateSelfSignedRsaCert(string cn = "CN=JxlsNet-Test-Signer")
        {
            using var rsa = RSA.Create(2048);
            var req = new CertificateRequest(cn, rsa, HashAlgorithmName.SHA256, RSASignaturePadding.Pkcs1);
            var cert = req.CreateSelfSigned(DateTimeOffset.UtcNow.AddDays(-1), DateTimeOffset.UtcNow.AddYears(1));
            // Export and re-import to ensure ephemeral/exportable private key works across platforms
            return new X509Certificate2(cert.Export(X509ContentType.Pfx, "test"), "test", X509KeyStorageFlags.Exportable);
        }

        private static XSSFWorkbook BuildSampleWorkbookWithShapeAndDataBar()
        {
            var wb = new XSSFWorkbook();
            var sheet = (XSSFSheet)wb.CreateSheet("Summary");

            var header = sheet.CreateRow(0);
            header.CreateCell(0).SetCellValue("Region");
            header.CreateCell(1).SetCellValue("Revenue");

            var r1 = sheet.CreateRow(1);
            r1.CreateCell(0).SetCellValue("North");
            r1.CreateCell(1).SetCellValue(1200);

            var r2 = sheet.CreateRow(2);
            r2.CreateCell(0).SetCellValue("South");
            r2.CreateCell(1).SetCellValue(2400);

            // Add DataBar Conditional Formatting on B2:B3
            var scf = sheet.SheetConditionalFormatting;
            var dbRule = scf.CreateConditionalFormattingRule(new XSSFColor(new byte[] { 0x63, 0x8E, 0xC6 }, null));
            scf.AddConditionalFormatting(new[] { CellRangeAddress.ValueOf("B2:B3") }, dbRule);

            // Add DrawingML Shape
            var drawing = (XSSFDrawing)sheet.CreateDrawingPatriarch();
            var anchor = (XSSFClientAnchor)drawing.CreateAnchor(0, 0, 0, 0, 0, 1, 2, 3);
            var shape = drawing.CreateSimpleShape(anchor);
            shape.ShapeType = (int)ShapeTypes.RoundedRectangle;
            shape.SetFillColor(0xE8, 0xF0, 0xFE);
            shape.SetLineStyleColor(0x1D, 0x4E, 0xD8);
            shape.SetText(new XSSFRichTextString("APPROVED"));

            return wb;
        }

        [Fact]
        public void TC10_PAdES_DigitalSignature_EmbedsValidByteRangeAndDetachedPkcs7()
        {
            using var wb = BuildSampleWorkbookWithShapeAndDataBar();
            using var cert = CreateSelfSignedRsaCert();

            byte[] pdfBytes = NpoiPdfExporter.ExportToBytes(wb, new PdfExportOptions
            {
                CompressStreams = false,
                AutoDiscoverSystemUnicodeFont = false,
                SigningCertificate = cert,
                SignatureReason = "Quarterly Financial Approval",
                SignatureLocation = "Hanoi",
                SignatureContactInfo = "audit@example.com"
            });

            string pdfText = Encoding.ASCII.GetString(pdfBytes);

            Assert.StartsWith("%PDF-1.7", pdfText);
            Assert.Contains("/Type /Sig", pdfText);
            Assert.Contains("/Filter /Adobe.PPKLite", pdfText);
            Assert.Contains("/SubFilter /adbe.pkcs7.detached", pdfText);
            Assert.Contains("/SigFlags 3", pdfText);
            Assert.Contains("/Reason (Quarterly Financial Approval)", pdfText);
            Assert.Contains("/Location (Hanoi)", pdfText);

            // Verify /ByteRange has real non-zero offsets and /Contents starts with DER SEQUENCE (3082...)
            var brMatch = Regex.Match(pdfText, @"/ByteRange \[0 (\d+) (\d+) (\d+)\]");
            Assert.True(brMatch.Success, "Expected patched /ByteRange [0 r1 r2 r3]");
            int r1 = int.Parse(brMatch.Groups[1].Value);
            int r2 = int.Parse(brMatch.Groups[2].Value);
            int r3 = int.Parse(brMatch.Groups[3].Value);
            Assert.True(r1 > 100);
            Assert.True(r2 > r1);
            Assert.Equal(pdfBytes.Length, r2 + r3);

            var contentsMatch = Regex.Match(pdfText, @"/Contents <([0-9A-Fa-f]+)>");
            Assert.True(contentsMatch.Success);
            string hex = contentsMatch.Groups[1].Value;
            Assert.StartsWith("3082", hex, StringComparison.OrdinalIgnoreCase); // ASN.1 DER ContentInfo SEQUENCE
        }

        [Fact]
        public void TC10_Aes256_Encryption_EmitsPdf20V5R6WithAesV3AndPerms()
        {
            using var wb = BuildSampleWorkbookWithShapeAndDataBar();

            byte[] pdfBytes = NpoiPdfExporter.ExportToBytes(wb, new PdfExportOptions
            {
                CompressStreams = false,
                AutoDiscoverSystemUnicodeFont = false,
                UserPassword = "user-secret-256",
                OwnerPassword = "owner-secret-256",
                EncryptionAlgorithm = PdfEncryptionAlgorithm.Aes256,
                AllowPrint = true,
                AllowCopy = false,
                AllowModify = false
            });

            string pdfText = Encoding.ASCII.GetString(pdfBytes);

            Assert.StartsWith("%PDF-2.0", pdfText);
            Assert.Contains("/Filter /Standard /V 5 /R 6 /Length 256", pdfText);
            Assert.Contains("/CFM /AESV3", pdfText);
            Assert.Contains("/OE <", pdfText);
            Assert.Contains("/UE <", pdfText);
            Assert.Contains("/Perms <", pdfText);
            Assert.Contains("/Encrypt ", pdfText);
        }

        [Fact]
        public void TC10_FitToMxN_And_Shapes_DataBars_RenderCleanly()
        {
            using var wb = BuildSampleWorkbookWithShapeAndDataBar();
            var sheet = (XSSFSheet)wb.GetSheetAt(0);
            // Add 60 rows so FitToHeight=2 exercises vertical scaling
            for (int r = 3; r < 60; r++)
            {
                var row = sheet.CreateRow(r);
                row.CreateCell(0).SetCellValue($"Item {r}");
                row.CreateCell(1).SetCellValue(r * 100);
            }

            byte[] pdfBytes = NpoiPdfExporter.ExportToBytes(wb, new PdfExportOptions
            {
                CompressStreams = false,
                AutoDiscoverSystemUnicodeFont = false,
                FitToWidth = 1,
                FitToHeight = 2,
                IncludeShapes = true,
                IncludeDataBars = true
            });

            string pdfText = Encoding.ASCII.GetString(pdfBytes);
            Assert.Contains("(APPROVED) Tj", pdfText); // Shape text rendered
            Assert.Contains("0.39 0.56 0.78 rg", pdfText); // DataBar color (#638EC6 -> 0.39, 0.56, 0.78)
            // Page count should be <= 2 due to FitToHeight=2
            var countMatch = Regex.Match(pdfText, @"/Type /Pages /Kids \[[^\]]+\] /Count (\d+)");
            Assert.True(countMatch.Success);
            int pageCount = int.Parse(countMatch.Groups[1].Value);
            Assert.InRange(pageCount, 1, 2);
        }

        [Fact]
        public void TC11_PdfUa1_Accessibility_EmitsStructTreeRootTableAndFigureAlt()
        {
            using var wb = BuildSampleWorkbookWithShapeAndDataBar();

            byte[] pdfBytes = NpoiPdfExporter.ExportToBytes(wb, new PdfExportOptions
            {
                CompressStreams = false,
                AutoDiscoverSystemUnicodeFont = false,
                EnablePdfUa = true,
                DocumentLanguage = "vi-VN",
                Title = "Accessible Report"
            });

            string pdfText = Encoding.ASCII.GetString(pdfBytes);

            Assert.Contains("/MarkInfo << /Marked true >>", pdfText);
            Assert.Contains("/Lang (vi-VN)", pdfText);
            Assert.Contains("/ViewerPreferences << /DisplayDocTitle true >>", pdfText);
            Assert.Contains("/StructTreeRoot ", pdfText);
            Assert.Contains("/Type /StructTreeRoot", pdfText);
            Assert.Contains("/S /Document", pdfText);
            Assert.Contains("/S /Table", pdfText);
            Assert.Contains("/S /TR", pdfText);
            Assert.Contains("/S /TH", pdfText);
            Assert.Contains("/S /TD", pdfText);
            Assert.Contains("/S /Figure", pdfText);
            Assert.Contains("/Alt (APPROVED)", pdfText);
            Assert.Contains("<pdfuaid:part>1</pdfuaid:part>", pdfText);
            Assert.Contains("/TH <</MCID ", pdfText);
            Assert.Contains("EMC", pdfText);
        }
    }
}
