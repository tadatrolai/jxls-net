using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Security.Cryptography;
using System.Security.Cryptography.X509Certificates;
using System.Text;
using Jxls.Builder;
using Jxls.Common;
using Jxls.Npoi.Pdf;
using Jxls.Npoi.Security;
using Jxls.Transform.Npoi;
using Jxls.Validation.Npoi;
using NPOI.SS.UserModel;
using NPOI.XSSF.UserModel;
using Xunit;

namespace Jxls.Tests
{
    public class V60EnterpriseFeaturesTests
    {
        private static void SetComment(ISheet sheet, int rowIdx, int colIdx, string commentText)
        {
            var drawing = sheet.CreateDrawingPatriarch();
            var anchor = sheet.Workbook.GetCreationHelper().CreateClientAnchor();
            anchor.Col1 = colIdx;
            anchor.Col2 = colIdx + 2;
            anchor.Row1 = rowIdx;
            anchor.Row2 = rowIdx + 2;
            var comment = drawing.CreateCellComment(anchor);
            comment.String = sheet.Workbook.GetCreationHelper().CreateRichTextString(commentText);
            var row = sheet.GetRow(rowIdx) ?? sheet.CreateRow(rowIdx);
            var cell = row.GetCell(colIdx) ?? row.CreateCell(colIdx);
            cell.CellComment = comment;
        }

        private static MemoryStream SaveToStream(IWorkbook wb)
        {
            var ms = new MemoryStream();
            wb.Write(ms, leaveOpen: true);
            ms.Position = 0;
            return ms;
        }

        private static X509Certificate2 CreateSelfSignedCert(string subjectName = "CN=JxlsNet-Test-Signer")
        {
            using var rsa = RSA.Create(2048);
            var req = new CertificateRequest(subjectName, rsa, HashAlgorithmName.SHA256, RSASignaturePadding.Pkcs1);
            var cert = req.CreateSelfSigned(DateTimeOffset.UtcNow.AddDays(-1), DateTimeOffset.UtcNow.AddYears(1));
            // Export and reload as PFX so private key is reliably accessible across Windows/Linux/macOS
            byte[] pfx = cert.Export(X509ContentType.Pfx, "test");
            cert.Dispose();
            return new X509Certificate2(pfx, "test", X509KeyStorageFlags.Exportable);
        }

        private static MemoryStream InjectFakeVbaMacro(MemoryStream xlsxStream)
        {
            var ms = new MemoryStream();
            byte[] raw = xlsxStream.ToArray();
            ms.Write(raw, 0, raw.Length);
            ms.Position = 0;
            using (var zip = new ZipArchive(ms, ZipArchiveMode.Update, leaveOpen: true))
            {
                var vba = zip.CreateEntry("xl/vbaProject.bin");
                using (var s = vba.Open())
                {
                    byte[] payload = Encoding.UTF8.GetBytes("FAKE-VBA-MACRO-PAYLOAD");
                    s.Write(payload, 0, payload.Length);
                }

                // Register /xl/vbaProject.bin in [Content_Types].xml so the .xlsm is OPC-compliant
                var ctEntry = zip.GetEntry("[Content_Types].xml");
                if (ctEntry != null)
                {
                    string ctXml;
                    using (var sr = new StreamReader(ctEntry.Open(), Encoding.UTF8, detectEncodingFromByteOrderMarks: true))
                    {
                        ctXml = sr.ReadToEnd().TrimStart('\uFEFF');
                    }
                    ctEntry.Delete();
                    ctXml = ctXml.Replace(
                        "</Types>",
                        "<Override PartName=\"/xl/vbaProject.bin\" ContentType=\"application/vnd.ms-office.vbaProject\"/></Types>");
                    var newCt = zip.CreateEntry("[Content_Types].xml");
                    using var sw = new StreamWriter(newCt.Open(), Encoding.UTF8);
                    sw.Write(ctXml);
                }
            }
            ms.Position = 0;
            return ms;
        }

        // TC34: jx:pivot bound dynamically to expanded jx:each range on Data sheet
        [Fact]
        public void TC34_JxPivot_CreatesDynamicPivotTableBoundToExpandedJxEachRange()
        {
            using var templateWb = new XSSFWorkbook();

            // Sheet 1: Data with jx:each
            var dataSheet = templateWb.CreateSheet("Data");
            var h = dataSheet.CreateRow(0);
            h.CreateCell(0).SetCellValue("Region");
            h.CreateCell(1).SetCellValue("Quarter");
            h.CreateCell(2).SetCellValue("Amount");
            h.CreateCell(3).SetCellValue("Category");

            var r1 = dataSheet.CreateRow(1);
            r1.CreateCell(0).SetCellValue("${row.Region}");
            r1.CreateCell(1).SetCellValue("${row.Quarter}");
            r1.CreateCell(2).SetCellValue("${row.Amount}");
            r1.CreateCell(3).SetCellValue("${row.Category}");

            SetComment(dataSheet, 0, 0, "jx:area(lastCell=\"D2\")");
            SetComment(dataSheet, 1, 0, "jx:each(items=\"sales\" var=\"row\" lastCell=\"D2\")");

            // Sheet 2: Summary with jx:pivot
            var summarySheet = templateWb.CreateSheet("Summary");
            summarySheet.CreateRow(0).CreateCell(0).SetCellValue("Sales Pivot");
            SetComment(summarySheet, 0, 0, "jx:area(lastCell=\"B3\")");
            summarySheet.CreateRow(2).CreateCell(0).SetCellValue("");
            SetComment(summarySheet, 2, 0,
                "jx:pivot(sourceRange=\"Data!A1:D2\" rows=\"Region\" columns=\"Quarter\" values=\"Amount:sum\" filters=\"Category\" lastCell=\"A3\")");

            using var templateStream = SaveToStream(templateWb);

            // Validate template recognizes jx:pivot
            var validation = JxlsTemplateValidator.Validate(templateStream);
            Assert.True(validation.IsValid, string.Join("; ", validation.Issues));
            templateStream.Position = 0;

            var sales = new List<object>
            {
                new { Region = "North", Quarter = "Q1", Amount = 100.0, Category = "Hardware" },
                new { Region = "North", Quarter = "Q2", Amount = 250.0, Category = "Software" },
                new { Region = "South", Quarter = "Q1", Amount = 180.0, Category = "Hardware" },
                new { Region = "South", Quarter = "Q2", Amount = 320.0, Category = "Software" }
            };

            using var output = new MemoryStream();
            JxlsNpoiTemplateFillerBuilder.NewInstance()
                .WithTemplate(templateStream)
                .BuildAndFill(new Dictionary<string, object?> { ["sales"] = sales }, new JxlsOutputStream(output));

            using var outWb = new XSSFWorkbook(new MemoryStream(output.ToArray()));
            var outSummary = (XSSFSheet)outWb.GetSheet("Summary");
            var pivots = outSummary.GetPivotTables();

            Assert.Single(pivots);
            var pivot = pivots[0];
            Assert.Equal("PivotStyleMedium9", pivot.StyleName);
            Assert.Contains(0, pivot.GetRowLabelColumns());
            Assert.Contains(1, pivot.GetColLabelColumns());

            // Verify pivot cache source range dynamically expanded from A1:D2 -> A1:D5 in OOXML
            using var outZip = new ZipArchive(new MemoryStream(output.ToArray()), ZipArchiveMode.Read);
            var cacheDefEntry = outZip.Entries.FirstOrDefault(e => e.FullName.Contains("pivotCacheDefinition", StringComparison.OrdinalIgnoreCase));
            Assert.NotNull(cacheDefEntry);
            using var sr = new StreamReader(cacheDefEntry!.Open(), Encoding.UTF8, detectEncodingFromByteOrderMarks: true);
            string cacheXml = sr.ReadToEnd();
            Assert.Contains("ref=\"A1:D5\"", cacheXml);
        }

        // TC35: jx:lock unlocks specific input cells under WithSheetProtection
        [Fact]
        public void TC35_JxLock_UnlocksInputCellsUnderSheetProtection()
        {
            using var templateWb = new XSSFWorkbook();
            var sheet = templateWb.CreateSheet("Form");
            var r0 = sheet.CreateRow(0);
            r0.CreateCell(0).SetCellValue("Readonly Header");
            r0.CreateCell(1).SetCellValue("Editable Input");

            var r1 = sheet.CreateRow(1);
            r1.CreateCell(0).SetCellValue("${label}");
            r1.CreateCell(1).SetCellValue("${inputVal}");

            SetComment(sheet, 0, 0, "jx:area(lastCell=\"B2\")");
            SetComment(sheet, 1, 1, "jx:lock(locked=\"false\" hidden=\"true\" lastCell=\"B2\")");

            using var templateStream = SaveToStream(templateWb);
            var validation = JxlsTemplateValidator.Validate(templateStream);
            Assert.True(validation.IsValid, string.Join("; ", validation.Issues));
            templateStream.Position = 0;

            using var output = new MemoryStream();
            JxlsNpoiTemplateFillerBuilder.NewInstance()
                .WithTemplate(templateStream)
                .WithSheetProtection("secret-pw")
                .BuildAndFill(new Dictionary<string, object?> { ["label"] = "Budget", ["inputVal"] = 5000 }, new JxlsOutputStream(output));

            using var outWb = new XSSFWorkbook(new MemoryStream(output.ToArray()));
            var outSheet = outWb.GetSheet("Form");
            Assert.True(outSheet.Protect);
            Assert.True(outSheet.GetRow(1).GetCell(0).CellStyle.IsLocked);
            Assert.False(outSheet.GetRow(1).GetCell(1).CellStyle.IsLocked);
            Assert.True(outSheet.GetRow(1).GetCell(1).CellStyle.IsHidden);
        }

        // TC36: XML-DSig Digital Signature end-to-end sign & verify
        [Fact]
        public void TC36_DigitalSignature_SignsAndVerifiesWorkbookEndToEnd()
        {
            using var cert = CreateSelfSignedCert("CN=JxlsNet-Finance-Dept");
            using var templateWb = new XSSFWorkbook();
            var sheet = templateWb.CreateSheet("Invoice");
            sheet.CreateRow(0).CreateCell(0).SetCellValue("${title}");
            SetComment(sheet, 0, 0, "jx:area(lastCell=\"A1\")");

            using var templateStream = SaveToStream(templateWb);
            using var output = new MemoryStream();

            JxlsNpoiTemplateFillerBuilder.NewInstance()
                .WithTemplate(templateStream)
                .WithDigitalSignature(cert)
                .BuildAndFill(new Dictionary<string, object?> { ["title"] = "Signed Invoice #2027-01" }, new JxlsOutputStream(output));

            byte[] signedBytes = output.ToArray();
            using var verifyStream = new MemoryStream(signedBytes);
            var verification = WorkbookDigitalSigner.Verify(verifyStream);

            Assert.True(verification.IsSigned);
            Assert.True(verification.IsValid, verification.FailureReason);
            Assert.Contains("JxlsNet-Finance-Dept", verification.SignerSubject);
            Assert.Equal(cert.Thumbprint, verification.SignerThumbprint);
            Assert.True(verification.SignedPartCount >= 4);

            // Signed workbook still opens cleanly in NPOI
            using var reopened = new XSSFWorkbook(new MemoryStream(signedBytes));
            Assert.Equal("Signed Invoice #2027-01", reopened.GetSheet("Invoice").GetRow(0).GetCell(0).StringCellValue);
        }

        // TC37: XML-DSig detects 1-byte tampering in signed workbook
        [Fact]
        public void TC37_DigitalSignature_DetectsTampering()
        {
            using var cert = CreateSelfSignedCert();
            using var templateWb = new XSSFWorkbook();
            var sheet = templateWb.CreateSheet("Ledger");
            sheet.CreateRow(0).CreateCell(0).SetCellValue("Amount: 1000");

            using var rawStream = SaveToStream(templateWb);
            byte[] signedBytes = WorkbookDigitalSigner.SignBytes(rawStream.ToArray(), cert);

            // Tamper with xl/worksheets/sheet1.xml inside the ZIP
            using var tamperedMs = new MemoryStream();
            tamperedMs.Write(signedBytes, 0, signedBytes.Length);
            tamperedMs.Position = 0;

            using (var zip = new ZipArchive(tamperedMs, ZipArchiveMode.Update, leaveOpen: true))
            {
                var entry = zip.GetEntry("xl/worksheets/sheet1.xml");
                Assert.NotNull(entry);
                string xml;
                using (var sr = new StreamReader(entry!.Open(), Encoding.UTF8))
                {
                    xml = sr.ReadToEnd();
                }
                entry.Delete();
                var tamperedEntry = zip.CreateEntry("xl/worksheets/sheet1.xml");
                using var sw = new StreamWriter(tamperedEntry.Open(), Encoding.UTF8);
                sw.Write(xml + " "); // 1-byte whitespace tamper
            }

            tamperedMs.Position = 0;
            var verification = WorkbookDigitalSigner.Verify(tamperedMs);
            Assert.True(verification.IsSigned);
            Assert.False(verification.IsValid);
            Assert.Contains("Tampering detected", verification.FailureReason, StringComparison.OrdinalIgnoreCase);
        }

        // TC38: MacroPolicy.Reject blocks .xlsm templates containing vbaProject.bin
        [Fact]
        public void TC38_MacroPolicy_Reject_BlocksMacroWorkbook()
        {
            using var wb = new XSSFWorkbook();
            var sheet = wb.CreateSheet("MacroSheet");
            sheet.CreateRow(0).CreateCell(0).SetCellValue("${msg}");
            SetComment(sheet, 0, 0, "jx:area(lastCell=\"A1\")");

            using var rawStream = SaveToStream(wb);
            using var xlsmStream = InjectFakeVbaMacro(rawStream);

            Assert.True(WorkbookMacroHelper.ContainsMacros(xlsmStream));

            using var output = new MemoryStream();
            var ex = Assert.Throws<JxlsException>(() =>
                JxlsNpoiTemplateFillerBuilder.NewInstance()
                    .WithTemplate(xlsmStream)
                    .WithMacroPolicy(MacroPolicy.Reject)
                    .BuildAndFill(new Dictionary<string, object?> { ["msg"] = "Blocked" }, new JxlsOutputStream(output)));

            Assert.Contains("VBA macros", ex.Message, StringComparison.OrdinalIgnoreCase);
        }

        // TC39: MacroPolicy.Strip removes vbaProject.bin and outputs clean .xlsx
        [Fact]
        public void TC39_MacroPolicy_Strip_RemovesVbaProjectAndProducesCleanXlsx()
        {
            using var wb = new XSSFWorkbook();
            var sheet = wb.CreateSheet("MacroSheet");
            sheet.CreateRow(0).CreateCell(0).SetCellValue("${msg}");
            SetComment(sheet, 0, 0, "jx:area(lastCell=\"A1\")");

            using var rawStream = SaveToStream(wb);
            using var xlsmStream = InjectFakeVbaMacro(rawStream);

            using var output = new MemoryStream();
            JxlsNpoiTemplateFillerBuilder.NewInstance()
                .WithTemplate(xlsmStream)
                .WithMacroPolicy(MacroPolicy.Strip)
                .BuildAndFill(new Dictionary<string, object?> { ["msg"] = "Cleaned!" }, new JxlsOutputStream(output));

            using var outStream = new MemoryStream(output.ToArray());
            Assert.False(WorkbookMacroHelper.ContainsMacros(outStream));
            outStream.Position = 0;
            using var outWb = new XSSFWorkbook(outStream);
            Assert.Equal("Cleaned!", outWb.GetSheet("MacroSheet").GetRow(0).GetCell(0).StringCellValue);
        }

        // TC40: MacroPolicy.Preserve loads workbook without error
        [Fact]
        public void TC40_MacroPolicy_Preserve_AllowsMacroWorkbook()
        {
            using var wb = new XSSFWorkbook();
            var sheet = wb.CreateSheet("MacroSheet");
            sheet.CreateRow(0).CreateCell(0).SetCellValue("${msg}");
            SetComment(sheet, 0, 0, "jx:area(lastCell=\"A1\")");

            using var rawStream = SaveToStream(wb);
            using var xlsmStream = InjectFakeVbaMacro(rawStream);

            using var output = new MemoryStream();
            JxlsNpoiTemplateFillerBuilder.NewInstance()
                .WithTemplate(xlsmStream)
                .WithMacroPolicy(MacroPolicy.Preserve)
                .BuildAndFill(new Dictionary<string, object?> { ["msg"] = "Allowed" }, new JxlsOutputStream(output));

            using var outWb = new XSSFWorkbook(new MemoryStream(output.ToArray()));
            Assert.Equal("Allowed", outWb.GetSheet("MacroSheet").GetRow(0).GetCell(0).StringCellValue);
        }

        // TC41: WithWorkbookProtection locks structure, windows, and sets password hash
        [Fact]
        public void TC41_WithWorkbookProtection_LocksStructureWindowsAndSetsPasswordHash()
        {
            using var wb = new XSSFWorkbook();
            var sheet = wb.CreateSheet("Main");
            sheet.CreateRow(0).CreateCell(0).SetCellValue("${msg}");
            SetComment(sheet, 0, 0, "jx:area(lastCell=\"A1\")");

            using var templateStream = SaveToStream(wb);
            using var output = new MemoryStream();

            JxlsNpoiTemplateFillerBuilder.NewInstance()
                .WithTemplate(templateStream)
                .WithWorkbookProtection("corp-lock-2027", lockStructure: true, lockWindows: true)
                .BuildAndFill(new Dictionary<string, object?> { ["msg"] = "Locked Structure" }, new JxlsOutputStream(output));

            using var outWb = new XSSFWorkbook(new MemoryStream(output.ToArray()));
            Assert.True(outWb.IsStructureLocked());
            Assert.True(outWb.IsWindowsLocked());
            var prot = outWb.GetCTWorkbook().workbookProtection;
            Assert.NotNull(prot);
            Assert.NotNull(prot.workbookPassword);
            Assert.Equal(2, prot.workbookPassword.Length);
        }

        // TC42: PDF v3 Metadata (CoreProperties fallback + options) & Multi-Sheet Bookmarks/Outlines
        [Fact]
        public void TC42_PdfV3_EmitsMetadataAndMultiSheetBookmarks()
        {
            using var wb = new XSSFWorkbook();
            var core = wb.GetProperties().CoreProperties;
            core.Title = "Q4 Executive Financial Report";
            core.Creator = "Jxls.Net Engine";
            core.Subject = "Quarterly Results";

            var s1 = wb.CreateSheet("Executive Summary");
            s1.CreateRow(0).CreateCell(0).SetCellValue("Summary Overview");

            var s2 = wb.CreateSheet("Revenue Breakdown");
            s2.CreateRow(0).CreateCell(0).SetCellValue("Revenue Table");

            byte[] pdfBytes = NpoiPdfExporter.ExportToBytes(wb, new PdfExportOptions
            {
                CompressStreams = false,
                IncludeBookmarks = true,
                Keywords = "finance,q4,jxls"
            });

            string pdfText = Encoding.ASCII.GetString(pdfBytes);
            Assert.StartsWith("%PDF-1.4", pdfText);
            Assert.Contains("/Info ", pdfText);
            Assert.Contains("/Title (Q4 Executive Financial Report)", pdfText);
            Assert.Contains("/Author (Jxls.Net Engine)", pdfText);
            Assert.Contains("/Subject (Quarterly Results)", pdfText);
            Assert.Contains("/Keywords (finance,q4,jxls)", pdfText);
            Assert.Contains("/Type /Outlines", pdfText);
            Assert.Contains("/PageMode /UseOutlines", pdfText);
            Assert.Contains("/Title (Executive Summary)", pdfText);
            Assert.Contains("/Title (Revenue Breakdown)", pdfText);
        }

        // TC43: PDF v3 Vector Sparklines (line + column) & Auto-Calc formula evaluation
        [Fact]
        public void TC43_PdfV3_RendersVectorSparklinesAndEvaluatesFormulas()
        {
            using var templateWb = new XSSFWorkbook();
            var sheet = templateWb.CreateSheet("KPIs");
            var r0 = sheet.CreateRow(0);
            r0.CreateCell(0).SetCellValue("Metric");
            r0.CreateCell(1).SetCellValue("M1");
            r0.CreateCell(2).SetCellValue("M2");
            r0.CreateCell(3).SetCellValue("M3");
            r0.CreateCell(4).SetCellValue("Total");
            r0.CreateCell(5).SetCellValue("Trend");

            var r1 = sheet.CreateRow(1);
            r1.CreateCell(0).SetCellValue("Sales");
            r1.CreateCell(1).SetCellValue(10);
            r1.CreateCell(2).SetCellValue(30);
            r1.CreateCell(3).SetCellValue(20);
            r1.CreateCell(4).SetCellFormula("SUM(B2:D2)");
            r1.CreateCell(5).SetCellValue("");

            var r2 = sheet.CreateRow(2);
            r2.CreateCell(0).SetCellValue("Profit");
            r2.CreateCell(1).SetCellValue(-5);
            r2.CreateCell(2).SetCellValue(15);
            r2.CreateCell(3).SetCellValue(25);
            r2.CreateCell(4).SetCellFormula("SUM(B3:D3)");
            r2.CreateCell(5).SetCellValue("");

            SetComment(sheet, 0, 0, "jx:area(lastCell=\"F3\")");
            SetComment(sheet, 1, 5, "jx:sparkline(dataRange=\"B2:D2\" type=\"line\" color=\"#1F4E79\" lastCell=\"F2\")");
            SetComment(sheet, 2, 5, "jx:sparkline(dataRange=\"B3:D3\" type=\"column\" color=\"#2E7D32\" negativeColor=\"#C62828\" lastCell=\"F3\")");

            using var templateStream = SaveToStream(templateWb);
            using var xlsxOut = new MemoryStream();
            JxlsNpoiTemplateFillerBuilder.NewInstance()
                .WithTemplate(templateStream)
                .BuildAndFill(new Dictionary<string, object?>(), new JxlsOutputStream(xlsxOut));

            using var filledWb = new XSSFWorkbook(new MemoryStream(xlsxOut.ToArray()));
            byte[] pdfBytes = NpoiPdfExporter.ExportToBytes(filledWb, new PdfExportOptions
            {
                CompressStreams = false,
                AutoDiscoverSystemUnicodeFont = false,
                EvaluateFormulas = true,
                IncludeSparklines = true
            });

            string pdfText = Encoding.ASCII.GetString(pdfBytes);
            // Auto-calc evaluated SUM(10,30,20)=60 and SUM(-5,15,25)=35
            Assert.Contains("(60)", pdfText);
            Assert.Contains("(35)", pdfText);
            // Line sparkline uses polyline stroke (1 J 1 j) and column sparkline uses filled bars (re f)
            Assert.Contains("0.9 w 1 J 1 j", pdfText);
            Assert.Contains("re f Q", pdfText);
        }
    }
}
