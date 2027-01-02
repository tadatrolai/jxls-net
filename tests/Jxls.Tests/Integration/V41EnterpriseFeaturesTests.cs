using System;
using System.Collections.Generic;
using System.IO;
using System.Text;
using Jxls.Builder;
using Jxls.Common;
using Jxls.Npoi.Barcodes;
using Jxls.Npoi.Pdf;
using Jxls.Transform.Npoi;
using Jxls.Validation.Npoi;
using NPOI.OpenXmlFormats.Spreadsheet;
using NPOI.SS.UserModel;
using NPOI.SS.Util;
using NPOI.XSSF.UserModel;
using Xunit;

namespace Jxls.Tests.Integration
{
    public class V41EnterpriseFeaturesTests
    {
        public sealed class InvoiceLine
        {
            public string Description { get; set; } = string.Empty;
            public decimal Amount { get; set; }
            public bool Overdue { get; set; }
            public bool IsTotal { get; set; }
        }

        // TC-01: PDF v2 Unicode / Vietnamese TrueType Font Embedding
        [Fact]
        public void PdfV2_UnicodeVietnamese_EmbedsType0TrueTypeFont()
        {
            using var template = BuildSimpleTemplate(
                header: "Báo cáo Tài chính — Tổng cộng",
                itemExpr: "${item.Description}");

            var data = new Dictionary<string, object?>
            {
                ["items"] = new List<InvoiceLine>
                {
                    new() { Description = "Nguyễn Văn Ánh — Đã thanh toán", Amount = 1500000m },
                    new() { Description = "Trần Thị Hương — Chờ duyệt (日本語)", Amount = 2500000m }
                }
            };

            byte[] pdfBytes = JxlsNpoiTemplateFillerBuilder.NewInstance()
                .WithTemplate(template)
                .BuildAndFillToPdf(data, new PdfExportOptions
                {
                    AutoDiscoverSystemUnicodeFont = true,
                    CompressStreams = false
                });

            string pdfAscii = Encoding.ASCII.GetString(pdfBytes);
            Assert.StartsWith("%PDF-1.4", pdfAscii);
            Assert.Contains("%%EOF", pdfAscii);
            // Windows/Linux CI with standard system fonts should embed Type0 CIDFontType2 + ToUnicode CMap
            if (File.Exists(@"C:\Windows\Fonts\arial.ttf") ||
                File.Exists("/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf") ||
                File.Exists("/usr/share/fonts/truetype/liberation/LiberationSans-Regular.ttf"))
            {
                Assert.Contains("/Subtype /Type0", pdfAscii);
                Assert.Contains("/Subtype /CIDFontType2", pdfAscii);
                Assert.Contains("/ToUnicode", pdfAscii);
                Assert.Contains("/FontFile2", pdfAscii);
            }
        }

        // TC-02: PDF v2 Embedded Images (PNG / QR Code) + Watermark + Print Header/Footer
        [Fact]
        public void PdfV2_EmbeddedQrImage_Watermark_AndHeaderFooter_RendersValidXObject()
        {
            using var template = new MemoryStream();
            using (var wb = new XSSFWorkbook())
            {
                var sheet = wb.CreateSheet("Invoice");
                sheet.Header.Left = "ACME Corp";
                sheet.Header.Right = "Page &P of &N";
                sheet.Footer.Center = "Confidential";

                var r0 = sheet.CreateRow(0);
                r0.CreateCell(0).SetCellValue("Invoice QR");
                SetComment(sheet, r0.GetCell(0), "jx:area(lastCell=\"B3\")");

                var r1 = sheet.CreateRow(1);
                var qrCell = r1.CreateCell(0);
                qrCell.SetCellValue("");
                SetComment(sheet, qrCell, "jx:qr(value=\"qrUrl\" lastCell=\"B3\")");

                wb.Write(template, leaveOpen: true);
            }
            template.Position = 0;

            var data = new Dictionary<string, object?>
            {
                ["qrUrl"] = "https://github.com/tadatrolai/jxls-net"
            };

            byte[] pdfBytes = JxlsNpoiTemplateFillerBuilder.NewInstance()
                .WithTemplate(template)
                .WithQrCode()
                .BuildAndFillToPdf(data, new PdfExportOptions
                {
                    IncludeImages = true,
                    IncludeHeaderFooter = true,
                    WatermarkText = "DRAFT COPY",
                    CompressStreams = false
                });

            string pdfAscii = Encoding.ASCII.GetString(pdfBytes);
            Assert.StartsWith("%PDF-1.4", pdfAscii);
            Assert.Contains("/Type /XObject /Subtype /Image", pdfAscii);
            Assert.Contains("/Im1", pdfAscii);
            Assert.Contains("%%EOF", pdfAscii);
        }

        // TC-03: Workbook Encryption Round-Trip & Wrong Password Security
        [Fact]
        public void WorkbookEncryption_RoundTrip_EncryptsAndDecryptsWithoutPasswordLeak()
        {
            const string secretPassword = "P@ssw0rd!2027";
            using var template = BuildSimpleTemplate("Payroll", "${item.Description}");

            var data = new Dictionary<string, object?>
            {
                ["items"] = new List<InvoiceLine>
                {
                    new() { Description = "Alice Confidential", Amount = 5000m },
                    new() { Description = "Bob Confidential", Amount = 6200m }
                }
            };

            using var encryptedOutput = new MemoryStream();
            JxlsNpoiTemplateFillerBuilder.NewInstance()
                .WithTemplate(template)
                .WithEncryption(secretPassword)
                .BuildAndFill(data, new JxlsOutputStream(encryptedOutput));

            byte[] bytes = encryptedOutput.ToArray();
            // OLE2 / POIFS magic header for encrypted OOXML
            Assert.True(bytes.Length > 512);
            Assert.Equal(0xD0, bytes[0]);
            Assert.Equal(0xCF, bytes[1]);
            Assert.Equal(0x11, bytes[2]);
            Assert.Equal(0xE0, bytes[3]);

            // Wrong password must fail without leaking password in exception message
            using var wrongMs = new MemoryStream(bytes);
            var ex = Assert.Throws<JxlsException>(() => WorkbookEncryptionHelper.OpenWorkbook(wrongMs, "WrongPassword"));
            Assert.DoesNotContain(secretPassword, ex.Message);
            Assert.DoesNotContain("WrongPassword", ex.Message);

            // Correct password opens cleanly and preserves filled data
            using var okMs = new MemoryStream(bytes);
            using var decryptedWb = WorkbookEncryptionHelper.OpenWorkbook(okMs, secretPassword);
            var sheet = decryptedWb.GetSheetAt(0);
            Assert.Equal("Alice Confidential", sheet.GetRow(1).GetCell(0).StringCellValue);
            Assert.Equal("Bob Confidential", sheet.GetRow(2).GetCell(0).StringCellValue);

            // Using encrypted workbook as a password-protected template via WithTemplatePassword
            using var encryptedTemplateMs = new MemoryStream();
            using (var rawTpl = BuildSimpleTemplate("Header", "${item.Description}"))
            using (var rawWb = WorkbookFactory.Create(rawTpl))
            {
                WorkbookEncryptionHelper.WriteEncrypted(rawWb, encryptedTemplateMs, secretPassword);
            }
            encryptedTemplateMs.Position = 0;

            using var refilledOutput = new MemoryStream();
            JxlsNpoiTemplateFillerBuilder.NewInstance()
                .WithTemplate(encryptedTemplateMs)
                .WithTemplatePassword(secretPassword)
                .BuildAndFill(data, new JxlsOutputStream(refilledOutput));

            using var refilledMs = new MemoryStream(refilledOutput.ToArray());
            using var refilledWb = WorkbookFactory.Create(refilledMs);
            Assert.Equal("Alice Confidential", refilledWb.GetSheetAt(0).GetRow(1).GetCell(0).StringCellValue);
        }

        // TC-04: Workbook Encryption combined with SXSSF Streaming
        [Fact]
        public void WorkbookEncryption_WithSxssfStreaming_WritesValidEncryptedWorkbook()
        {
            const string password = "StreamSecret#99";
            using var template = BuildSimpleTemplate("StreamReport", "${item.Description}");

            var items = new List<InvoiceLine>(500);
            for (int i = 0; i < 500; i++)
            {
                items.Add(new InvoiceLine { Description = $"Row-{i + 1}", Amount = i * 10m });
            }

            using var encryptedOutput = new MemoryStream();
            JxlsNpoiTemplateFillerBuilder.NewInstance()
                .WithTemplate(template)
                .WithStreaming(JxlsStreaming.StreamingOn)
                .WithEncryption(password)
                .BuildAndFill(new Dictionary<string, object?> { ["items"] = items }, new JxlsOutputStream(encryptedOutput));

            using var encMs = new MemoryStream(encryptedOutput.ToArray());
            using var wb = WorkbookEncryptionHelper.OpenWorkbook(encMs, password);
            var sheet = wb.GetSheetAt(0);
            Assert.Equal("Row-1", sheet.GetRow(1).GetCell(0).StringCellValue);
            Assert.Equal("Row-500", sheet.GetRow(500).GetCell(0).StringCellValue);
        }

        // TC-05: Excel Table (ListObject / XSSFTable) Auto-Expansion with AutoFilter
        [Fact]
        public void ExcelTable_AutoExpansion_ResizesTableAndAutoFilterRanges()
        {
            using var template = BuildTableTemplate();
            var items = new List<InvoiceLine>();
            for (int i = 1; i <= 15; i++)
            {
                items.Add(new InvoiceLine { Description = $"Item {i}", Amount = i * 100m });
            }

            using var output = new MemoryStream();
            JxlsNpoiTemplateFillerBuilder.NewInstance()
                .WithTemplate(template)
                .BuildAndFill(new Dictionary<string, object?> { ["items"] = items }, new JxlsOutputStream(output));

            using var outMs = new MemoryStream(output.ToArray());
            using var wb = new XSSFWorkbook(outMs);
            var sheet = (XSSFSheet)wb.GetSheetAt(0);
            var tables = sheet.GetTables();
            Assert.Single(tables);
            var ctTable = tables[0].GetCTTable();
            Assert.Equal("A1:B16", ctTable.@ref);
            Assert.NotNull(ctTable.autoFilter);
            Assert.Equal("A1:B16", ctTable.autoFilter.@ref);
        }

        // TC-06: Excel Table Auto-Expansion with Empty Collection keeps valid >= 1 data row
        [Fact]
        public void ExcelTable_AutoExpansion_EmptyCollection_PreservesMinimumDataRow()
        {
            using var template = BuildTableTemplate();
            using var output = new MemoryStream();
            JxlsNpoiTemplateFillerBuilder.NewInstance()
                .WithTemplate(template)
                .BuildAndFill(new Dictionary<string, object?> { ["items"] = new List<InvoiceLine>() }, new JxlsOutputStream(output));

            using var outMs = new MemoryStream(output.ToArray());
            using var wb = new XSSFWorkbook(outMs);
            var sheet = (XSSFSheet)wb.GetSheetAt(0);
            var tables = sheet.GetTables();
            Assert.Single(tables);
            var range = CellRangeAddress.ValueOf(tables[0].GetCTTable().@ref);
            Assert.True(range.LastRow >= 1, "OOXML Table must retain at least 1 data row below header.");
        }

        // TC-07: Dynamic Styling (jx:style) with Style Caching
        [Fact]
        public void StyleCommand_DynamicConditionalStyling_AppliesColorsAndCachesStyles()
        {
            using var template = new MemoryStream();
            using (var wb = new XSSFWorkbook())
            {
                var sheet = wb.CreateSheet("Invoices");
                var r0 = sheet.CreateRow(0);
                r0.CreateCell(0).SetCellValue("Description");
                r0.CreateCell(1).SetCellValue("Amount");
                SetComment(sheet, r0.GetCell(0), "jx:area(lastCell=\"B2\")");

                var r1 = sheet.CreateRow(1);
                r1.CreateCell(0).SetCellValue("${item.Description}");
                r1.CreateCell(1).SetCellValue("${item.Amount}");
                SetComment(
                    sheet,
                    r1.GetCell(0),
                    "jx:each(items=\"items\" var=\"item\" lastCell=\"B2\")\n" +
                    "jx:style(bg=\"item.Overdue ? '#FFEBEE' : '#E8F5E9'\" fontColor=\"item.Overdue ? '#C62828' : '#2E7D32'\" bold=\"item.IsTotal\" lastCell=\"B2\")");

                wb.Write(template, leaveOpen: true);
            }
            template.Position = 0;

            // Verify JxlsTemplateValidator recognizes built-in jx:style command
            var validation = JxlsTemplateValidator.Validate(template);
            Assert.True(validation.IsValid, validation.ToString());
            template.Position = 0;

            var items = new List<InvoiceLine>();
            for (int i = 0; i < 60; i++)
            {
                items.Add(new InvoiceLine
                {
                    Description = $"Line {i + 1}",
                    Amount = (i + 1) * 10m,
                    Overdue = i % 2 == 0,
                    IsTotal = i == 59
                });
            }

            using var output = new MemoryStream();
            JxlsNpoiTemplateFillerBuilder.NewInstance()
                .WithTemplate(template)
                .BuildAndFill(new Dictionary<string, object?> { ["items"] = items }, new JxlsOutputStream(output));

            using var outMs = new MemoryStream(output.ToArray());
            using var outWb = new XSSFWorkbook(outMs);
            var outSheet = outWb.GetSheetAt(0);

            // Row 1 (index 0, Overdue=true) -> #FFEBEE bg, #C62828 font
            var overdueStyle = (XSSFCellStyle)outSheet.GetRow(1).GetCell(0).CellStyle;
            Assert.Equal(FillPattern.SolidForeground, overdueStyle.FillPattern);
            Assert.Equal(new byte[] { 0xFF, 0xEB, 0xEE }, overdueStyle.FillForegroundXSSFColor.RGB);
            var overdueFont = (XSSFFont)outWb.GetFontAt(overdueStyle.FontIndex);
            Assert.False(overdueFont.IsBold);

            // Row 60 (index 59, IsTotal=true) -> Bold font
            var totalStyle = (XSSFCellStyle)outSheet.GetRow(60).GetCell(0).CellStyle;
            var totalFont = (XSSFFont)outWb.GetFontAt(totalStyle.FontIndex);
            Assert.True(totalFont.IsBold);

            // Style cache must prevent creating 120 duplicate styles for 60 rows
            Assert.True(outWb.NumCellStyles < 25, $"Expected cached styles < 25, got {outWb.NumCellStyles}");
        }

        // TC-08: Pure-Managed AutoFitColumns (zero System.Drawing)
        [Fact]
        public void AutoFitColumns_PureManaged_SizesAndClampsColumnsProportionally()
        {
            using var template = BuildSimpleTemplate("Name", "${item.Description}");
            var data = new Dictionary<string, object?>
            {
                ["items"] = new List<InvoiceLine>
                {
                    new() { Description = "OK", Amount = 1m },
                    new() { Description = "Nguyễn Văn Ánh — Báo cáo doanh thu quý IV", Amount = 99999999.99m },
                    new() { Description = new string('W', 120), Amount = 10m }
                }
            };

            using var output = new MemoryStream();
            JxlsNpoiTemplateFillerBuilder.NewInstance()
                .WithTemplate(template)
                .WithAutoFitColumns(minWidthChars: 10, maxWidthChars: 45, paddingChars: 2)
                .BuildAndFill(data, new JxlsOutputStream(output));

            using var outMs = new MemoryStream(output.ToArray());
            using var wb = new XSSFWorkbook(outMs);
            var sheet = wb.GetSheetAt(0);

            // Column 0 has a 120-char 'W' string -> must be clamped to maxWidthChars (45 * 256 = 11520)
            Assert.Equal(45 * 256, sheet.GetColumnWidth(0));
            // Column 1 has numeric amounts -> must be >= minWidthChars (10 * 256 = 2560) and <= 45 * 256
            double col1W = sheet.GetColumnWidth(1);
            Assert.InRange(col1W, 10 * 256, 45 * 256);
        }

        private static MemoryStream BuildSimpleTemplate(string header, string itemExpr)
        {
            var ms = new MemoryStream();
            using (var wb = new XSSFWorkbook())
            {
                var sheet = wb.CreateSheet("Report");
                var r0 = sheet.CreateRow(0);
                r0.CreateCell(0).SetCellValue(header);
                r0.CreateCell(1).SetCellValue("Amount");
                SetComment(sheet, r0.GetCell(0), "jx:area(lastCell=\"B2\")");

                var r1 = sheet.CreateRow(1);
                r1.CreateCell(0).SetCellValue(itemExpr);
                r1.CreateCell(1).SetCellValue("${item.Amount}");
                SetComment(sheet, r1.GetCell(0), "jx:each(items=\"items\" var=\"item\" lastCell=\"B2\")");

                wb.Write(ms, leaveOpen: true);
            }
            ms.Position = 0;
            return ms;
        }

        private static MemoryStream BuildTableTemplate()
        {
            var ms = new MemoryStream();
            using (var wb = new XSSFWorkbook())
            {
                var sheet = (XSSFSheet)wb.CreateSheet("Orders");
                var r0 = sheet.CreateRow(0);
                r0.CreateCell(0).SetCellValue("Description");
                r0.CreateCell(1).SetCellValue("Amount");
                SetComment(sheet, r0.GetCell(0), "jx:area(lastCell=\"B2\")");

                var r1 = sheet.CreateRow(1);
                r1.CreateCell(0).SetCellValue("${item.Description}");
                r1.CreateCell(1).SetCellValue("${item.Amount}");
                SetComment(sheet, r1.GetCell(0), "jx:each(items=\"items\" var=\"item\" lastCell=\"B2\")");

                var table = sheet.CreateTable();
                var ctTable = table.GetCTTable();
                ctTable.id = 1;
                ctTable.name = "OrdersTable";
                ctTable.displayName = "OrdersTable";
                ctTable.@ref = "A1:B2";
                ctTable.autoFilter = new CT_AutoFilter { @ref = "A1:B2" };
                ctTable.tableColumns = new CT_TableColumns { count = 2 };
                ctTable.tableColumns.tableColumn.Add(new CT_TableColumn { id = 1, name = "Description" });
                ctTable.tableColumns.tableColumn.Add(new CT_TableColumn { id = 2, name = "Amount" });
                table.UpdateReferences();

                wb.Write(ms, leaveOpen: true);
            }
            ms.Position = 0;
            return ms;
        }

        private static void SetComment(ISheet sheet, ICell cell, string text)
        {
            var factory = sheet.Workbook.GetCreationHelper();
            var drawing = sheet.CreateDrawingPatriarch();
            var anchor = factory.CreateClientAnchor();
            anchor.Col1 = cell.ColumnIndex;
            anchor.Col2 = cell.ColumnIndex + 3;
            anchor.Row1 = cell.RowIndex;
            anchor.Row2 = cell.RowIndex + 2;
            var comment = drawing.CreateCellComment(anchor);
            comment.String = factory.CreateRichTextString(text);
            cell.CellComment = comment;
        }
    }
}
