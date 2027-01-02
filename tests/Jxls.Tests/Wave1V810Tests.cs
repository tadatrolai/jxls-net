using System;
using System.Collections.Generic;
using System.IO;
using System.Security;
using System.Text;
using Jxls.Builder;
using Jxls.Npoi.Export;
using Jxls.Npoi.Pdf;
using Jxls.Npoi.Reader.Validation;
using Jxls.Npoi.Template;
using Jxls.Transform.Npoi;
using NPOI.SS.UserModel;
using NPOI.SS.Util;
using NPOI.XSSF.UserModel;
using Xunit;

namespace Jxls.Tests
{
    public class Wave1V810Tests
    {
        private sealed record SalesRow(int Id, string Region, decimal Amount, DateTime OrderDate, bool Paid);

        // TC-01: Zero-DOM Forward-Only Streaming Writer (50k+ / 100k rows)
        [Fact]
        public void StreamingWriter_100kRows_ValidXlsx()
        {
            using var ms = new MemoryStream();
            var options = new StreamingWriteOptions
            {
                IncludeHeaderRow = true,
                FreezeHeaderRow = true,
                EnableAutoFilter = true,
                PreventFormulaInjection = true
            };

            long written;
            using (var writer = new JxlsStreamingWriter(ms, options, leaveOpen: true))
            {
                static IEnumerable<object?[]> GenerateRows()
                {
                    var baseDate = new DateTime(2027, 1, 1);
                    yield return new object?[] { 1, "=CMD|' /C calc'!A0", 1234.56m, baseDate, new StreamingFormula("C2*1.1") };
                    for (int i = 2; i <= 100_000; i++)
                    {
                        yield return new object?[] { i, "APAC-" + (i % 10), (decimal)(i * 1.25), baseDate.AddDays(i % 365), true };
                    }
                }

                written = writer.WriteSheet("Sales", new[] { "Id", "Region", "Amount", "OrderDate", "Extra" }, GenerateRows());
            }

            Assert.Equal(100_000, written);
            Assert.True(ms.Length > 100_000);

            // Re-open with NPOI XSSFWorkbook on a smaller sample to verify full OOXML validity + formula injection guard
            using var sampleMs = new MemoryStream();
            using (var w = new JxlsStreamingWriter(sampleMs, options, leaveOpen: true))
            {
                w.WriteSheet("Poco", new[]
                {
                    new SalesRow(1, "=HYPERLINK(\"http://evil\")", 99.5m, new DateTime(2027, 1, 2), true),
                    new SalesRow(2, "EMEA", 250.0m, new DateTime(2027, 1, 3), false)
                });
            }

            sampleMs.Position = 0;
            using var wb = new XSSFWorkbook(sampleMs);
            var sheet = wb.GetSheet("Poco");
            Assert.NotNull(sheet);
            Assert.Equal("Id", sheet.GetRow(0).GetCell(0).StringCellValue);
            Assert.Equal("'=HYPERLINK(\"http://evil\")", sheet.GetRow(1).GetCell(1).StringCellValue);
            Assert.Equal(99.5, sheet.GetRow(1).GetCell(2).NumericCellValue, 2);
            Assert.True(sheet.GetRow(1).GetCell(4).BooleanCellValue);
            Assert.Equal("EMEA", sheet.GetRow(2).GetCell(1).StringCellValue);
        }

        // TC-02: Pure-Managed TrueType Font Subsetting in Jxls.Npoi.Pdf
        [Fact]
        public void PdfFontSubsetting_ShrinksUnicodePdf()
        {
            using var wb = new XSSFWorkbook();
            var sheet = wb.CreateSheet("Vietnamese");
            var row0 = sheet.CreateRow(0);
            row0.CreateCell(0).SetCellValue("Báo cáo tài chính Quý IV — Công ty Cổ phần ABC");
            var row1 = sheet.CreateRow(1);
            row1.CreateCell(0).SetCellValue("Tổng doanh thu: 12,500,000,000 VND (Đã kiểm toán)");

            byte[] fullPdf = NpoiPdfExporter.ExportToBytes(wb, new PdfExportOptions
            {
                EnableFontSubsetting = false,
                AutoDiscoverSystemUnicodeFont = true
            });

            byte[] subsetPdf = NpoiPdfExporter.ExportToBytes(wb, new PdfExportOptions
            {
                EnableFontSubsetting = true,
                AutoDiscoverSystemUnicodeFont = true
            });

            string subsetHeader = Encoding.ASCII.GetString(subsetPdf, 0, Math.Min(16, subsetPdf.Length));
            Assert.StartsWith("%PDF-1.", subsetHeader);

            string subsetText = Encoding.ASCII.GetString(subsetPdf);
            // If a system Unicode TTF was discovered (Windows/Linux/macOS), subsetting must shrink the PDF by >= 50%
            if (subsetText.Contains("/CIDFontType2"))
            {
                Assert.Contains("/ToUnicode", subsetText);
                Assert.True(
                    subsetPdf.Length < fullPdf.Length * 0.50,
                    $"Expected subsetted PDF ({subsetPdf.Length} bytes) to be < 50% of full-TTF PDF ({fullPdf.Length} bytes).");
            }
        }

        // TC-03: Pure-Managed Auto-Fit Column Width & Row Height Metrics Engine
        [Fact]
        public void AutoFitEngine_CalculatesWidthAndHeight()
        {
            using var wb = new XSSFWorkbook();
            var sheet = wb.CreateSheet("Metrics");

            var boldFont = wb.CreateFont();
            boldFont.IsBold = true;
            boldFont.FontHeightInPoints = 14;
            var boldStyle = wb.CreateCellStyle();
            boldStyle.SetFont(boldFont);

            var wrapStyle = wb.CreateCellStyle();
            wrapStyle.WrapText = true;

            var r0 = sheet.CreateRow(0);
            var c0 = r0.CreateCell(0);
            c0.SetCellValue("Tiêu đề báo cáo tài chính rất dài bằng tiếng Việt có dấu");
            c0.CellStyle = boldStyle;

            var c1 = r0.CreateCell(1);
            c1.SetCellValue("Short");

            var r1 = sheet.CreateRow(1);
            r1.HeightInPoints = 15f;
            var cWrap = r1.CreateCell(1);
            cWrap.SetCellValue("Line 1\nLine 2\nLine 3\nLine 4");
            cWrap.CellStyle = wrapStyle;

            double beforeWidthCol0 = sheet.GetColumnWidth(0);
            PureManagedAutoFitEngine.AutoFitSheet(sheet);

            double afterWidthCol0 = sheet.GetColumnWidth(0);
            double afterWidthCol1 = sheet.GetColumnWidth(1);

            Assert.True(afterWidthCol0 > beforeWidthCol0, $"Expected col 0 width to grow (before={beforeWidthCol0}, after={afterWidthCol0}).");
            Assert.True(afterWidthCol0 > afterWidthCol1, "Long bold Vietnamese column must be wider than short column.");
            Assert.True(r1.HeightInPoints > 45f, $"Expected wrapped 4-line row height > 45pt, got {r1.HeightInPoints}.");
        }

        // TC-04: Smart Sub-Templates (jx:include) + CWE-22 Path Traversal Guard
        [Fact]
        public void IncludeCommand_ComposesAndBlocksTraversal()
        {
            // 1. Build reusable header sub-template in memory
            byte[] headerBytes;
            using (var headerWb = new XSSFWorkbook())
            {
                var hs = headerWb.CreateSheet("Header");
                var titleStyle = headerWb.CreateCellStyle();
                var titleFont = headerWb.CreateFont();
                titleFont.IsBold = true;
                titleStyle.SetFont(titleFont);

                var hr0 = hs.CreateRow(0);
                var hc0 = hr0.CreateCell(0);
                hc0.SetCellValue("${companyName} — Monthly Statement");
                hc0.CellStyle = titleStyle;
                hs.AddMergedRegion(new CellRangeAddress(0, 0, 0, 2));

                var hr1 = hs.CreateRow(1);
                hr1.CreateCell(0).SetCellValue("Period:");
                hr1.CreateCell(1).SetCellValue("${period}");

                using var hms = new MemoryStream();
                headerWb.Write(hms, leaveOpen: true);
                headerBytes = hms.ToArray();
            }

            // 2. Build master template using jx:include
            byte[] masterBytes;
            using (var masterWb = new XSSFWorkbook())
            {
                var ms = masterWb.CreateSheet("Report");
                var helper = masterWb.GetCreationHelper();
                var drawing = ms.CreateDrawingPatriarch();

                var r0 = ms.CreateRow(0);
                var a1 = r0.CreateCell(0);
                a1.SetCellValue("");
                AttachComment(drawing, helper, a1, "jx:area(lastCell=\"C4\")\njx:include(template=\"header.xlsx\" sheet=\"Header\" area=\"A1:C2\" lastCell=\"C2\")");

                var r3 = ms.CreateRow(3);
                r3.CreateCell(0).SetCellValue("Prepared by:");
                r3.CreateCell(1).SetCellValue("${author}");

                using var mms = new MemoryStream();
                masterWb.Write(mms, leaveOpen: true);
                masterBytes = mms.ToArray();
            }

            var resolver = new SubTemplateResolver()
                .Register("header.xlsx", headerBytes);

            using var outMs = new MemoryStream();
            using (var templateStream = new MemoryStream(masterBytes))
            {
                JxlsNpoiTemplateFillerBuilder.NewInstance()
                    .WithTemplate(templateStream)
                    .WithSubTemplateResolver(resolver)
                    .WithPureManagedAutoFit()
                    .BuildAndFill(
                        new Dictionary<string, object?>
                        {
                            ["companyName"] = "ACME Corp",
                            ["period"] = "2027-Q1",
                            ["author"] = "Jxls.Net"
                        },
                        new JxlsOutputStream(outMs));
            }

            using var readBackMs = new MemoryStream(outMs.ToArray());
            using var filledWb = new XSSFWorkbook(readBackMs);
            var reportSheet = filledWb.GetSheet("Report");
            Assert.Equal("ACME Corp — Monthly Statement", reportSheet.GetRow(0).GetCell(0).StringCellValue);
            Assert.Equal("2027-Q1", reportSheet.GetRow(1).GetCell(1).StringCellValue);
            Assert.Equal("Jxls.Net", reportSheet.GetRow(3).GetCell(1).StringCellValue);
            Assert.True(reportSheet.NumMergedRegions >= 1);

            // 3. Verify CWE-22 path traversal rejection
            Assert.Throws<SecurityException>(() => resolver.Resolve("../secret.xlsx"));
            Assert.Throws<SecurityException>(() => resolver.Resolve(@"sub\..\..\secret.xlsx"));
        }

        // TC-05: Declarative Schema Validator + Annotated Error .xlsx Export
        [Fact]
        public void SchemaValidator_DetectsErrorsAndAnnotatesXlsx()
        {
            using var inputMs = new MemoryStream();
            using (var wb = new XSSFWorkbook())
            {
                // Reference sheet for Foreign Key
                var depts = wb.CreateSheet("Departments");
                depts.CreateRow(0).CreateCell(0).SetCellValue("Id");
                depts.CreateRow(1).CreateCell(0).SetCellValue("ENG");
                depts.CreateRow(2).CreateCell(0).SetCellValue("FIN");

                // Data sheet with intentional errors
                var orders = wb.CreateSheet("Orders");
                var hdr = orders.CreateRow(0);
                hdr.CreateCell(0).SetCellValue("Code");
                hdr.CreateCell(1).SetCellValue("Email");
                hdr.CreateCell(2).SetCellValue("Amount");
                hdr.CreateCell(3).SetCellValue("DeptId");

                // Row 1: Valid
                var r1 = orders.CreateRow(1);
                r1.CreateCell(0).SetCellValue("ORD-001");
                r1.CreateCell(1).SetCellValue("alice@example.com");
                r1.CreateCell(2).SetCellValue(500.0);
                r1.CreateCell(3).SetCellValue("ENG");

                // Row 2: Duplicate Code, invalid email regex, negative Amount (out of range), invalid ForeignKey
                var r2 = orders.CreateRow(2);
                r2.CreateCell(0).SetCellValue("ORD-001");
                r2.CreateCell(1).SetCellValue("not-an-email");
                r2.CreateCell(2).SetCellValue(-10.0);
                r2.CreateCell(3).SetCellValue("UNKNOWN");

                wb.Write(inputMs, leaveOpen: true);
            }

            var contract = new ExcelSchemaContract("Orders")
                .Column("Code").Required().Unique()
                .Column("Email").Required().Regex(@"^[^@\s]+@[^@\s]+\.[^@\s]+$")
                .Column("Amount").Required().Decimal().Range(0, 100_000)
                .Column("DeptId").Required().ForeignKey("Departments", "Id")
                .Build();

            inputMs.Position = 0;
            using var annotatedMs = new MemoryStream();
            var report = JxlsSchemaValidator.ValidateAndAnnotate(inputMs, contract, annotatedMs);

            Assert.False(report.IsValid);
            Assert.Equal(2, report.RowsValidated);
            Assert.Equal(4, report.Errors.Count);
            Assert.Contains(report.Errors, e => e.Rule == "Unique" && e.CellAddress == "A3");
            Assert.Contains(report.Errors, e => e.Rule == "Regex" && e.CellAddress == "B3");
            Assert.Contains(report.Errors, e => e.Rule == "Range" && e.CellAddress == "C3");
            Assert.Contains(report.Errors, e => e.Rule == "ForeignKey" && e.CellAddress == "D3");

            // Verify annotated workbook has red fill & Excel comments on invalid cells
            annotatedMs.Position = 0;
            using var annotatedWb = new XSSFWorkbook(annotatedMs);
            var ordersSheet = annotatedWb.GetSheet("Orders");
            var badEmailCell = ordersSheet.GetRow(2).GetCell(1);
            Assert.NotNull(badEmailCell.CellComment);
            Assert.Contains("[Regex]", badEmailCell.CellComment.String.String);
            Assert.Equal(IndexedColors.Rose.Index, badEmailCell.CellStyle.FillForegroundColor);
        }

        private static void AttachComment(IDrawing<IShape> drawing, ICreationHelper helper, ICell cell, string text)
        {
            var anchor = helper.CreateClientAnchor();
            anchor.Col1 = cell.ColumnIndex;
            anchor.Col2 = cell.ColumnIndex + 3;
            anchor.Row1 = cell.RowIndex;
            anchor.Row2 = cell.RowIndex + 3;
            var comment = drawing.CreateCellComment(anchor);
            comment.String = helper.CreateRichTextString(text);
            cell.CellComment = comment;
        }
    }
}
