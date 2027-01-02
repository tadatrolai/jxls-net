using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using System.Text.Json;
using System.Text.RegularExpressions;
using Jxls.Cli;
using Jxls.Npoi.Pdf;
using Jxls.Transform.Npoi;
using Jxls.Validation.Npoi;
using NPOI.SS.UserModel;
using NPOI.SS.Util;
using NPOI.XSSF.UserModel;
using Xunit;

namespace Jxls.Tests.Integration
{
    public class Wave3ValidatorAndPdfTests
    {
        private static void AddComment(ISheet sheet, int row, int col, string text)
        {
            var drawing = sheet.CreateDrawingPatriarch();
            var anchor = sheet.Workbook.GetCreationHelper().CreateClientAnchor();
            anchor.Col1 = col;
            anchor.Col2 = col + 2;
            anchor.Row1 = row;
            anchor.Row2 = row + 2;
            var comment = drawing.CreateCellComment(anchor);
            comment.String = new XSSFRichTextString(text);
            var r = sheet.GetRow(row) ?? sheet.CreateRow(row);
            var c = r.GetCell(col) ?? r.CreateCell(col);
            c.CellComment = comment;
        }

        private static byte[] SaveWorkbook(IWorkbook wb)
        {
            using var ms = new MemoryStream();
            wb.Write(ms, leaveOpen: true);
            return ms.ToArray();
        }

        private static byte[] CreateValidInvoiceTemplate()
        {
            using var wb = new XSSFWorkbook();
            var sheet = wb.CreateSheet("Invoice");

            // Title merged row
            var titleRow = sheet.CreateRow(0);
            var titleCell = titleRow.CreateCell(0);
            titleCell.SetCellValue("INVOICE #${invoiceNo}");
            var titleStyle = wb.CreateCellStyle();
            var titleFont = wb.CreateFont();
            titleFont.IsBold = true;
            titleFont.FontHeightInPoints = 14;
            titleStyle.SetFont(titleFont);
            titleStyle.FillForegroundColor = IndexedColors.Grey25Percent.Index;
            titleStyle.FillPattern = FillPattern.SolidForeground;
            titleStyle.Alignment = HorizontalAlignment.Center;
            titleCell.CellStyle = titleStyle;
            sheet.AddMergedRegion(new CellRangeAddress(0, 0, 0, 2));
            AddComment(sheet, 0, 0, "jx:area(lastCell=\"C4\")");

            // Header row
            var headerRow = sheet.CreateRow(1);
            var headerStyle = wb.CreateCellStyle();
            var headerFont = wb.CreateFont();
            headerFont.IsBold = true;
            headerStyle.SetFont(headerFont);
            headerStyle.BorderBottom = BorderStyle.Thin;
            string[] headers = { "Item", "Qty", "Amount" };
            for (int i = 0; i < headers.Length; i++)
            {
                var hc = headerRow.CreateCell(i);
                hc.SetCellValue(headers[i]);
                hc.CellStyle = headerStyle;
            }

            // Data row (jx:each)
            var dataRow = sheet.CreateRow(2);
            dataRow.CreateCell(0).SetCellValue("${item.Name}");
            dataRow.CreateCell(1).SetCellValue("${item.Qty}");
            dataRow.CreateCell(2).SetCellValue("${item.Amount}");
            AddComment(sheet, 2, 0, "jx:each(items=\"items\" var=\"item\" lastCell=\"C3\")");

            // Total row with formula
            var totalRow = sheet.CreateRow(3);
            totalRow.CreateCell(0).SetCellValue("Total");
            totalRow.CreateCell(2).SetCellFormula("SUM(C3:C3)");

            return SaveWorkbook(wb);
        }

        [Fact]
        public void TC01_Validator_ValidTemplate_ReturnsValidWithZeroErrors()
        {
            byte[] templateBytes = CreateValidInvoiceTemplate();
            using var ms = new MemoryStream(templateBytes);

            var result = JxlsTemplateValidator.Validate(ms);

            Assert.True(result.IsValid, result.ToString());
            Assert.Equal(0, result.ErrorCount);
            Assert.Equal(0, result.WarningCount);
        }

        [Fact]
        public void TC02_Validator_MissingAreaAndUnknownCommand_ReportsJX002AndJX004()
        {
            using var wb = new XSSFWorkbook();
            var sheet = wb.CreateSheet("Broken");
            sheet.CreateRow(0).CreateCell(0).SetCellValue("Hello");
            AddComment(sheet, 0, 0, "jx:unknownMagic(lastCell=\"A1\")");

            using var ms = new MemoryStream(SaveWorkbook(wb));
            var result = JxlsTemplateValidator.Validate(ms);

            Assert.False(result.IsValid);
            Assert.Contains(result.Issues, i => i.Code == "JX002" && i.Severity == TemplateValidationSeverity.Error);
            Assert.Contains(result.Issues, i => i.Code == "JX004" && i.Severity == TemplateValidationSeverity.Error);
        }

        [Fact]
        public void TC03_Validator_InvalidLastCellAndMalformedSyntax_ReportsJX003AndJX005()
        {
            using var wb = new XSSFWorkbook();
            var sheet = wb.CreateSheet("Syntax");
            sheet.CreateRow(0).CreateCell(0).SetCellValue("Root");
            AddComment(sheet, 0, 0, "jx:area(lastCell=\"D10\")");

            // Row 4, Col 2 (C5) with backwards lastCell A1 -> JX005
            sheet.CreateRow(4).CreateCell(2).SetCellValue("${e.Name}");
            AddComment(sheet, 4, 2, "jx:each(items=\"list\" var=\"e\" lastCell=\"A1\")");

            // Row 5, Col 0 (A6) missing closing ')' -> JX003
            sheet.CreateRow(5).CreateCell(0).SetCellValue("Bad");
            AddComment(sheet, 5, 0, "jx:if(condition=\"true\" lastCell=\"A6\"");

            using var ms = new MemoryStream(SaveWorkbook(wb));
            var result = JxlsTemplateValidator.Validate(ms);

            Assert.False(result.IsValid);
            Assert.Contains(result.Issues, i => i.Code == "JX005");
            Assert.Contains(result.Issues, i => i.Code == "JX003");
        }

        [Fact]
        public void TC04_Validator_UnbalancedAndEmptyExpressions_ReportsJX006AndJX007()
        {
            using var wb = new XSSFWorkbook();
            var sheet = wb.CreateSheet("Expr");
            var row = sheet.CreateRow(0);
            row.CreateCell(0).SetCellValue("Hello ${user.Name");
            row.CreateCell(1).SetCellValue("Blank ${}");
            AddComment(sheet, 0, 0, "jx:area(lastCell=\"B1\")");

            using var ms = new MemoryStream(SaveWorkbook(wb));
            var result = JxlsTemplateValidator.Validate(ms);

            Assert.False(result.IsValid);
            Assert.Contains(result.Issues, i => i.Code == "JX006" && i.Severity == TemplateValidationSeverity.Error);
            Assert.Contains(result.Issues, i => i.Code == "JX007" && i.Severity == TemplateValidationSeverity.Warning);
        }

        [Fact]
        public void TC05_Validator_DryRunWithSampleJson_DetectsValidAndInvalidPayloads()
        {
            byte[] templateBytes = CreateValidInvoiceTemplate();

            // Valid JSON payload
            using (var ms = new MemoryStream(templateBytes))
            {
                var ok = JxlsTemplateValidator.Validate(ms, new TemplateValidationOptions
                {
                    SampleJsonData = "{\"invoiceNo\":\"INV-001\",\"items\":[{\"Name\":\"Keyboard\",\"Qty\":2,\"Amount\":120}]}"
                });
                Assert.True(ok.IsValid, ok.ToString());
            }

            // Malformed JSON payload -> JX008
            using (var ms = new MemoryStream(templateBytes))
            {
                var bad = JxlsTemplateValidator.Validate(ms, new TemplateValidationOptions
                {
                    SampleJsonData = "{not-valid-json"
                });
                Assert.False(bad.IsValid);
                Assert.Contains(bad.Issues, i => i.Code == "JX008");
            }
        }

        [Fact]
        public void TC06_PdfExporter_BuildAndFillToPdf_ProducesValidStyledPdfWithFilledData()
        {
            byte[] templateBytes = CreateValidInvoiceTemplate();
            var data = new Dictionary<string, object?>
            {
                ["invoiceNo"] = "2026-042",
                ["items"] = new List<object>
                {
                    new { Name = "Mechanical Keyboard", Qty = 2, Amount = 150.0 },
                    new { Name = "USB-C Hub", Qty = 1, Amount = 45.5 }
                }
            };

            using var templateMs = new MemoryStream(templateBytes);
            byte[] pdfBytes = JxlsNpoiTemplateFillerBuilder.NewInstance()
                .WithTemplate(templateMs)
                .BuildAndFillToPdf(data, new PdfExportOptions
                {
                    CompressStreams = false,
                    ShowGridlines = true
                });

            string pdfText = Encoding.ASCII.GetString(pdfBytes);
            Assert.StartsWith("%PDF-1.4", pdfText);
            Assert.Contains("%%EOF", pdfText);
            Assert.Contains("INVOICE #2026-042", pdfText);
            Assert.Contains("Mechanical Keyboard", pdfText);
            Assert.Contains("195.5", pdfText); // Evaluated SUM formula
            Assert.Contains("Page 1 of 1", pdfText);
        }

        [Fact]
        public void TC07_PdfExporter_MultiPageLandscapeWithRepeatingHeader_PaginatesCorrectly()
        {
            using var wb = new XSSFWorkbook();
            var sheet = wb.CreateSheet("LongReport");
            sheet.RepeatingRows = CellRangeAddress.ValueOf("1:1");

            var header = sheet.CreateRow(0);
            header.CreateCell(0).SetCellValue("RowNo");
            header.CreateCell(1).SetCellValue("Description");
            header.CreateCell(2).SetCellValue("Value");

            for (int r = 1; r <= 80; r++)
            {
                var row = sheet.CreateRow(r);
                row.HeightInPoints = 18f;
                row.CreateCell(0).SetCellValue(r);
                row.CreateCell(1).SetCellValue($"Line Item #{r}");
                row.CreateCell(2).SetCellValue(r * 10.5);
            }

            byte[] pdfBytes = NpoiPdfExporter.ExportToBytes(wb, new PdfExportOptions
            {
                PageSize = PdfPageSize.A4,
                Landscape = true,
                CompressStreams = true,
                ShowPageNumbers = true
            });

            string pdfAscii = Encoding.ASCII.GetString(pdfBytes);
            Assert.StartsWith("%PDF-1.4", pdfAscii);
            Assert.Contains("%%EOF", pdfAscii);
            Assert.Contains("/Filter /FlateDecode", pdfAscii);
            Assert.Contains("/MediaBox [ 0 0 841.89 595.28 ]", pdfAscii);

            var countMatch = Regex.Match(pdfAscii, @"/Count\s+(\d+)");
            Assert.True(countMatch.Success);
            int pageCount = int.Parse(countMatch.Groups[1].Value);
            Assert.True(pageCount >= 2, $"Expected >= 2 pages for 80 rows, got {pageCount}");
        }

        [Fact]
        public void TC08_Cli_ValidateAndFill_ReturnsExpectedExitCodesAndJson()
        {
            string tempDir = Path.Combine(Path.GetTempPath(), "jxls_cli_test_" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(tempDir);
            try
            {
                string validTpl = Path.Combine(tempDir, "valid.xlsx");
                string invalidTpl = Path.Combine(tempDir, "invalid.xlsx");
                string jsonData = Path.Combine(tempDir, "data.json");
                string filledOut = Path.Combine(tempDir, "out.xlsx");

                File.WriteAllBytes(validTpl, CreateValidInvoiceTemplate());
                File.WriteAllText(jsonData, "{\"invoiceNo\":\"CLI-99\",\"items\":[{\"Name\":\"Mouse\",\"Qty\":3,\"Amount\":75}]}");

                using (var badWb = new XSSFWorkbook())
                {
                    badWb.CreateSheet("Empty").CreateRow(0).CreateCell(0).SetCellValue("No area");
                    File.WriteAllBytes(invalidTpl, SaveWorkbook(badWb));
                }

                // 1. Validate valid template with --json
                using (var stdout = new StringWriter())
                using (var stderr = new StringWriter())
                {
                    int code = CliRunner.Run(new[] { "validate", validTpl, "--data", jsonData, "--json" }, stdout, stderr);
                    Assert.Equal(0, code);
                    using var doc = JsonDocument.Parse(stdout.ToString());
                    Assert.True(doc.RootElement.GetProperty("isValid").GetBoolean());
                }

                // 2. Validate invalid template -> exit code 1
                using (var stdout = new StringWriter())
                using (var stderr = new StringWriter())
                {
                    int code = CliRunner.Run(new[] { "validate", invalidTpl, "--json" }, stdout, stderr);
                    Assert.Equal(1, code);
                    using var doc = JsonDocument.Parse(stdout.ToString());
                    Assert.False(doc.RootElement.GetProperty("isValid").GetBoolean());
                    Assert.True(doc.RootElement.GetProperty("errorCount").GetInt32() >= 1);
                }

                // 3. Fill command -> exit code 0 & creates file
                using (var stdout = new StringWriter())
                using (var stderr = new StringWriter())
                {
                    int code = CliRunner.Run(new[] { "fill", validTpl, "--data", jsonData, "--out", filledOut }, stdout, stderr);
                    Assert.Equal(0, code);
                    Assert.True(File.Exists(filledOut));
                }
            }
            finally
            {
                if (Directory.Exists(tempDir))
                {
                    Directory.Delete(tempDir, recursive: true);
                }
            }
        }
    }
}
