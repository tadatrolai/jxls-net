using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text;
using System.Text.Json;
using Jxls.Builder;
using Jxls.Cli;
using Jxls.Npoi.Diff;
using Jxls.Npoi.Reader;
using Jxls.Transform.Npoi;
using NPOI.SS.UserModel;
using NPOI.XSSF.UserModel;
using Xunit;

namespace Jxls.Tests.Integration
{
    public class V50EnterpriseFeaturesTests
    {
        public class SalesOrderDto
        {
            [ExcelColumn("Order ID", Required = true)]
            public int OrderId { get; set; }

            [ExcelColumn("Customer", Required = true)]
            public string Customer { get; set; } = string.Empty;

            [ExcelColumn("Amount", Required = true)]
            public decimal Amount { get; set; }

            [ExcelColumn("Order Date")]
            public DateTime OrderDate { get; set; }

            [ExcelColumn("Paid")]
            public bool IsPaid { get; set; }
        }

        public class KpiRow
        {
            public string Metric { get; set; } = string.Empty;
            public double Q1 { get; set; }
            public double Q2 { get; set; }
            public double Q3 { get; set; }
            public double Q4 { get; set; }
            public double Q5 { get; set; }
            public double Q6 { get; set; }
        }

        public class RichNoteRow
        {
            public string Title { get; set; } = string.Empty;
            public string DescriptionHtml { get; set; } = string.Empty;
        }

        // TC-16: Jxls.Npoi.Reader round-trip via FromTemplate (fill 100 POCOs -> read back 100% match)
        [Fact]
        public void TC16_Reader_FromTemplate_RoundTrip_100Pocos_ExactMatch()
        {
            // 1. Create JXLS template with jx:each + footer "Total" row
            byte[] templateBytes = BuildOrderTemplateBytes();

            var sourceOrders = Enumerable.Range(1, 100).Select(i => new SalesOrderDto
            {
                OrderId = 1000 + i,
                Customer = $"Khách hàng #{i}",
                Amount = Math.Round(125.50m * i, 2),
                OrderDate = new DateTime(2026, 1, 1).AddDays(i),
                IsPaid = i % 2 == 0
            }).ToList();

            var output = new MemoryStream();
            JxlsNpoiTemplateFillerBuilder.NewInstance()
                .WithTemplate(new MemoryStream(templateBytes))
                .BuildAndFill(new Dictionary<string, object?> { ["orders"] = sourceOrders }, new JxlsOutputStream(output));

            byte[] filledBytes = output.ToArray();

            // 2. Auto-infer schema from template and read filled workbook back
            var result = ExcelReader
                .FromTemplate<SalesOrderDto>(new MemoryStream(templateBytes))
                .Read(new MemoryStream(filledBytes));

            Assert.True(result.IsValid, string.Join("; ", result.Errors.Select(e => e.ToString())));
            Assert.Equal(100, result.Data.Count);

            for (int i = 0; i < 100; i++)
            {
                Assert.Equal(sourceOrders[i].OrderId, result.Data[i].OrderId);
                Assert.Equal(sourceOrders[i].Customer, result.Data[i].Customer);
                Assert.Equal(sourceOrders[i].Amount, result.Data[i].Amount);
                Assert.Equal(sourceOrders[i].OrderDate.Date, result.Data[i].OrderDate.Date);
                Assert.Equal(sourceOrders[i].IsPaid, result.Data[i].IsPaid);
            }
        }

        // TC-17: Jxls.Npoi.Reader reports exact Row/Col/Property validation errors on malformed upload
        [Fact]
        public void TC17_Reader_InvalidCellTypesAndMissingRequired_ReportsDetailedErrors()
        {
            byte[] uploadedBytes;
            using (var wb = new XSSFWorkbook())
            {
                var sheet = wb.CreateSheet("Upload");
                var header = sheet.CreateRow(0);
                header.CreateCell(0).SetCellValue("Order ID");
                header.CreateCell(1).SetCellValue("Customer");
                header.CreateCell(2).SetCellValue("Amount");
                header.CreateCell(3).SetCellValue("Order Date");
                header.CreateCell(4).SetCellValue("Paid");

                // Rows 2..4 (valid)
                for (int r = 1; r <= 3; r++)
                {
                    var row = sheet.CreateRow(r);
                    row.CreateCell(0).SetCellValue(r);
                    row.CreateCell(1).SetCellValue($"Client {r}");
                    row.CreateCell(2).SetCellValue(100.0 * r);
                    row.CreateCell(3).SetCellValue("2026-05-01");
                    row.CreateCell(4).SetCellValue(true);
                }

                // Row 5 (index 4): bad Amount = "abc" in Column C
                var badRow5 = sheet.CreateRow(4);
                badRow5.CreateCell(0).SetCellValue(4);
                badRow5.CreateCell(1).SetCellValue("Client 4");
                badRow5.CreateCell(2).SetCellValue("abc");
                badRow5.CreateCell(3).SetCellValue("2026-05-02");
                badRow5.CreateCell(4).SetCellValue(false);

                // Row 6 (index 5): missing required Customer in Column B
                var badRow6 = sheet.CreateRow(5);
                badRow6.CreateCell(0).SetCellValue(5);
                badRow6.CreateCell(1).SetCellValue("");
                badRow6.CreateCell(2).SetCellValue(500.0);
                badRow6.CreateCell(3).SetCellValue("2026-05-03");
                badRow6.CreateCell(4).SetCellValue(true);

                using var ms = new MemoryStream();
                wb.Write(ms, leaveOpen: true);
                uploadedBytes = ms.ToArray();
            }

            var result = ExcelReader.For<SalesOrderDto>()
                .Sheet("Upload")
                .HeaderRow(1)
                .Read(new MemoryStream(uploadedBytes));

            Assert.False(result.IsValid);
            Assert.Equal(3, result.Data.Count); // 3 valid rows preserved
            Assert.Equal(2, result.Errors.Count);

            var amountErr = Assert.Single(result.Errors, e => e.RowNumber == 5);
            Assert.Equal("C", amountErr.ColumnLetter);
            Assert.Equal("Amount", amountErr.PropertyName);
            Assert.Equal("abc", amountErr.RawValue);

            var requiredErr = Assert.Single(result.Errors, e => e.RowNumber == 6);
            Assert.Equal("B", requiredErr.ColumnLetter);
            Assert.Equal("Customer", requiredErr.PropertyName);
        }

        // TC-18: jx:sparkline inside jx:each injects 10 OOXML <x14:sparkline> entries shifted per row
        [Fact]
        public void TC18_SparklineCommand_InsideJxEach_InjectsShiftedOoxmlSparklines()
        {
            byte[] templateBytes;
            using (var wb = new XSSFWorkbook())
            {
                var sheet = wb.CreateSheet("KPI");
                var drawing = sheet.CreateDrawingPatriarch();

                var header = sheet.CreateRow(0);
                header.CreateCell(0).SetCellValue("Metric");
                for (int q = 1; q <= 6; q++) header.CreateCell(q).SetCellValue($"M{q}");
                header.CreateCell(7).SetCellValue("Trend");
                AddComment(drawing, wb, header.GetCell(0), "jx:area(lastCell=\"H2\")");

                var dataRow = sheet.CreateRow(1);
                var c0 = dataRow.CreateCell(0);
                c0.SetCellValue("${k.Metric}");
                AddComment(drawing, wb, c0, "jx:each(items=\"kpis\" var=\"k\" lastCell=\"H2\")");

                dataRow.CreateCell(1).SetCellValue("${k.Q1}");
                dataRow.CreateCell(2).SetCellValue("${k.Q2}");
                dataRow.CreateCell(3).SetCellValue("${k.Q3}");
                dataRow.CreateCell(4).SetCellValue("${k.Q4}");
                dataRow.CreateCell(5).SetCellValue("${k.Q5}");
                dataRow.CreateCell(6).SetCellValue("${k.Q6}");

                var sparkCell = dataRow.CreateCell(7);
                sparkCell.SetCellValue("");
                AddComment(drawing, wb, sparkCell,
                    "jx:sparkline(lastCell=\"H2\" dataRange=\"B2:G2\" type=\"column\" color=\"#1565C0\" negativeColor=\"#C62828\" highPoint=\"true\" lowPoint=\"true\")");

                using var ms = new MemoryStream();
                wb.Write(ms, leaveOpen: true);
                templateBytes = ms.ToArray();
            }

            var kpis = Enumerable.Range(1, 10).Select(i => new KpiRow
            {
                Metric = $"KPI-{i}",
                Q1 = i * 10,
                Q2 = i * 12,
                Q3 = -i * 3,
                Q4 = i * 18,
                Q5 = i * 15,
                Q6 = i * 22
            }).ToList();

            var output = new MemoryStream();
            JxlsNpoiTemplateFillerBuilder.NewInstance()
                .WithTemplate(new MemoryStream(templateBytes))
                .BuildAndFill(new Dictionary<string, object?> { ["kpis"] = kpis }, new JxlsOutputStream(output));

            byte[] filledBytes = output.ToArray();

            // Inspect raw sheet1.xml inside .xlsx ZIP to verify standard Excel 2010+ OOXML sparklines
            string sheetXml;
            using (var zip = new ZipArchive(new MemoryStream(filledBytes), ZipArchiveMode.Read))
            {
                var entry = zip.GetEntry("xl/worksheets/sheet1.xml");
                Assert.NotNull(entry);
                using var reader = new StreamReader(entry!.Open(), Encoding.UTF8);
                sheetXml = reader.ReadToEnd();
            }

            Assert.Contains("x14:sparklineGroups", sheetXml);
            Assert.Contains("type=\"column\"", sheetXml);
            Assert.Contains("FF1565C0", sheetXml);
            Assert.Contains("FFC62828", sheetXml);

            for (int rowNum = 2; rowNum <= 11; rowNum++)
            {
                Assert.Contains($"<xm:f>KPI!B{rowNum}:G{rowNum}</xm:f>", sheetXml);
                Assert.Contains($"<xm:sqref>H{rowNum}</xm:sqref>", sheetXml);
            }
        }

        // TC-19: jx:html renders bold/italic/colored RichText runs, WrapText, and strips <script> safely
        [Fact]
        public void TC19_HtmlCommand_RendersRichTextRunsAndStripsScriptTag()
        {
            byte[] templateBytes;
            using (var wb = new XSSFWorkbook())
            {
                var sheet = wb.CreateSheet("Notes");
                var drawing = sheet.CreateDrawingPatriarch();

                var header = sheet.CreateRow(0);
                header.CreateCell(0).SetCellValue("Title");
                header.CreateCell(1).SetCellValue("Description");
                AddComment(drawing, wb, header.GetCell(0), "jx:area(lastCell=\"B2\")");

                var row = sheet.CreateRow(1);
                var c0 = row.CreateCell(0);
                c0.SetCellValue("${n.Title}");
                AddComment(drawing, wb, c0, "jx:each(items=\"notes\" var=\"n\" lastCell=\"B2\")");

                var c1 = row.CreateCell(1);
                c1.SetCellValue("");
                AddComment(drawing, wb, c1, "jx:html(lastCell=\"B2\" value=\"${n.DescriptionHtml}\")");

                using var ms = new MemoryStream();
                wb.Write(ms, leaveOpen: true);
                templateBytes = ms.ToArray();
            }

            var notes = new List<RichNoteRow>
            {
                new RichNoteRow
                {
                    Title = "Release Notes",
                    DescriptionHtml = "<b>Important:</b> <i>Check</i> <span style=\"color:#FF0000\">Red Alert</span><br/>Line 2<script>alert('xss')</script>"
                }
            };

            var output = new MemoryStream();
            JxlsNpoiTemplateFillerBuilder.NewInstance()
                .WithTemplate(new MemoryStream(templateBytes))
                .BuildAndFill(new Dictionary<string, object?> { ["notes"] = notes }, new JxlsOutputStream(output));

            using var verifyWb = new XSSFWorkbook(new MemoryStream(output.ToArray()));
            var sheetOut = verifyWb.GetSheet("Notes");
            var cellOut = sheetOut.GetRow(1).GetCell(1);

            Assert.Equal(CellType.String, cellOut.CellType);
            var rt = (XSSFRichTextString)cellOut.RichStringCellValue;
            string text = rt.String;

            Assert.Contains("Important:", text);
            Assert.Contains("Check", text);
            Assert.Contains("Red Alert", text);
            Assert.Contains("\nLine 2", text);
            Assert.DoesNotContain("alert", text);
            Assert.DoesNotContain("script", text);

            Assert.True(rt.NumFormattingRuns >= 3, $"Expected >= 3 formatting runs, got {rt.NumFormattingRuns}");
            Assert.True(cellOut.CellStyle.WrapText);

            // Verify at least one run has red color (#FF0000) and one is bold
            bool hasRedRun = false;
            bool hasBoldRun = false;
            for (int i = 0; i < rt.NumFormattingRuns; i++)
            {
                var runFont = rt.GetFontOfFormattingRun(i);
                if (runFont == null) continue;
                if (runFont.IsBold) hasBoldRun = true;
                if (runFont is XSSFFont xFont)
                {
                    var rgb = xFont.GetXSSFColor()?.RGB;
                    if (rgb != null && rgb.Length == 3 && rgb[0] == 0xFF && rgb[1] == 0x00 && rgb[2] == 0x00)
                    {
                        hasRedRun = true;
                    }
                }
            }

            Assert.True(hasBoldRun, "Expected a bold formatting run for <b>Important:</b>");
            Assert.True(hasRedRun, "Expected a red (#FF0000) formatting run for <span style=\"color:#FF0000\">");
        }

        // TC-20: JxlsWorkbookDiff + `jxls diff` CLI exit codes (0 identical, 1 diff + JSON/Markdown, 2 missing file)
        [Fact]
        public void TC20_WorkbookDiff_And_CliDiff_ExitCodesAndFormats()
        {
            string tempDir = Path.Combine(Path.GetTempPath(), "jxls_v50_diff_" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(tempDir);
            try
            {
                string fileA = Path.Combine(tempDir, "expected.xlsx");
                string fileB = Path.Combine(tempDir, "actual_same.xlsx");
                string fileC = Path.Combine(tempDir, "actual_diff.xlsx");

                WriteSampleWorkbook(fileA, totalValue: 1000.000, statusText: "Approved");
                WriteSampleWorkbook(fileB, totalValue: 1000.0004, statusText: "Approved");
                WriteSampleWorkbook(fileC, totalValue: 1250.50, statusText: "Pending");

                // 1. Identical (within tolerance 0.001) -> exit code 0
                var out1 = new StringWriter();
                var err1 = new StringWriter();
                int rcSame = CliRunner.Run(new[] { "diff", fileA, fileB, "--tolerance", "0.001" }, out1, err1);
                Assert.Equal(0, rcSame);
                Assert.Contains("identical", out1.ToString(), StringComparison.OrdinalIgnoreCase);

                // 2. Different -> exit code 1 with --json
                var out2 = new StringWriter();
                var err2 = new StringWriter();
                int rcDiffJson = CliRunner.Run(new[] { "diff", fileA, fileC, "--ignore-styles", "--json" }, out2, err2);
                Assert.Equal(1, rcDiffJson);

                using var jsonDoc = JsonDocument.Parse(out2.ToString());
                Assert.False(jsonDoc.RootElement.GetProperty("areIdentical").GetBoolean());
                Assert.Equal(2, jsonDoc.RootElement.GetProperty("differenceCount").GetInt32());

                // 3. Different -> exit code 1 with --markdown
                var out3 = new StringWriter();
                var err3 = new StringWriter();
                int rcDiffMd = CliRunner.Run(new[] { "diff", fileA, fileC, "--ignore-styles", "--markdown" }, out3, err3);
                Assert.Equal(1, rcDiffMd);
                Assert.Contains("| Kind | Location | Expected | Actual |", out3.ToString());
                Assert.Contains("Report!B2", out3.ToString());

                // 4. Missing file -> exit code 2
                var out4 = new StringWriter();
                var err4 = new StringWriter();
                int rcMissing = CliRunner.Run(new[] { "diff", fileA, Path.Combine(tempDir, "does_not_exist.xlsx") }, out4, err4);
                Assert.Equal(2, rcMissing);
                Assert.Contains("not found", err4.ToString(), StringComparison.OrdinalIgnoreCase);
            }
            finally
            {
                if (Directory.Exists(tempDir)) Directory.Delete(tempDir, recursive: true);
            }
        }

        private static byte[] BuildOrderTemplateBytes()
        {
            using var wb = new XSSFWorkbook();
            var sheet = wb.CreateSheet("Orders");
            var drawing = sheet.CreateDrawingPatriarch();

            var dateStyle = wb.CreateCellStyle();
            dateStyle.DataFormat = wb.CreateDataFormat().GetFormat("yyyy-mm-dd");

            var header = sheet.CreateRow(0);
            header.CreateCell(0).SetCellValue("Order ID");
            header.CreateCell(1).SetCellValue("Customer");
            header.CreateCell(2).SetCellValue("Amount");
            header.CreateCell(3).SetCellValue("Order Date");
            header.CreateCell(4).SetCellValue("Paid");
            AddComment(drawing, wb, header.GetCell(0), "jx:area(lastCell=\"E3\")");

            var dataRow = sheet.CreateRow(1);
            var c0 = dataRow.CreateCell(0);
            c0.SetCellValue("${o.OrderId}");
            AddComment(drawing, wb, c0, "jx:each(items=\"orders\" var=\"o\" lastCell=\"E2\")");

            dataRow.CreateCell(1).SetCellValue("${o.Customer}");
            dataRow.CreateCell(2).SetCellValue("${o.Amount}");
            var dateCell = dataRow.CreateCell(3);
            dateCell.SetCellValue("${o.OrderDate}");
            dateCell.CellStyle = dateStyle;
            dataRow.CreateCell(4).SetCellValue("${o.IsPaid}");

            var footer = sheet.CreateRow(2);
            footer.CreateCell(0).SetCellValue("Total");
            footer.CreateCell(2).SetCellFormula("SUM(C2:C2)");

            using var ms = new MemoryStream();
            wb.Write(ms, leaveOpen: true);
            return ms.ToArray();
        }

        private static void WriteSampleWorkbook(string path, double totalValue, string statusText)
        {
            using var wb = new XSSFWorkbook();
            var sheet = wb.CreateSheet("Report");
            var header = sheet.CreateRow(0);
            header.CreateCell(0).SetCellValue("Metric");
            header.CreateCell(1).SetCellValue("Value");
            header.CreateCell(2).SetCellValue("Status");

            var row = sheet.CreateRow(1);
            row.CreateCell(0).SetCellValue("Revenue");
            row.CreateCell(1).SetCellValue(totalValue);
            row.CreateCell(2).SetCellValue(statusText);

            using var fs = File.Create(path);
            wb.Write(fs, leaveOpen: false);
        }

        private static void AddComment(IDrawing<IShape> drawing, IWorkbook wb, ICell cell, string text)
        {
            var anchor = wb.GetCreationHelper().CreateClientAnchor();
            anchor.Col1 = cell.ColumnIndex;
            anchor.Col2 = cell.ColumnIndex + 3;
            anchor.Row1 = cell.RowIndex;
            anchor.Row2 = cell.RowIndex + 3;
            var comment = drawing.CreateCellComment(anchor);
            comment.String = wb.GetCreationHelper().CreateRichTextString(text);
            cell.CellComment = comment;
        }
    }
}
