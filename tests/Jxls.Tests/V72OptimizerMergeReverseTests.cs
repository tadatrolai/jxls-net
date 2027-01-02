using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text;
using Jxls.Builder;
using Jxls.Cli;
using Jxls.Npoi.Diff;
using Jxls.Npoi.Optimization;
using Jxls.Npoi.Template;
using Jxls.Transform.Npoi;
using NPOI.SS.UserModel;
using NPOI.XSSF.UserModel;
using Xunit;

namespace Jxls.Tests
{
    public class V72OptimizerMergeReverseTests
    {
        [Fact]
        public void TC06_WorkbookOptimizer_ReducesBloatedWorkbookAndPreservesData()
        {
            // Build a bloated workbook with 300 phantom styled empty rows, unused styles, and real data
            byte[] bloatedBytes;
            using (var wb = new XSSFWorkbook())
            {
                var sheet = wb.CreateSheet("Sales");
                var hdr = sheet.CreateRow(0);
                hdr.CreateCell(0).SetCellValue("Product");
                hdr.CreateCell(1).SetCellValue("Amount");

                for (int r = 1; r <= 5; r++)
                {
                    var row = sheet.CreateRow(r);
                    row.CreateCell(0).SetCellValue($"Item {r}");
                    row.CreateCell(1).SetCellValue(r * 100.5);
                }

                // Create 20 unused cell styles
                for (int i = 0; i < 20; i++)
                {
                    var unused = wb.CreateCellStyle();
                    unused.FillForegroundColor = IndexedColors.Yellow.Index;
                    unused.FillPattern = FillPattern.SolidForeground;
                }

                // Add 300 phantom styled blank rows
                var phantomStyle = wb.CreateCellStyle();
                phantomStyle.FillForegroundColor = IndexedColors.Grey25Percent.Index;
                phantomStyle.FillPattern = FillPattern.SolidForeground;
                for (int r = 10; r < 310; r++)
                {
                    var row = sheet.CreateRow(r);
                    for (int c = 0; c < 6; c++)
                    {
                        var cell = row.CreateCell(c);
                        cell.CellStyle = phantomStyle;
                    }
                }

                using var ms = new MemoryStream();
                wb.Write(ms, leaveOpen: true);
                bloatedBytes = ms.ToArray();
            }

            // Also inject duplicate shared strings to verify DeduplicateSharedStrings
            bloatedBytes = InjectDuplicateSharedString(bloatedBytes, "Item 1");

            using var inMs = new MemoryStream(bloatedBytes);
            var (optBytes, report) = JxlsWorkbookOptimizer.OptimizeToBytes(inMs);

            Assert.True(report.OptimizedBytes < report.OriginalBytes,
                $"Expected optimized size ({report.OptimizedBytes}) < original ({report.OriginalBytes}).");
            Assert.True(report.TrimmedRows >= 300, $"Expected >= 300 trimmed rows, got {report.TrimmedRows}");
            Assert.True(report.RemovedStyles > 0, $"Expected RemovedStyles > 0, got {report.RemovedStyles}");
            Assert.True(report.DeduplicatedStrings >= 1, $"Expected DeduplicatedStrings >= 1, got {report.DeduplicatedStrings}");

            // Verify 100% data integrity in optimized workbook
            using var verifyMs = new MemoryStream(optBytes);
            using var verifyWb = new XSSFWorkbook(verifyMs);
            var verifySheet = verifyWb.GetSheet("Sales");
            Assert.NotNull(verifySheet);
            Assert.Equal("Product", verifySheet.GetRow(0).GetCell(0).StringCellValue);
            Assert.Equal("Item 1", verifySheet.GetRow(1).GetCell(0).StringCellValue);
            Assert.Equal(502.5, verifySheet.GetRow(5).GetCell(1).NumericCellValue, 5);
            Assert.Equal(5, verifySheet.LastRowNum);
        }

        [Fact]
        public void TC07_WorkbookMerger_ThreeWayMergeAutoMergesAndMarksConflicts()
        {
            byte[] MakeWb(string a2, double b2, string c2)
            {
                using var wb = new XSSFWorkbook();
                var s = wb.CreateSheet("Budget");
                var h = s.CreateRow(0);
                h.CreateCell(0).SetCellValue("Dept");
                h.CreateCell(1).SetCellValue("Amount");
                h.CreateCell(2).SetCellValue("Note");

                var r1 = s.CreateRow(1);
                r1.CreateCell(0).SetCellValue(a2);
                r1.CreateCell(1).SetCellValue(b2);
                r1.CreateCell(2).SetCellValue(c2);

                using var ms = new MemoryStream();
                wb.Write(ms, leaveOpen: true);
                return ms.ToArray();
            }

            byte[] baseBytes = MakeWb("Sales", 1000, "Initial");
            byte[] oursBytes = MakeWb("Sales-EMEA", 1200, "Initial");      // edited A2 & B2
            byte[] theirsBytes = MakeWb("Sales", 1500, "Approved by CFO"); // edited B2 (conflict!) & C2

            using var outMs = new MemoryStream();
            var report = JxlsWorkbookMerger.Merge(
                new MemoryStream(baseBytes),
                new MemoryStream(oursBytes),
                new MemoryStream(theirsBytes),
                outMs,
                new WorkbookMergeOptions { ConflictStrategy = MergeConflictStrategy.MarkConflict, IncludeAuditSheet = true });

            Assert.Equal(1, report.AutoMergedFromOurs);
            Assert.Equal(1, report.AutoMergedFromTheirs);
            Assert.True(report.HasConflicts);
            Assert.Single(report.Conflicts);
            Assert.Equal("B2", report.Conflicts[0].CellAddress);
            Assert.Contains("B2", report.ToMarkdown());
            Assert.Contains("\"conflictCount\":1", report.ToJson());

            // Verify merged workbook contents
            outMs.Position = 0;
            using var mergedWb = new XSSFWorkbook(outMs);
            var budget = mergedWb.GetSheet("Budget");
            Assert.Equal("Sales-EMEA", budget.GetRow(1).GetCell(0).StringCellValue);      // Ours auto-merged
            Assert.Equal(1200, budget.GetRow(1).GetCell(1).NumericCellValue, 5);          // Conflict kept Ours
            Assert.Equal("Approved by CFO", budget.GetRow(1).GetCell(2).StringCellValue); // Theirs auto-merged

            // Conflict cell B2 has orange highlight + comment showing Base/Ours/Theirs
            var b2Cell = budget.GetRow(1).GetCell(1);
            Assert.NotNull(b2Cell.CellComment);
            string commentText = b2Cell.CellComment.String.String;
            Assert.Contains("MERGE CONFLICT", commentText);
            Assert.Contains("1000", commentText);
            Assert.Contains("1200", commentText);
            Assert.Contains("1500", commentText);

            // Audit sheet created
            var audit = mergedWb.GetSheet("_MergeAudit");
            Assert.NotNull(audit);
            Assert.True(audit.LastRowNum >= 3);
        }

        [Fact]
        public void TC08_ReverseEngineer_ConvertsSampleInvoiceIntoWorkingJxlsTemplateAndCSharpModel()
        {
            // Create a sample invoice workbook (header + 4 data rows + SUM total row)
            byte[] sampleBytes;
            using (var wb = new XSSFWorkbook())
            {
                var s = wb.CreateSheet("Invoice");
                var h = s.CreateRow(0);
                h.CreateCell(0).SetCellValue("Item Name");
                h.CreateCell(1).SetCellValue("Qty");
                h.CreateCell(2).SetCellValue("Unit Price");
                h.CreateCell(3).SetCellValue("Line Total");

                for (int i = 1; i <= 4; i++)
                {
                    var r = s.CreateRow(i);
                    r.CreateCell(0).SetCellValue($"Widget {i}");
                    r.CreateCell(1).SetCellValue(i * 2);
                    r.CreateCell(2).SetCellValue(10.5 * i);
                    r.CreateCell(3).SetCellFormula($"B{i + 1}*C{i + 1}");
                }

                var tot = s.CreateRow(5);
                tot.CreateCell(0).SetCellValue("Total");
                tot.CreateCell(3).SetCellFormula("SUM(D2:D5)");

                using var ms = new MemoryStream();
                wb.Write(ms, leaveOpen: true);
                sampleBytes = ms.ToArray();
            }

            using var sampleMs = new MemoryStream(sampleBytes);
            var result = JxlsTemplateReverseEngineer.ReverseEngineer(sampleMs);

            Assert.Equal(0, result.DetectedHeaderRow);
            Assert.Equal(1, result.DetectedDataStartRow);
            Assert.Equal(4, result.DetectedDataEndRow);
            Assert.Equal(5, result.DetectedTotalRow);
            Assert.Equal(4, result.Columns.Count);
            Assert.Contains("public string ItemName", result.CSharpModelCode);
            Assert.Contains("public int Qty", result.CSharpModelCode);
            Assert.Contains("public decimal UnitPrice", result.CSharpModelCode);
            Assert.Contains("\"items\":", result.SampleJson);

            // Verify generated template has jx:area, jx:each, and collapsed SUM(D2:D2)
            using (var tplCheckMs = new MemoryStream(result.TemplateBytes))
            using (var tplWb = new XSSFWorkbook(tplCheckMs))
            {
                var tplSheet = tplWb.GetSheet("Invoice");
                Assert.Contains("jx:area", tplSheet.GetRow(0).GetCell(0).CellComment.String.String);
                Assert.Contains("jx:each", tplSheet.GetRow(1).GetCell(0).CellComment.String.String);
                Assert.Equal("${item.ItemName}", tplSheet.GetRow(1).GetCell(0).StringCellValue);
                Assert.Equal("SUM(D2:D2)", tplSheet.GetRow(2).GetCell(3).CellFormula);
            }

            // Round-trip: fill the reverse-engineered template with new data via JxlsNpoiTemplateFillerBuilder!
            var fillData = new Dictionary<string, object?>
            {
                ["items"] = new List<Dictionary<string, object?>>
                {
                    new() { ["ItemName"] = "Laptop", ["Qty"] = 2, ["UnitPrice"] = 1000.0 },
                    new() { ["ItemName"] = "Mouse", ["Qty"] = 5, ["UnitPrice"] = 20.0 }
                }
            };

            using var tplFillMs = new MemoryStream(result.TemplateBytes);
            using var filledOut = new MemoryStream();
            JxlsNpoiTemplateFillerBuilder.NewInstance()
                .WithTemplate(tplFillMs)
                .WithOptimization()
                .BuildAndFill(fillData, new JxlsOutputStream(filledOut));

            using var verifyFilledMs = new MemoryStream(filledOut.ToArray());
            using var filledWb = new XSSFWorkbook(verifyFilledMs);
            var filledSheet = filledWb.GetSheet("Invoice");
            Assert.Equal("Laptop", filledSheet.GetRow(1).GetCell(0).StringCellValue);
            Assert.Equal("Mouse", filledSheet.GetRow(2).GetCell(0).StringCellValue);
            Assert.Equal("Total", filledSheet.GetRow(3).GetCell(0).StringCellValue);
        }

        [Fact]
        public void CliCommands_OptimizeMergeReverse_ExecuteCleanly()
        {
            string tmpDir = Path.Combine(Path.GetTempPath(), "jxls_v72_cli_" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(tmpDir);
            try
            {
                string samplePath = Path.Combine(tmpDir, "sample.xlsx");
                string optPath = Path.Combine(tmpDir, "opt.xlsx");
                string tplPath = Path.Combine(tmpDir, "tpl.xlsx");
                string modelPath = Path.Combine(tmpDir, "Model.cs");

                using (var wb = new XSSFWorkbook())
                {
                    var s = wb.CreateSheet("Data");
                    var h = s.CreateRow(0);
                    h.CreateCell(0).SetCellValue("Name");
                    h.CreateCell(1).SetCellValue("Score");
                    for (int i = 1; i <= 3; i++)
                    {
                        var r = s.CreateRow(i);
                        r.CreateCell(0).SetCellValue($"User {i}");
                        r.CreateCell(1).SetCellValue(i * 10);
                    }
                    using var fs = File.Create(samplePath);
                    wb.Write(fs, leaveOpen: true);
                }

                var stdout = new StringWriter();
                var stderr = new StringWriter();
                int rcOpt = CliRunner.Run(new[] { "optimize", samplePath, "--out", optPath, "--json" }, stdout, stderr);
                Assert.Equal(0, rcOpt);
                Assert.True(File.Exists(optPath));
                Assert.Contains("optimizedBytes", stdout.ToString());

                stdout = new StringWriter();
                int rcRev = CliRunner.Run(new[] { "reverse", samplePath, "--out", tplPath, "--model", modelPath }, stdout, stderr);
                Assert.Equal(0, rcRev);
                Assert.True(File.Exists(tplPath));
                Assert.True(File.Exists(modelPath));
                Assert.Contains("public int Score", File.ReadAllText(modelPath));
            }
            finally
            {
                if (Directory.Exists(tmpDir)) Directory.Delete(tmpDir, true);
            }
        }

        private static byte[] InjectDuplicateSharedString(byte[] xlsxBytes, string duplicateText)
        {
            using var inMs = new MemoryStream(xlsxBytes);
            using var outMs = new MemoryStream();
            using (var inZip = new ZipArchive(inMs, ZipArchiveMode.Read, leaveOpen: true))
            using (var outZip = new ZipArchive(outMs, ZipArchiveMode.Create, leaveOpen: true))
            {
                foreach (var entry in inZip.Entries)
                {
                    var newEntry = outZip.CreateEntry(entry.FullName);
                    using var src = entry.Open();
                    using var dst = newEntry.Open();
                    if (string.Equals(entry.FullName, "xl/sharedStrings.xml", StringComparison.OrdinalIgnoreCase))
                    {
                        using var sr = new StreamReader(src, Encoding.UTF8);
                        string xml = sr.ReadToEnd();
                        xml = xml.Replace("</sst>", $"<si><t>{duplicateText}</t></si></sst>");
                        byte[] bytes = Encoding.UTF8.GetBytes(xml);
                        dst.Write(bytes, 0, bytes.Length);
                    }
                    else
                    {
                        src.CopyTo(dst);
                    }
                }
            }
            return outMs.ToArray();
        }
    }
}
