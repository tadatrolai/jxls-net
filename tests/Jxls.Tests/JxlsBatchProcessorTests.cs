using System;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using Jxls.Npoi.Batch;
using NPOI.XSSF.UserModel;
using Xunit;

namespace Jxls.Tests
{
    public class JxlsBatchProcessorTests
    {
        private static byte[] CreatePayslipTemplate()
        {
            using var wb = new XSSFWorkbook();
            var sheet = wb.CreateSheet("Payslip");
            var drawing = sheet.CreateDrawingPatriarch();

            var r0 = sheet.CreateRow(0);
            var a1 = r0.CreateCell(0);
            a1.SetCellValue("Employee:");
            var c1 = drawing.CreateCellComment(new XSSFClientAnchor(0, 0, 0, 0, 0, 0, 2, 2));
            c1.String = new XSSFRichTextString("jx:area(lastCell=\"B2\")");
            a1.CellComment = c1;

            r0.CreateCell(1).SetCellValue("${name}");

            var r1 = sheet.CreateRow(1);
            r1.CreateCell(0).SetCellValue("Salary:");
            r1.CreateCell(1).SetCellValue("${salary}");

            using var ms = new MemoryStream();
            wb.Write(ms, leaveOpen: true);
            return ms.ToArray();
        }

        [Fact]
        public async Task GenerateToZipAsync_Parallel30Workbooks_ProducesValidUniqueEntriesAndProgress()
        {
            byte[] template = CreatePayslipTemplate();
            var employees = Enumerable.Range(1, 30)
                .Select(i => (Id: i, Name: $"Employee {i}", Salary: 1000 + i * 100))
                .ToList();

            var reported = new ConcurrentBag<int>();
            var progress = new Progress<BatchProgress>(p => reported.Add(p.CompletedCount));

            using var zipStream = new MemoryStream();
            var result = await JxlsBatchProcessor.GenerateToZipAsync(
                template,
                employees,
                e => new Dictionary<string, object?> { ["name"] = e.Name, ["salary"] = e.Salary },
                // Deliberately include duplicate and path-traversal attempts to verify sanitization & deduplication
                (e, idx) => idx == 0 ? "../evil/payslip.xlsx" : (idx == 1 ? "payslip.xlsx" : $"payslip_{e.Id:D3}.xlsx"),
                zipStream,
                new BatchOptions { MaxDegreeOfParallelism = 4 },
                progress);

            Assert.Equal(30, result.TotalProcessed);
            Assert.Equal(30, result.GeneratedEntries.Count);

            zipStream.Position = 0;
            using var archive = new ZipArchive(zipStream, ZipArchiveMode.Read, leaveOpen: true);
            Assert.Equal(30, archive.Entries.Count);
            Assert.DoesNotContain(archive.Entries, e => e.FullName.Contains(".."));

            // Spot-check one generated workbook inside ZIP
            var entry15 = archive.GetEntry("payslip_015.xlsx");
            Assert.NotNull(entry15);
            using var entryStream = entry15!.Open();
            using var copy = new MemoryStream();
            entryStream.CopyTo(copy);
            copy.Position = 0;

            using var wb = new XSSFWorkbook(copy);
            var sheet = wb.GetSheet("Payslip");
            Assert.Equal("Employee 15", sheet.GetRow(0).GetCell(1).StringCellValue);
            Assert.Equal(2500d, sheet.GetRow(1).GetCell(1).NumericCellValue);
        }

        [Fact]
        public async Task GenerateToZipAsync_WhenCancelled_ThrowsOperationCanceledException()
        {
            byte[] template = CreatePayslipTemplate();
            var items = Enumerable.Range(1, 20).ToList();
            using var cts = new CancellationTokenSource();
            cts.Cancel();

            using var zipStream = new MemoryStream();
            await Assert.ThrowsAnyAsync<OperationCanceledException>(() =>
                JxlsBatchProcessor.GenerateToZipAsync(
                    template,
                    items,
                    i => new Dictionary<string, object?> { ["name"] = $"E{i}", ["salary"] = i },
                    (i, _) => $"e_{i}.xlsx",
                    zipStream,
                    cancellationToken: cts.Token));
        }

        [Fact]
        public async Task GenerateToDirectoryAsync_WritesValidFilesToDisk()
        {
            byte[] template = CreatePayslipTemplate();
            string tempDir = Path.Combine(Path.GetTempPath(), "jxls_batch_test_" + Guid.NewGuid().ToString("N"));
            try
            {
                var items = new[] { ("Alice", 5000), ("Bob", 6200) };
                var result = await JxlsBatchProcessor.GenerateToDirectoryAsync(
                    template,
                    items,
                    x => new Dictionary<string, object?> { ["name"] = x.Item1, ["salary"] = x.Item2 },
                    (x, _) => $"{x.Item1}.xlsx",
                    tempDir);

                Assert.Equal(2, result.TotalProcessed);
                Assert.True(File.Exists(Path.Combine(tempDir, "Alice.xlsx")));
                Assert.True(File.Exists(Path.Combine(tempDir, "Bob.xlsx")));

                using var fs = File.OpenRead(Path.Combine(tempDir, "Bob.xlsx"));
                using var wb = new XSSFWorkbook(fs);
                Assert.Equal("Bob", wb.GetSheet("Payslip").GetRow(0).GetCell(1).StringCellValue);
            }
            finally
            {
                if (Directory.Exists(tempDir)) Directory.Delete(tempDir, recursive: true);
            }
        }
    }
}
