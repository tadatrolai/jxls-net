using System;
using System.IO;
using System.IO.Compression;
using Jxls.Cli;
using NPOI.XSSF.UserModel;
using Xunit;

namespace Jxls.Tests
{
    public class CliNewCommandsTests
    {
        [Fact]
        public void TC23_Cli_Audit_Scrub_And_Batch_WorkEndToEnd()
        {
            string tempDir = Path.Combine(Path.GetTempPath(), "jxls_cli_v7_" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(tempDir);

            try
            {
                // 1. jxls audit (detects circular reference and returns exit code 1)
                string auditFile = Path.Combine(tempDir, "cycle.xlsx");
                using (var wb = new XSSFWorkbook())
                {
                    var s = wb.CreateSheet("S1");
                    s.CreateRow(0).CreateCell(0).SetCellFormula("B1+1");
                    s.GetRow(0).CreateCell(1).SetCellFormula("A1+1");
                    using var fs = File.Create(auditFile);
                    wb.Write(fs);
                }

                var auditOut = new StringWriter();
                var auditErr = new StringWriter();
                int auditExit = CliRunner.Run(new[] { "audit", auditFile, "--json" }, auditOut, auditErr);
                Assert.Equal(1, auditExit);
                Assert.Contains("circularReferenceCount", auditOut.ToString());

                // 2. jxls scrub (scrubs author metadata and applies Confidential sensitivity label)
                string scrubIn = Path.Combine(tempDir, "raw.xlsx");
                string scrubOut = Path.Combine(tempDir, "clean.xlsx");
                using (var wb = new XSSFWorkbook())
                {
                    wb.GetProperties().CoreProperties.Creator = "SecretAuthor";
                    wb.CreateSheet("Data").CreateRow(0).CreateCell(0).SetCellValue("Hello");
                    using var fs = File.Create(scrubIn);
                    wb.Write(fs);
                }

                var scrubStdout = new StringWriter();
                var scrubStderr = new StringWriter();
                int scrubExit = CliRunner.Run(new[] { "scrub", scrubIn, "--out", scrubOut, "--label", "Confidential" }, scrubStdout, scrubStderr);
                Assert.Equal(0, scrubExit);
                Assert.True(File.Exists(scrubOut));

                using (var zip = ZipFile.OpenRead(scrubOut))
                {
                    Assert.NotNull(zip.GetEntry("docProps/custom.xml"));
                }

                // 3. jxls batch (parallel template fill from JSON array into ZIP bundle)
                string tplPath = Path.Combine(tempDir, "tpl.xlsx");
                using (var wb = new XSSFWorkbook())
                {
                    var s = wb.CreateSheet("Invoice");
                    var cell = s.CreateRow(0).CreateCell(0);
                    cell.SetCellValue("Invoice ${id}: ${name}");
                    var cmt = s.CreateDrawingPatriarch().CreateCellComment(wb.GetCreationHelper().CreateClientAnchor());
                    cmt.String = wb.GetCreationHelper().CreateRichTextString("jx:area(lastCell=\"A1\")");
                    cell.CellComment = cmt;
                    using var fs = File.Create(tplPath);
                    wb.Write(fs);
                }

                string dataPath = Path.Combine(tempDir, "records.json");
                File.WriteAllText(dataPath, "[{\"id\":\"INV01\",\"name\":\"Alpha\"},{\"id\":\"INV02\",\"name\":\"Beta\"},{\"id\":\"INV03\",\"name\":\"Gamma\"}]");
                string zipPath = Path.Combine(tempDir, "bundle.zip");

                var batchStdout = new StringWriter();
                var batchStderr = new StringWriter();
                int batchExit = CliRunner.Run(
                    new[] { "batch", tplPath, "--data", dataPath, "--out", zipPath, "--parallel", "2", "--name-field", "id" },
                    batchStdout,
                    batchStderr);

                Assert.Equal(0, batchExit);
                Assert.True(File.Exists(zipPath));

                using (var zip = ZipFile.OpenRead(zipPath))
                {
                    Assert.Equal(3, zip.Entries.Count);
                    Assert.NotNull(zip.GetEntry("INV01.xlsx"));
                    Assert.NotNull(zip.GetEntry("INV02.xlsx"));
                    Assert.NotNull(zip.GetEntry("INV03.xlsx"));
                }
            }
            finally
            {
                try { Directory.Delete(tempDir, recursive: true); } catch { }
            }
        }
    }
}
