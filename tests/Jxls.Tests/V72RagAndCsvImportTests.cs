using System;
using System.IO;
using System.Linq;
using System.Text.Json;
using Jxls.Npoi.Export;
using Jxls.Npoi.Reader.Import;
using NPOI.SS.UserModel;
using NPOI.XSSF.UserModel;
using Xunit;

namespace Jxls.Tests
{
    public class V72RagAndCsvImportTests
    {
        [Fact]
        public void TC09_RagChunkExporter_PreservesHeadersMetadataAndFormulasAcrossChunks()
        {
            using var wb = new XSSFWorkbook();
            var sheet = wb.CreateSheet("Transactions");
            var h = sheet.CreateRow(0);
            h.CreateCell(0).SetCellValue("TxId");
            h.CreateCell(1).SetCellValue("Customer");
            h.CreateCell(2).SetCellValue("Amount");

            for (int i = 1; i <= 60; i++)
            {
                var r = sheet.CreateRow(i);
                r.CreateCell(0).SetCellValue($"TX-{i:D4}");
                r.CreateCell(1).SetCellValue($"Customer Enterprise {i}");
                if (i == 60)
                    r.CreateCell(2).SetCellFormula("SUM(C2:C60)");
                else
                    r.CreateCell(2).SetCellValue(i * 12.5);
            }

            var chunks = NpoiRagChunkExporter.Export(wb, new RagChunkOptions
            {
                MaxCharsPerChunk = 600,
                IncludeFormulaMetadata = true
            });

            Assert.True(chunks.Count >= 3, $"Expected multiple chunks for 60 rows, got {chunks.Count}");
            foreach (var chunk in chunks)
            {
                Assert.Equal("Transactions", chunk.SheetName);
                Assert.Contains("## Sheet: Transactions", chunk.Content);
                Assert.Contains("| TxId | Customer | Amount |", chunk.Content);
                Assert.True(chunk.EstimatedTokens > 0);
                Assert.Equal("Transactions", chunk.Metadata["sheet"]);
            }

            // Last chunk should include formula metadata
            var lastChunk = chunks.Last();
            Assert.Equal("true", lastChunk.Metadata["hasFormulas"]);
            Assert.Contains("Formulas:", lastChunk.Content);
        }

        [Fact]
        public void TC09_NdjsonExporter_EmitsValidTypedJsonLines()
        {
            using var wb = new XSSFWorkbook();
            var s = wb.CreateSheet("Orders");
            var h = s.CreateRow(0);
            h.CreateCell(0).SetCellValue("Id");
            h.CreateCell(1).SetCellValue("Active");
            h.CreateCell(2).SetCellValue("Total");

            var r1 = s.CreateRow(1);
            r1.CreateCell(0).SetCellValue("ORD-1");
            r1.CreateCell(1).SetCellValue(true);
            r1.CreateCell(2).SetCellValue(250.75);

            var r2 = s.CreateRow(2);
            r2.CreateCell(0).SetCellValue("ORD-2");
            r2.CreateCell(1).SetCellValue(false);
            r2.CreateCell(2).SetCellValue(99.0);

            string ndjson = NpoiNdjsonExporter.ExportToString(wb, new NdjsonExportOptions { IncludeSheetNameProperty = true });
            var lines = ndjson.Split(new[] { '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries);
            Assert.Equal(2, lines.Length);

            using var doc1 = JsonDocument.Parse(lines[0]);
            Assert.Equal("Orders", doc1.RootElement.GetProperty("_sheet").GetString());
            Assert.Equal("ORD-1", doc1.RootElement.GetProperty("Id").GetString());
            Assert.True(doc1.RootElement.GetProperty("Active").GetBoolean());
            Assert.Equal(250.75, doc1.RootElement.GetProperty("Total").GetDouble(), 5);
        }

        [Fact]
        public void TC09_CsvTypeInferredImporter_DetectsDelimiterInfersTypesAndPreventsFormulaInjection()
        {
            string csv =
                "Name;Price;OrderDate;Active;Notes\n" +
                "\"Acme, Inc.\";\"$1,250.50\";2026-05-15;true;\"=HYPERLINK(\"\"http://evil\"\")\"\n" +
                "Beta Corp;€99.95;2026-06-01;false;Regular note\n";

            var result = CsvTypeInferredImporter.ReadRows(csv);

            Assert.Equal(';', result.DetectedDelimiter);
            Assert.Equal(2, result.Rows.Count);
            Assert.Equal("Acme, Inc.", result.Rows[0]["Name"]);
            Assert.Equal(1250.50m, Assert.IsType<decimal>(result.Rows[0]["Price"]));
            Assert.Equal(new DateTime(2026, 5, 15, 0, 0, 0, DateTimeKind.Utc), Assert.IsType<DateTime>(result.Rows[0]["OrderDate"]));
            Assert.True(Assert.IsType<bool>(result.Rows[0]["Active"]));

            // CWE-1236 formula injection neutralized with leading apostrophe
            string notes0 = Assert.IsType<string>(result.Rows[0]["Notes"]);
            Assert.StartsWith("'=HYPERLINK", notes0);

            // Direct import to typed XSSFWorkbook
            using var wb = CsvTypeInferredImporter.ImportToWorkbook(csv, new CsvImportOptions { SheetName = "Imported" });
            var sheet = wb.GetSheet("Imported");
            Assert.NotNull(sheet);
            Assert.Equal("Name", sheet.GetRow(0).GetCell(0).StringCellValue);
            Assert.Equal(1250.50, sheet.GetRow(1).GetCell(1).NumericCellValue, 5);
            Assert.True(DateUtil.IsCellDateFormatted(sheet.GetRow(1).GetCell(2)));
            Assert.True(sheet.GetRow(1).GetCell(3).BooleanCellValue);
        }
    }
}
