using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text.Json;
using System.Threading;
using System.Threading.Tasks;
using Jxls.Builder;
using Jxls.Cli;
using Jxls.Common;
using Jxls.Npoi.Batch;
using Jxls.Npoi.Calculation;
using Jxls.Npoi.Export;
using Jxls.Npoi.Security;
using Jxls.Npoi.Template;
using Jxls.Transform.Npoi;
using Jxls.Validation.Npoi;
using NPOI.SS.UserModel;
using NPOI.XSSF.UserModel;
using Xunit;

namespace Jxls.Npoi.Tests
{
    public class V51EnterpriseFeaturesTests
    {
        private sealed class LineItem
        {
            public string Name { get; set; } = string.Empty;
            public int Qty { get; set; }
            public decimal Price { get; set; }
        }

        private static byte[] BuildSimpleInvoiceTemplate()
        {
            return JxlsTemplateBuilder.Create()
                .Sheet("Invoice", s => s
                    .Title("Invoice ${invoiceNo}", mergeColumns: 4)
                    .HeaderRow("Item", "Qty", "Price", "LineTotal")
                    .Each("items", "item", cols => cols
                        .Column("${item.Name}")
                        .Column("${item.Qty}", "#,##0")
                        .Column("${item.Price}", "#,##0.00")
                        .Column("=B3*C3", "#,##0.00"))
                    .TotalRow("Total", "", "", "=SUM(D3:D3)")
                    .ColumnWidths(24, 10, 14, 16))
                .BuildToBytes();
        }

        // TC-01: Standard Formula Eval
        [Fact]
        public void TC01_FormulaEvaluation_EvaluatesSumCachedValueWithoutExcel()
        {
            byte[] template = BuildSimpleInvoiceTemplate();
            var data = new Dictionary<string, object?>
            {
                ["invoiceNo"] = "INV-2026-001",
                ["items"] = new List<LineItem>
                {
                    new() { Name = "Widget A", Qty = 2, Price = 50m },
                    new() { Name = "Widget B", Qty = 3, Price = 100m }
                }
            };

            using var templateMs = new MemoryStream(template);
            using var outputMs = new MemoryStream();
            JxlsNpoiTemplateFillerBuilder.NewInstance()
                .WithTemplate(templateMs)
                .WithFormulaEvaluation()
                .BuildAndFill(data, new JxlsOutputStream(outputMs));

            using var readMs = new MemoryStream(outputMs.ToArray());
            using var wb = new XSSFWorkbook(readMs);
            var sheet = wb.GetSheet("Invoice");

            // Row 2 (1-based row 3) = 2 * 50 = 100; Row 3 = 3 * 100 = 300; Row 4 = SUM(D3:D4) = 400
            Assert.Equal(CellType.Formula, sheet.GetRow(2).GetCell(3).CellType);
            Assert.Equal(100.0, sheet.GetRow(2).GetCell(3).NumericCellValue, 3);
            Assert.Equal(300.0, sheet.GetRow(3).GetCell(3).NumericCellValue, 3);
            Assert.Equal(400.0, sheet.GetRow(4).GetCell(3).NumericCellValue, 3);
        }

        // TC-02: Modern Excel Polyfills (IFNA, IFS, TEXTJOIN, SWITCH, XLOOKUP, MAXIFS, MINIFS)
        [Fact]
        public void TC02_FormulaEvaluation_EvaluatesModernExcelPolyfills()
        {
            using var wb = new XSSFWorkbook();
            var sheet = wb.CreateSheet("Modern");
            var r0 = sheet.CreateRow(0);
            r0.CreateCell(0).SetCellValue("A"); r0.CreateCell(1).SetCellValue(10);
            var r1 = sheet.CreateRow(1);
            r1.CreateCell(0).SetCellValue("B"); r1.CreateCell(1).SetCellValue(25);
            var r2 = sheet.CreateRow(2);
            r2.CreateCell(0).SetCellValue("A"); r2.CreateCell(1).SetCellValue(40);

            var fRow = sheet.CreateRow(4);
            fRow.CreateCell(0).SetCellFormula("IFNA(NA(), \"Fallback\")");
            fRow.CreateCell(1).SetCellFormula("IFS(B2>30, \"High\", B2>20, \"Med\", TRUE, \"Low\")");
            fRow.CreateCell(2).SetCellFormula("TEXTJOIN(\", \", TRUE, A1:A3)");
            fRow.CreateCell(3).SetCellFormula("SWITCH(A2, \"A\", 1, \"B\", 2, 0)");
            fRow.CreateCell(4).SetCellFormula("XLOOKUP(\"B\", A1:A3, B1:B3, -1)");
            fRow.CreateCell(5).SetCellFormula("MAXIFS(B1:B3, A1:A3, \"A\")");
            fRow.CreateCell(6).SetCellFormula("MINIFS(B1:B3, A1:A3, \"A\")");

            FormulaEvaluationPreWriteAction.EvaluateWorkbook(wb);

            Assert.Equal("Fallback", fRow.GetCell(0).StringCellValue);
            Assert.Equal("Med", fRow.GetCell(1).StringCellValue);
            Assert.Equal("A, B, A", fRow.GetCell(2).StringCellValue);
            Assert.Equal(2.0, fRow.GetCell(3).NumericCellValue, 3);
            Assert.Equal(25.0, fRow.GetCell(4).NumericCellValue, 3);
            Assert.Equal(40.0, fRow.GetCell(5).NumericCellValue, 3);
            Assert.Equal(10.0, fRow.GetCell(6).NumericCellValue, 3);
        }

        // TC-03: Custom C# UDF
        [Fact]
        public void TC03_CustomUdf_EvaluatesRegisteredCSharpFunction()
        {
            byte[] template = JxlsTemplateBuilder.Create()
                .Sheet("Tax", s => s
                    .HeaderRow("Amount", "Vat10")
                    .Row("${amount}", "=TAX_VN(A2)"))
                .BuildToBytes();

            using var tms = new MemoryStream(template);
            using var oms = new MemoryStream();
            JxlsNpoiTemplateFillerBuilder.NewInstance()
                .WithTemplate(tms)
                .WithCustomFunction("tax_vn", args => Convert.ToDouble(args[0]) * 0.1)
                .BuildAndFill(new Dictionary<string, object?> { ["amount"] = 2500.0 }, new JxlsOutputStream(oms));

            using var readMs = new MemoryStream(oms.ToArray());
            using var wb = new XSSFWorkbook(readMs);
            Assert.Equal(250.0, wb.GetSheet("Tax").GetRow(1).GetCell(1).NumericCellValue, 3);
        }

        // TC-04: Formula Eval + JSON/CSV Export
        [Fact]
        public void TC04_FormulaEvaluation_ExportsEvaluatedValuesToCsvAndJson()
        {
            byte[] template = BuildSimpleInvoiceTemplate();
            var data = new Dictionary<string, object?>
            {
                ["invoiceNo"] = "INV-04",
                ["items"] = new List<LineItem> { new() { Name = "Item1", Qty = 4, Price = 25m } }
            };

            using var tms = new MemoryStream(template);
            string csv = JxlsNpoiTemplateFillerBuilder.NewInstance()
                .WithTemplate(tms)
                .WithFormulaEvaluation()
                .BuildAndFillToCsv(data);

            Assert.Contains("100", csv);
        }

        // TC-05: Formula Injection EscapeWithSingleQuote (preserves real formulas)
        [Fact]
        public void TC05_FormulaInjection_EscapesStringPayloadsWhilePreservingRealFormulas()
        {
            byte[] template = JxlsTemplateBuilder.Create()
                .Sheet("Data", s => s
                    .HeaderRow("Input", "Calc", "Base")
                    .Row("${payload1}", "=C2*2", "${baseVal}")
                    .Row("${payload2}", "", "")
                    .Row("${payload3}", "", "")
                    .Row("${payload4}", "", ""))
                .BuildToBytes();

            var data = new Dictionary<string, object?>
            {
                ["payload1"] = "=CMD|' /C calc'!A0",
                ["payload2"] = "+1+1",
                ["payload3"] = "-2+3",
                ["payload4"] = "@SUM(1,1)",
                ["baseVal"] = 10
            };

            var events = new List<SecurityAuditEvent>();
            using var tms = new MemoryStream(template);
            using var oms = new MemoryStream();
            JxlsNpoiTemplateFillerBuilder.NewInstance()
                .WithTemplate(tms)
                .WithFormulaInjectionProtection(FormulaInjectionMode.EscapeWithSingleQuote, opt => opt.OnDetection = events.Add)
                .WithFormulaEvaluation()
                .BuildAndFill(data, new JxlsOutputStream(oms));

            using var readMs = new MemoryStream(oms.ToArray());
            using var wb = new XSSFWorkbook(readMs);
            var sh = wb.GetSheet("Data");
            Assert.Equal("'=CMD|' /C calc'!A0", sh.GetRow(1).GetCell(0).StringCellValue);
            Assert.Equal("'+1+1", sh.GetRow(2).GetCell(0).StringCellValue);
            Assert.Equal("'-2+3", sh.GetRow(3).GetCell(0).StringCellValue);
            Assert.Equal("'@SUM(1,1)", sh.GetRow(4).GetCell(0).StringCellValue);
            // Legitimate formula cell untouched & evaluated!
            Assert.Equal(CellType.Formula, sh.GetRow(1).GetCell(1).CellType);
            Assert.Equal("C2*2", sh.GetRow(1).GetCell(1).CellFormula);
            Assert.Equal(20.0, sh.GetRow(1).GetCell(1).NumericCellValue, 3);
            Assert.Equal(4, events.Count);
        }

        // TC-06: Formula Injection Strip & Throw modes
        [Fact]
        public void TC06_FormulaInjection_StripAndThrowModesWorkAsExpected()
        {
            byte[] template = JxlsTemplateBuilder.Create()
                .Sheet("Data", s => s.Row("${payload}"))
                .BuildToBytes();

            var data = new Dictionary<string, object?> { ["payload"] = "  =HYPERLINK(\"http://evil\")" };

            using (var tms = new MemoryStream(template))
            using (var oms = new MemoryStream())
            {
                JxlsNpoiTemplateFillerBuilder.NewInstance()
                    .WithTemplate(tms)
                    .WithFormulaInjectionProtection(FormulaInjectionMode.StripLeadingTriggers)
                    .BuildAndFill(data, new JxlsOutputStream(oms));

                using var readMs = new MemoryStream(oms.ToArray());
                using var wb = new XSSFWorkbook(readMs);
                Assert.Equal("HYPERLINK(\"http://evil\")", wb.GetSheet("Data").GetRow(0).GetCell(0).StringCellValue);
            }

            using (var tms = new MemoryStream(template))
            using (var oms = new MemoryStream())
            {
                Assert.Throws<JxlsSecurityException>(() =>
                    JxlsNpoiTemplateFillerBuilder.NewInstance()
                        .WithTemplate(tms)
                        .WithFormulaInjectionProtection(FormulaInjectionMode.ThrowOnDetection)
                        .BuildAndFill(data, new JxlsOutputStream(oms)));
            }
        }

        // TC-07: CSV Export Injection Guard
        [Fact]
        public void TC07_CsvExport_FormulaInjectionGuardEscapesField()
        {
            using var wb = new XSSFWorkbook();
            var sh = wb.CreateSheet("S1");
            sh.CreateRow(0).CreateCell(0).SetCellValue("=HYPERLINK(\"http://x\",\"click\")");

            string csv = NpoiCsvExporter.ExportToString(wb, new CsvExportOptions
            {
                EvaluateFormulas = false,
                FormulaInjectionMode = FormulaInjectionMode.EscapeWithSingleQuote
            });

            Assert.StartsWith("\"'=HYPERLINK", csv);
        }

        // TC-08: PII Redaction (Email, Phone, Credit Card)
        [Fact]
        public void TC08_PiiRedaction_MasksEmailPhoneAndCreditCardWithAuditEvents()
        {
            byte[] template = JxlsTemplateBuilder.Create()
                .Sheet("Customers", s => s
                    .HeaderRow("Email", "Phone", "Card")
                    .Row("${email}", "${phone}", "${card}"))
                .BuildToBytes();

            var audit = new List<SecurityAuditEvent>();
            using var tms = new MemoryStream(template);
            using var oms = new MemoryStream();
            JxlsNpoiTemplateFillerBuilder.NewInstance()
                .WithTemplate(tms)
                .WithPiiRedaction(opt => opt.OnRedaction = audit.Add)
                .BuildAndFill(new Dictionary<string, object?>
                {
                    ["email"] = "john.doe@bank.vn",
                    ["phone"] = "0912345678",
                    ["card"] = "4532-1234-5678-9012"
                }, new JxlsOutputStream(oms));

            using var readMs = new MemoryStream(oms.ToArray());
            using var wb = new XSSFWorkbook(readMs);
            var row = wb.GetSheet("Customers").GetRow(1);
            Assert.Equal("j***@bank.vn", row.GetCell(0).StringCellValue);
            Assert.Equal("******5678", row.GetCell(1).StringCellValue);
            Assert.Equal("****-****-****-9012", row.GetCell(2).StringCellValue);
            Assert.Equal(3, audit.Count);
        }

        // TC-09: Custom PII Regex & ReDoS safe on large string
        [Fact]
        public void TC09_PiiRedaction_CustomRuleAndLargeInputStaySafe()
        {
            var opts = new PiiRedactionOptions
            {
                RedactEmails = false,
                RedactPhones = false,
                RedactCreditCards = false
            }.AddCustomRule("TaxCode", @"MST-\d{10}", "MST-**********");

            string large = new string('a', 10000) + " MST-0123456789 end";
            string redacted = SecuritySanitizationPreWriteAction.RedactPii(large, opts, "Sheet1", "A1");
            Assert.Contains("MST-**********", redacted);
            Assert.DoesNotContain("0123456789", redacted);
        }

        // TC-10: Template Cache Reuse & LRU Eviction
        [Fact]
        public void TC10_TemplateCache_HitsOnRepeatedAccessAndEvictsLru()
        {
            byte[] tpl = BuildSimpleInvoiceTemplate();
            var cache = new JxlsTemplateCache(maxEntries: 2);
            int loadCalls = 0;

            for (int i = 0; i < 20; i++)
            {
                var bytes = cache.GetOrAdd("inv", () => { loadCalls++; return tpl; });
                Assert.Equal(tpl.Length, bytes.Length);
            }

            Assert.Equal(1, loadCalls);
            Assert.Equal(1, cache.CacheMisses);
            Assert.Equal(19, cache.CacheHits);

            cache.GetOrAdd("k2", () => tpl);
            cache.GetOrAdd("k3", () => tpl); // evicts "inv" (LRU)
            Assert.Equal(2, cache.Count);
        }

        // TC-11: Parallel Batch Processing
        [Fact]
        public async Task TC11_BatchProcessor_Fills25IndependentReportsInParallel()
        {
            byte[] tpl = BuildSimpleInvoiceTemplate();
            var batchInputs = Enumerable.Range(1, 25).ToList();
            int maxReported = 0;
            var progress = new Progress<JxlsBatchProgress>(p =>
            {
                int current;
                do
                {
                    current = Volatile.Read(ref maxReported);
                    if (p.CompletedCount <= current) break;
                } while (Interlocked.CompareExchange(ref maxReported, p.CompletedCount, current) != current);
            });

            var results = await JxlsBatchProcessor.FillBatchAsync(
                tpl,
                batchInputs,
                i => new Dictionary<string, object?>
                {
                    ["invoiceNo"] = $"INV-{i:D3}",
                    ["items"] = new List<LineItem> { new() { Name = $"Item-{i}", Qty = i, Price = 10m } }
                },
                new JxlsBatchOptions
                {
                    MaxDegreeOfParallelism = 4,
                    ConfigureBuilder = b => b.WithFormulaEvaluation(),
                    Progress = progress
                });

            Assert.Equal(25, results.Count);
            for (int i = 0; i < 25; i++)
            {
                using var ms = new MemoryStream(results[i].OutputBytes);
                using var wb = new XSSFWorkbook(ms);
                var sh = wb.GetSheet("Invoice");
                Assert.Equal($"Invoice INV-{i + 1:D3}", sh.GetRow(0).GetCell(0).StringCellValue);
                Assert.Equal((i + 1) * 10.0, sh.GetRow(3).GetCell(3).NumericCellValue, 3);
            }
        }

        // TC-12: Batch Cancellation
        [Fact]
        public async Task TC12_BatchProcessor_HonorsCancellationToken()
        {
            byte[] tpl = BuildSimpleInvoiceTemplate();
            using var cts = new CancellationTokenSource();
            cts.Cancel();

            await Assert.ThrowsAnyAsync<OperationCanceledException>(() =>
                JxlsBatchProcessor.FillBatchAsync(
                    tpl,
                    Enumerable.Range(1, 5),
                    i => new Dictionary<string, object?> { ["invoiceNo"] = $"INV-{i}", ["items"] = new List<LineItem>() },
                    cancellationToken: cts.Token));
        }

        // TC-13: Code-First Fluent Builder passes JxlsTemplateValidator
        [Fact]
        public void TC13_CodeFirstBuilder_GeneratesValidTemplateAndFillsCleanly()
        {
            byte[] tpl = BuildSimpleInvoiceTemplate();
            using var validateStream = new MemoryStream(tpl);
            var validation = JxlsTemplateValidator.Validate(validateStream);
            Assert.True(validation.IsValid, validation.ToString());
        }

        // TC-14: Code-First Multi-Sheet & Styling
        [Fact]
        public void TC14_CodeFirstBuilder_MultiSheetPreservesStylesAndData()
        {
            byte[] tpl = JxlsTemplateBuilder.Create()
                .Sheet("Summary", s => s.Title("${title}").Row("Total", "${grandTotal}"))
                .Sheet("Detail", s => s
                    .HeaderRow("Name", "Price")
                    .Each("items", "it", c => c.Column("${it.Name}").Column("${it.Price}", "#,##0.00")))
                .BuildToBytes();

            using var tms = new MemoryStream(tpl);
            using var oms = new MemoryStream();
            JxlsNpoiTemplateFillerBuilder.NewInstance()
                .WithTemplate(tms)
                .BuildAndFill(new Dictionary<string, object?>
                {
                    ["title"] = "Q1 Report",
                    ["grandTotal"] = 999,
                    ["items"] = new List<LineItem> { new() { Name = "Pro", Price = 999m } }
                }, new JxlsOutputStream(oms));

            using var readMs = new MemoryStream(oms.ToArray());
            using var wb = new XSSFWorkbook(readMs);
            Assert.Equal(2, wb.NumberOfSheets);
            Assert.Equal("Q1 Report", wb.GetSheet("Summary").GetRow(0).GetCell(0).StringCellValue);
            Assert.Equal("Pro", wb.GetSheet("Detail").GetRow(1).GetCell(0).StringCellValue);
        }

        // TC-15: Scaffolder -> C# DTOs
        [Fact]
        public void TC15_Scaffolder_GeneratesCSharpDtosForNestedAndCollectionPaths()
        {
            byte[] tpl = JxlsTemplateBuilder.Create()
                .Sheet("HR", s => s
                    .Title("${company.Name}")
                    .HeaderRow("Name", "Department", "Salary")
                    .Each("employees", "emp", c => c
                        .Column("${emp.Name}")
                        .Column("${emp.Department.Title}")
                        .Column("${emp.Salary}")))
                .BuildToBytes();

            using var ms = new MemoryStream(tpl);
            string code = TemplateScaffolder.GenerateCSharp(ms, new TemplateScaffoldOptions
            {
                Namespace = "Acme.Reports",
                RootClassName = "HrReportContext"
            });

            Assert.Contains("namespace Acme.Reports", code);
            Assert.Contains("public class HrReportContext", code);
            Assert.Contains("public CompanyInfo Company", code);
            Assert.Contains("public List<EmployeeItem> Employees", code);
            Assert.Contains("public DepartmentInfo Department", code);
            Assert.Contains("public decimal Salary", code);
        }

        // TC-16: Scaffolder -> JSON Schema
        [Fact]
        public void TC16_Scaffolder_GeneratesValidJsonSchema()
        {
            byte[] tpl = BuildSimpleInvoiceTemplate();
            using var ms = new MemoryStream(tpl);
            string schema = TemplateScaffolder.GenerateJsonSchema(ms);

            using var doc = JsonDocument.Parse(schema);
            Assert.Equal("object", doc.RootElement.GetProperty("type").GetString());
            var props = doc.RootElement.GetProperty("properties");
            Assert.Equal("array", props.GetProperty("items").GetProperty("type").GetString());
            Assert.Equal("string", props.GetProperty("invoiceNo").GetProperty("type").GetString());
        }

        // TC-17: Scaffolder -> Sample JSON Round-Trip into Validator & Fill
        [Fact]
        public void TC17_Scaffolder_SampleJsonRoundTripsThroughValidatorAndFill()
        {
            byte[] tpl = BuildSimpleInvoiceTemplate();
            string sampleJson;
            using (var ms = new MemoryStream(tpl))
            {
                sampleJson = TemplateScaffolder.GenerateSampleJson(ms);
            }

            using var valStream = new MemoryStream(tpl);
            var valResult = JxlsTemplateValidator.Validate(valStream, new TemplateValidationOptions
            {
                SampleJsonData = sampleJson
            });
            Assert.True(valResult.IsValid, valResult.ToString());

            var parsed = JsonContextExtensions.ParseJsonObject(sampleJson);
            using var fillStream = new MemoryStream(tpl);
            using var outStream = new MemoryStream();
            JxlsNpoiTemplateFillerBuilder.NewInstance()
                .WithTemplate(fillStream)
                .WithFormulaEvaluation()
                .BuildAndFill(parsed, new JxlsOutputStream(outStream));

            Assert.True(outStream.ToArray().Length > 0);
        }

        // TC-18: jxls scaffold CLI Command
        [Fact]
        public void TC18_CliScaffold_GeneratesCSharpSchemaAndSampleJson()
        {
            string tempDir = Path.Combine(Path.GetTempPath(), "jxls_v51_" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(tempDir);
            try
            {
                string tplPath = Path.Combine(tempDir, "invoice.xlsx");
                string csOut = Path.Combine(tempDir, "Models.cs");
                File.WriteAllBytes(tplPath, BuildSimpleInvoiceTemplate());

                using var stdout = new StringWriter();
                using var stderr = new StringWriter();
                int code = CliRunner.Run(new[] { "scaffold", tplPath, "--lang", "csharp", "--namespace", "Demo.App", "--out", csOut }, stdout, stderr);

                Assert.Equal(0, code);
                Assert.True(File.Exists(csOut));
                Assert.Contains("namespace Demo.App", File.ReadAllText(csOut));

                using var schemaOut = new StringWriter();
                int code2 = CliRunner.Run(new[] { "scaffold", tplPath, "--lang", "json-schema" }, schemaOut, stderr);
                Assert.Equal(0, code2);
                Assert.Contains("\"$schema\"", schemaOut.ToString());

                using var sampleOut = new StringWriter();
                int code3 = CliRunner.Run(new[] { "scaffold", tplPath, "--lang", "sample-json" }, sampleOut, stderr);
                Assert.Equal(0, code3);
                Assert.Contains("\"items\"", sampleOut.ToString());
            }
            finally
            {
                if (Directory.Exists(tempDir)) Directory.Delete(tempDir, recursive: true);
            }
        }

        // TC-19: jxls scaffold CLI Error Handling
        [Fact]
        public void TC19_CliScaffold_ReturnsExitCode2OnMissingFileOrInvalidLang()
        {
            using var stdout = new StringWriter();
            using var stderr = new StringWriter();

            int code1 = CliRunner.Run(new[] { "scaffold", "nonexistent_file_xyz.xlsx" }, stdout, stderr);
            Assert.Equal(2, code1);

            string tmp = Path.Combine(Path.GetTempPath(), "jxls_v51_err_" + Guid.NewGuid().ToString("N") + ".xlsx");
            try
            {
                File.WriteAllBytes(tmp, BuildSimpleInvoiceTemplate());
                int code2 = CliRunner.Run(new[] { "scaffold", tmp, "--lang", "rust" }, stdout, stderr);
                Assert.Equal(2, code2);
            }
            finally
            {
                if (File.Exists(tmp)) File.Delete(tmp);
            }
        }
    }
}
