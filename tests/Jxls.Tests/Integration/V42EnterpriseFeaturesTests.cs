using System;
using System.Collections.Generic;
using System.Data;
using System.IO;
using System.IO.Compression;
using System.Runtime.CompilerServices;
using System.Text.Json;
using System.Threading;
using System.Threading.Tasks;
using Jxls.Builder;
using Jxls.Common;
using Jxls.Npoi.Composition;
using Jxls.Npoi.Export;
using Jxls.Transform.Npoi;
using Jxls.Validation.Npoi;
using NPOI.OOXML.XSSF.UserModel;
using NPOI.SS.UserModel;
using NPOI.SS.Util;
using NPOI.XSSF.UserModel;
using Xunit;

namespace Jxls.Tests.Integration
{
    public class V42EnterpriseFeaturesTests
    {
        public sealed class ProductRow
        {
            public string Name { get; set; } = string.Empty;
            public decimal Price { get; set; }
            public bool InStock { get; set; }
        }

        // TC-09: Multi-Format HTML Export (merged cells, fill color, bold, XSS escaping)
        [Fact]
        public void HtmlExporter_PreservesMergedCellsStylesAndEscapesXss()
        {
            using var wb = new XSSFWorkbook();
            var sheet = wb.CreateSheet("Summary");

            var titleStyle = (XSSFCellStyle)wb.CreateCellStyle();
            titleStyle.FillPattern = FillPattern.SolidForeground;
            var bg = new XSSFColor((IIndexedColorMap?)null);
            bg.SetRgb(new byte[] { 0x15, 0x65, 0xC0 });
            titleStyle.SetFillForegroundColor(bg);
            var boldFont = wb.CreateFont();
            boldFont.IsBold = true;
            titleStyle.SetFont(boldFont);

            var r0 = sheet.CreateRow(0);
            var c0 = r0.CreateCell(0);
            c0.SetCellValue("Q4 Report <script>alert(1)</script>");
            c0.CellStyle = titleStyle;
            r0.CreateCell(1);
            sheet.AddMergedRegion(new CellRangeAddress(0, 0, 0, 1));

            var r1 = sheet.CreateRow(1);
            r1.CreateCell(0).SetCellValue("Item A");
            r1.CreateCell(1).SetCellValue(1250.5);

            string html = NpoiHtmlExporter.ExportToString(wb, new HtmlExportOptions { StandaloneDocument = true });

            Assert.Contains("colspan=\"2\"", html);
            Assert.Contains("background-color:#1565C0", html);
            Assert.Contains("font-weight:bold", html);
            Assert.Contains("&lt;script&gt;alert(1)&lt;/script&gt;", html);
            Assert.DoesNotContain("<script>alert(1)</script>", html);
        }

        // TC-10: Multi-Format CSV, JSON, and Markdown Export
        [Fact]
        public void MultiFormatExporters_CsvJsonMarkdown_HandleSpecialCharsAndTypes()
        {
            byte[] templateBytes;
            using (var ms = BuildProductTemplate()) templateBytes = ms.ToArray();

            var data = new Dictionary<string, object?>
            {
                ["items"] = new List<ProductRow>
                {
                    new() { Name = "Widget, \"Pro\" | v2", Price = 49.95m, InStock = true },
                    new() { Name = "Gadget Basic", Price = 12.00m, InStock = false }
                }
            };

            string csv;
            using (var t1 = new MemoryStream(templateBytes))
                csv = JxlsNpoiTemplateFillerBuilder.NewInstance().WithTemplate(t1).BuildAndFillToCsv(data);
            Assert.Contains("\"Widget, \"\"Pro\"\" | v2\",49.95,TRUE", csv);
            Assert.Contains("Gadget Basic,12,FALSE", csv);

            string json;
            using (var t2 = new MemoryStream(templateBytes))
                json = JxlsNpoiTemplateFillerBuilder.NewInstance().WithTemplate(t2).BuildAndFillToJson(data);
            using var doc = JsonDocument.Parse(json);
            Assert.Equal(2, doc.RootElement.GetArrayLength());
            Assert.Equal("Widget, \"Pro\" | v2", doc.RootElement[0].GetProperty("Name").GetString());
            Assert.Equal(49.95, doc.RootElement[0].GetProperty("Price").GetDouble(), 2);
            Assert.True(doc.RootElement[0].GetProperty("InStock").GetBoolean());
            Assert.False(doc.RootElement[1].GetProperty("InStock").GetBoolean());

            string md;
            using (var t3 = new MemoryStream(templateBytes))
                md = JxlsNpoiTemplateFillerBuilder.NewInstance().WithTemplate(t3).BuildAndFillToMarkdown(data);
            Assert.Contains("| Name | Price | InStock |", md);
            Assert.Contains("Widget, \"Pro\" \\| v2", md);
            Assert.Contains("---:", md); // numeric column right-aligned
        }

        // TC-11: Workbook Composer Merge (3 workbooks with conflicting sheet names)
        [Fact]
        public void WorkbookComposer_Merge_DeduplicatesSheetNamesAndPreservesMergedRegions()
        {
            byte[] wb1 = CreateSingleSheetWorkbook("Report", "Jan", 100);
            byte[] wb2 = CreateSingleSheetWorkbook("Report", "Feb", 200);
            byte[] wb3 = CreateSingleSheetWorkbook("Report", "Mar", 300);

            using var s1 = new MemoryStream(wb1);
            using var s2 = new MemoryStream(wb2);
            using var s3 = new MemoryStream(wb3);

            byte[] merged = JxlsWorkbookComposer.MergeToBytes(new Stream[] { s1, s2, s3 });

            using var mergedMs = new MemoryStream(merged);
            using var outWb = new XSSFWorkbook(mergedMs);
            Assert.Equal(3, outWb.NumberOfSheets);
            Assert.Equal("Report", outWb.GetSheetName(0));
            Assert.Equal("Report (2)", outWb.GetSheetName(1));
            Assert.Equal("Report (3)", outWb.GetSheetName(2));
            Assert.Equal("Feb", outWb.GetSheetAt(1).GetRow(1).GetCell(0).StringCellValue);
            Assert.Equal(1, outWb.GetSheetAt(0).NumMergedRegions);
        }

        // TC-12: Workbook Composer SplitToZip
        [Fact]
        public void WorkbookComposer_SplitToZip_CreatesValidArchiveWithOneXlsxPerSheet()
        {
            using var multiMs = new MemoryStream();
            using (var wb = new XSSFWorkbook())
            {
                foreach (var dept in new[] { "HR", "Engineering", "Sales", "Finance" })
                {
                    var s = wb.CreateSheet(dept);
                    s.CreateRow(0).CreateCell(0).SetCellValue($"Dept: {dept}");
                }
                wb.Write(multiMs, leaveOpen: true);
            }
            multiMs.Position = 0;

            using var zipMs = new MemoryStream();
            JxlsWorkbookComposer.SplitToZip(multiMs, zipMs);

            zipMs.Position = 0;
            using var archive = new ZipArchive(zipMs, ZipArchiveMode.Read);
            Assert.Equal(4, archive.Entries.Count);

            var engEntry = archive.GetEntry("Engineering.xlsx");
            Assert.NotNull(engEntry);
            using var entryMs = new MemoryStream();
            using (var es = engEntry!.Open()) es.CopyTo(entryMs);
            entryMs.Position = 0;
            using var engWb = new XSSFWorkbook(entryMs);
            Assert.Single(new[] { engWb.NumberOfSheets });
            Assert.Equal(1, engWb.NumberOfSheets);
            Assert.Equal("Dept: Engineering", engWb.GetSheetAt(0).GetRow(0).GetCell(0).StringCellValue);
        }

        // TC-13: Zero-Buffering Streaming (IDataReader & IAsyncEnumerable<T> + CancellationToken)
        [Fact]
        public async Task StreamingBinding_DataReaderAndAsyncEnumerable_StreamsAndHonorsCancellation()
        {
            // 1. IDataReader streaming
            using var template1 = BuildProductTemplate();
            var dt = new DataTable();
            dt.Columns.Add("Name", typeof(string));
            dt.Columns.Add("Price", typeof(decimal));
            dt.Columns.Add("InStock", typeof(bool));
            for (int i = 1; i <= 250; i++)
            {
                dt.Rows.Add($"ReaderItem-{i}", i * 1.5m, i % 2 == 0);
            }

            using var readerOut = new MemoryStream();
            using (var reader = dt.CreateDataReader())
            {
                var filler = JxlsNpoiTemplateFillerBuilder.NewInstance()
                    .WithTemplate(template1)
                    .WithStreaming(JxlsStreaming.StreamingOn)
                    .Build();
                await filler.FillFromDataReaderAsync("items", reader, new JxlsOutputStream(readerOut));
            }

            using (var ms = new MemoryStream(readerOut.ToArray()))
            using (var wb = new XSSFWorkbook(ms))
            {
                Assert.Equal("ReaderItem-1", wb.GetSheetAt(0).GetRow(1).GetCell(0).StringCellValue);
                Assert.Equal("ReaderItem-250", wb.GetSheetAt(0).GetRow(250).GetCell(0).StringCellValue);
            }

            // 2. IAsyncEnumerable<T> streaming
            using var template2 = BuildProductTemplate();
            using var asyncOut = new MemoryStream();
            var asyncFiller = JxlsNpoiTemplateFillerBuilder.NewInstance()
                .WithTemplate(template2)
                .WithStreaming(JxlsStreaming.StreamingOn)
                .Build();
            await asyncFiller.FillStreamingAsync("items", GenerateProductsAsync(120), new JxlsOutputStream(asyncOut));

            using (var ms = new MemoryStream(asyncOut.ToArray()))
            using (var wb = new XSSFWorkbook(ms))
            {
                Assert.Equal("Async-1", wb.GetSheetAt(0).GetRow(1).GetCell(0).StringCellValue);
                Assert.Equal("Async-120", wb.GetSheetAt(0).GetRow(120).GetCell(0).StringCellValue);
            }

            // 3. CancellationToken honors cancellation cleanly
            using var template3 = BuildProductTemplate();
            using var cts = new CancellationTokenSource();
            cts.Cancel();
            using var cancelOut = new MemoryStream();
            var cancelFiller = JxlsNpoiTemplateFillerBuilder.NewInstance().WithTemplate(template3).Build();
            await Assert.ThrowsAnyAsync<OperationCanceledException>(() =>
                cancelFiller.FillStreamingAsync("items", GenerateProductsAsync(50, cts.Token), new JxlsOutputStream(cancelOut), cancellationToken: cts.Token));
        }

        // TC-14: Dynamic Data Validation (jx:validation — long list > 255 chars spills to hidden sheet + INDIRECT)
        [Fact]
        public void ValidationCommand_LongDropdownSpillsToHiddenSheet_AndCascadingIndirectAdjustsRows()
        {
            using var template = new MemoryStream();
            using (var wb = new XSSFWorkbook())
            {
                var sheet = wb.CreateSheet("Form");
                var r0 = sheet.CreateRow(0);
                r0.CreateCell(0).SetCellValue("Category");
                r0.CreateCell(1).SetCellValue("SubCategory");
                SetComment(sheet, r0.GetCell(0), "jx:area(lastCell=\"B2\")");

                var r1 = sheet.CreateRow(1);
                r1.CreateCell(0).SetCellValue("${item.Name}");
                r1.CreateCell(1).SetCellValue("");
                SetComment(
                    sheet,
                    r1.GetCell(0),
                    "jx:each(items=\"items\" var=\"item\" lastCell=\"B2\")\n" +
                    "jx:validation(type=\"list\" items=\"longCategories\" promptTitle=\"Category\" errorMessage=\"Invalid\" lastCell=\"A2\")");
                SetComment(
                    sheet,
                    r1.GetCell(1),
                    "jx:validation(type=\"list\" formula=\"=INDIRECT(A2)\" lastCell=\"B2\")");

                wb.Write(template, leaveOpen: true);
            }
            template.Position = 0;

            var validation = JxlsTemplateValidator.Validate(template);
            Assert.True(validation.IsValid, validation.ToString());
            template.Position = 0;

            var longList = new List<string>();
            for (int i = 1; i <= 35; i++)
            {
                longList.Add($"Enterprise_Category_Option_{i:D2}");
            }

            var data = new Dictionary<string, object?>
            {
                ["items"] = new List<ProductRow>
                {
                    new() { Name = "Enterprise_Category_Option_01" },
                    new() { Name = "Enterprise_Category_Option_02" },
                    new() { Name = "Enterprise_Category_Option_03" }
                },
                ["longCategories"] = longList
            };

            using var output = new MemoryStream();
            JxlsNpoiTemplateFillerBuilder.NewInstance()
                .WithTemplate(template)
                .BuildAndFill(data, new JxlsOutputStream(output));

            using var outMs = new MemoryStream(output.ToArray());
            using var outWb = new XSSFWorkbook(outMs);

            // Hidden sheet _jxls_dv must exist and be hidden
            int dvSheetIdx = outWb.GetSheetIndex("_jxls_dv");
            Assert.True(dvSheetIdx >= 0);
            Assert.True(outWb.IsSheetHidden(dvSheetIdx));
            Assert.Equal("Enterprise_Category_Option_35", outWb.GetSheetAt(dvSheetIdx).GetRow(34).GetCell(0).StringCellValue);

            // Form sheet must have validations including row-adjusted INDIRECT(A2), INDIRECT(A3), INDIRECT(A4)
            var formSheet = outWb.GetSheet("Form");
            var validations = formSheet.GetDataValidations();
            Assert.True(validations.Count >= 6);
            Assert.Contains(validations, v => v.ValidationConstraint.Formula1 != null && v.ValidationConstraint.Formula1.Contains("_jxls_dv"));
            Assert.Contains(validations, v => string.Equals(v.ValidationConstraint.Formula1?.TrimStart('='), "INDIRECT(A4)", StringComparison.Ordinal));
        }

        // TC-15: Document Properties (Core, Extended, and Custom)
        [Fact]
        public void DocumentProperties_SetsCoreExtendedAndCustomMetadata()
        {
            using var template = BuildProductTemplate();
            var data = new Dictionary<string, object?>
            {
                ["items"] = new List<ProductRow> { new() { Name = "Item 1", Price = 10m, InStock = true } }
            };

            using var output = new MemoryStream();
            JxlsNpoiTemplateFillerBuilder.NewInstance()
                .WithTemplate(template)
                .WithDocumentProperties(p =>
                {
                    p.Title = "Q4 Revenue Report";
                    p.Author = "Jxls.Net CI";
                    p.Subject = "Financials";
                    p.Company = "ACME Corp";
                    p.CustomProperties["Department"] = "Finance";
                    p.CustomProperties["Classification"] = "Confidential";
                })
                .BuildAndFill(data, new JxlsOutputStream(output));

            using var outMs = new MemoryStream(output.ToArray());
            using var wb = new XSSFWorkbook(outMs);
            var props = wb.GetProperties();

            Assert.Equal("Q4 Revenue Report", props.CoreProperties.Title);
            Assert.Equal("Jxls.Net CI", props.CoreProperties.Creator);
            Assert.Equal("Financials", props.CoreProperties.Subject);
            Assert.Equal("ACME Corp", props.ExtendedProperties.GetUnderlyingProperties().Company);
            Assert.Equal("Finance", props.CustomProperties.GetProperty("Department").Item);
            Assert.Equal("Confidential", props.CustomProperties.GetProperty("Classification").Item);
        }

        private static async IAsyncEnumerable<ProductRow> GenerateProductsAsync(
            int count,
            [EnumeratorCancellation] CancellationToken ct = default)
        {
            for (int i = 1; i <= count; i++)
            {
                ct.ThrowIfCancellationRequested();
                await Task.Yield();
                yield return new ProductRow { Name = $"Async-{i}", Price = i * 2m, InStock = true };
            }
        }

        private static MemoryStream BuildProductTemplate()
        {
            var ms = new MemoryStream();
            using (var wb = new XSSFWorkbook())
            {
                var sheet = wb.CreateSheet("Products");
                var r0 = sheet.CreateRow(0);
                r0.CreateCell(0).SetCellValue("Name");
                r0.CreateCell(1).SetCellValue("Price");
                r0.CreateCell(2).SetCellValue("InStock");
                SetComment(sheet, r0.GetCell(0), "jx:area(lastCell=\"C2\")");

                var r1 = sheet.CreateRow(1);
                r1.CreateCell(0).SetCellValue("${item.Name}");
                r1.CreateCell(1).SetCellValue("${item.Price}");
                r1.CreateCell(2).SetCellValue("${item.InStock}");
                SetComment(sheet, r1.GetCell(0), "jx:each(items=\"items\" var=\"item\" lastCell=\"C2\")");

                wb.Write(ms, leaveOpen: true);
            }
            ms.Position = 0;
            return ms;
        }

        private static byte[] CreateSingleSheetWorkbook(string sheetName, string label, double value)
        {
            using var ms = new MemoryStream();
            using (var wb = new XSSFWorkbook())
            {
                var s = wb.CreateSheet(sheetName);
                s.CreateRow(0).CreateCell(0).SetCellValue("Header");
                s.AddMergedRegion(new CellRangeAddress(0, 0, 0, 1));
                var r1 = s.CreateRow(1);
                r1.CreateCell(0).SetCellValue(label);
                r1.CreateCell(1).SetCellValue(value);
                wb.Write(ms, leaveOpen: true);
            }
            return ms.ToArray();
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
