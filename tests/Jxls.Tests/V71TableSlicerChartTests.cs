using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Linq;
using Jxls.Builder;
using Jxls.Npoi.Calculation;
using Jxls.Npoi.Export;
using Jxls.Npoi.Pdf;
using Jxls.Transform.Npoi;
using NPOI.SS.UserModel;
using NPOI.XSSF.UserModel;
using Xunit;

namespace Jxls.Tests
{
    public sealed class V71TableSlicerChartTests
    {
        private sealed record SalesRow(string Region, string Product, int Qty, double Price, double MarginPct);

        [Fact]
        public void Tc01_JxTable_And_JxSlicer_CreateNativeOoxmlTableTotalRowAndSlicerParts()
        {
            using var templateStream = new MemoryStream();
            using (var tplWb = new XSSFWorkbook())
            {
                var sheet = (XSSFSheet)tplWb.CreateSheet("Sales");
                var r0 = sheet.CreateRow(0);
                r0.CreateCell(0).SetCellValue("Region");
                r0.CreateCell(1).SetCellValue("Product");
                r0.CreateCell(2).SetCellValue("Qty");
                r0.CreateCell(3).SetCellValue("Amount");

                var r1 = sheet.CreateRow(1);
                r1.CreateCell(0).SetCellValue("${s.Region}");
                r1.CreateCell(1).SetCellValue("${s.Product}");
                r1.CreateCell(2).SetCellValue("${s.Qty}");
                r1.CreateCell(3).SetCellValue("${s.Price}");

                var r0F = r0.CreateCell(5);
                r0F.SetCellValue("");

                AddComment(sheet, 0, 0,
                    "jx:area(lastCell=\"G3\")\n" +
                    "jx:table(lastCell=\"D2\" tableName=\"SalesTable\" style=\"TableStyleMedium9\" showTotalRow=\"true\" totals=\"Qty:SUM,Amount:SUM\")");
                AddComment(sheet, 1, 0, "jx:each(items=\"sales\" var=\"s\" lastCell=\"D2\")");
                AddComment(sheet, 0, 5, "jx:slicer(lastCell=\"F1\" table=\"SalesTable\" column=\"Region\" caption=\"Filter Region\" columns=\"2\")");

                tplWb.Write(templateStream, leaveOpen: true);
            }
            templateStream.Position = 0;

            var sales = new List<SalesRow>
            {
                new("North", "Widget", 10, 500, 0.25),
                new("South", "Gadget", 20, 1200, 0.30),
                new("East", "Widget", 15, 750, 0.22)
            };

            byte[] outBytes;
            using (var outStream = new MemoryStream())
            {
                JxlsNpoiTemplateFillerBuilder.NewInstance()
                    .WithTemplate(templateStream)
                    .WithFormulaEvaluation()
                    .BuildAndFill(new Dictionary<string, object?> { ["sales"] = sales }, new JxlsOutputStream(outStream));
                outBytes = outStream.ToArray();
            }

            // Verify native XSSFTable, Total Row SUBTOTAL, and OOXML slicer parts
            using (var verifyWb = new XSSFWorkbook(new MemoryStream(outBytes)))
            {
                var sheet = (XSSFSheet)verifyWb.GetSheet("Sales");
                var tables = sheet.GetTables();
                Assert.Single(tables);
                var table = tables[0];
                Assert.Equal("SalesTable", table.Name);
                Assert.True(table.GetCTTable().totalsRowShown);
                Assert.Equal("TableStyleMedium9", table.GetCTTable().tableStyleInfo.name);

                // Row 0 = header, Rows 1..3 = 3 data rows, Row 4 = Total Row
                var totalRow = sheet.GetRow(4);
                Assert.NotNull(totalRow);
                Assert.Equal("Total", totalRow.GetCell(0).StringCellValue);
                Assert.Contains("SUBTOTAL(109", totalRow.GetCell(2).CellFormula);
                Assert.Equal(45.0, totalRow.GetCell(2).NumericCellValue, 3);
                Assert.Equal(2450.0, totalRow.GetCell(3).NumericCellValue, 3);
            }

            using var zip = new ZipArchive(new MemoryStream(outBytes), ZipArchiveMode.Read);
            var entryNames = zip.Entries.Select(e => e.FullName).ToList();
            Assert.Contains(entryNames, n => n.StartsWith("xl/slicers/slicer", StringComparison.OrdinalIgnoreCase));
            Assert.Contains(entryNames, n => n.StartsWith("xl/slicerCaches/slicerCache", StringComparison.OrdinalIgnoreCase));
        }

        [Fact]
        public void Tc02_StructuredReferenceResolver_EvaluatesTableColumnAndThisRowFormulas()
        {
            using var wb = new XSSFWorkbook();
            var sheet = (XSSFSheet)wb.CreateSheet("Data");
            var h = sheet.CreateRow(0);
            h.CreateCell(0).SetCellValue("Item");
            h.CreateCell(1).SetCellValue("Qty");
            h.CreateCell(2).SetCellValue("Price");
            h.CreateCell(3).SetCellValue("LineTotal");

            var r1 = sheet.CreateRow(1);
            r1.CreateCell(0).SetCellValue("A");
            r1.CreateCell(1).SetCellValue(4);
            r1.CreateCell(2).SetCellValue(25.0);
            r1.CreateCell(3).SetCellValue("=[@Qty]*[@Price]");

            var r2 = sheet.CreateRow(2);
            r2.CreateCell(0).SetCellValue("B");
            r2.CreateCell(1).SetCellValue(3);
            r2.CreateCell(2).SetCellValue(40.0);
            r2.CreateCell(3).SetCellValue("=[@Qty]*[@Price]");

            var table = sheet.CreateTable();
            var ct = table.GetCTTable();
            ct.id = 1;
            ct.name = "Orders";
            ct.displayName = "Orders";
            ct.@ref = "A1:D3";
            ct.tableColumns = new NPOI.OpenXmlFormats.Spreadsheet.CT_TableColumns { count = 4, countSpecified = true };
            ct.tableColumns.tableColumn.Add(new NPOI.OpenXmlFormats.Spreadsheet.CT_TableColumn { id = 1, name = "Item" });
            ct.tableColumns.tableColumn.Add(new NPOI.OpenXmlFormats.Spreadsheet.CT_TableColumn { id = 2, name = "Qty" });
            ct.tableColumns.tableColumn.Add(new NPOI.OpenXmlFormats.Spreadsheet.CT_TableColumn { id = 3, name = "Price" });
            ct.tableColumns.tableColumn.Add(new NPOI.OpenXmlFormats.Spreadsheet.CT_TableColumn { id = 4, name = "LineTotal" });

            var sumRow = sheet.CreateRow(4);
            sumRow.CreateCell(0).SetCellValue("GrandTotal");
            sumRow.CreateCell(1).SetCellValue("=SUM(Orders[LineTotal])");

            FormulaEvaluationPreWriteAction.EvaluateWorkbook(wb);

            Assert.Equal(100.0, sheet.GetRow(1).GetCell(3).NumericCellValue, 3);
            Assert.Equal(120.0, sheet.GetRow(2).GetCell(3).NumericCellValue, 3);
            Assert.Equal(220.0, sheet.GetRow(4).GetCell(1).NumericCellValue, 3);
        }

        [Fact]
        public void Tc03_JxChartV2_ComboDualAxis_DataLabels_Trendline_RendersInOoxmlSvgAndPdf()
        {
            using var templateStream = new MemoryStream();
            using (var tplWb = new XSSFWorkbook())
            {
                var sheet = (XSSFSheet)tplWb.CreateSheet("Dashboard");
                var h = sheet.CreateRow(0);
                h.CreateCell(0).SetCellValue("Month");
                h.CreateCell(1).SetCellValue("Revenue");
                h.CreateCell(2).SetCellValue("MarginPct");

                var r1 = sheet.CreateRow(1);
                r1.CreateCell(0).SetCellValue("${m.Region}");
                r1.CreateCell(1).SetCellValue("${m.Price}");
                r1.CreateCell(2).SetCellValue("${m.MarginPct}");

                sheet.CreateRow(2).CreateCell(4).SetCellValue("");

                AddComment(sheet, 0, 0, "jx:area(lastCell=\"F3\")");
                AddComment(sheet, 1, 0, "jx:each(items=\"months\" var=\"m\" lastCell=\"C2\")");
                AddComment(sheet, 2, 4,
                    "jx:chart(lastCell=\"E3\" type=\"combo\" categories=\"A2:A2\" series=\"B2:B2\" seriesTitles=\"Revenue\" " +
                    "secondarySeries=\"C2:C2\" secondarySeriesTitles=\"Margin %\" showDataLabels=\"value\" trendline=\"linear\" " +
                    "title=\"Revenue & Margin\" width=\"7\" height=\"12\")");

                tplWb.Write(templateStream, leaveOpen: true);
            }
            templateStream.Position = 0;

            var months = new List<SalesRow>
            {
                new("Jan", "P1", 10, 1000, 18),
                new("Feb", "P1", 12, 1400, 22),
                new("Mar", "P1", 15, 1800, 25)
            };

            byte[] outBytes;
            using (var outStream = new MemoryStream())
            {
                JxlsNpoiTemplateFillerBuilder.NewInstance()
                    .WithTemplate(templateStream)
                    .BuildAndFill(new Dictionary<string, object?> { ["months"] = months }, new JxlsOutputStream(outStream));
                outBytes = outStream.ToArray();
            }

            using var wb = new XSSFWorkbook(new MemoryStream(outBytes));
            var dash = wb.GetSheet("Dashboard");
            var extracted = ChartDataExtractor.ExtractCharts(wb, dash);
            Assert.Single(extracted);
            Assert.Equal(ChartKind.Combo, extracted[0].Kind);
            Assert.True(extracted[0].ShowDataLabels);
            Assert.Equal(2, extracted[0].Series.Count);
            Assert.True(extracted[0].Series[0].HasTrendline);
            Assert.True(extracted[0].Series[1].IsSecondaryAxis);

            string svg = NpoiSvgExporter.ExportToString(new MemoryStream(outBytes), new SvgExportOptions { IncludeCharts = true });
            Assert.Contains("data-chart-type=\"combo\"", svg);
            Assert.Contains("secondary-series", svg);
            Assert.Contains("trendline", svg);

            using var pdfOut = new MemoryStream();
            NpoiPdfExporter.Export(new MemoryStream(outBytes), pdfOut);
            byte[] pdfBytes = pdfOut.ToArray();
            Assert.True(pdfBytes.Length > 1000);
            Assert.Equal((byte)'%', pdfBytes[0]);
            Assert.Equal((byte)'P', pdfBytes[1]);
        }

        private static void AddComment(XSSFSheet sheet, int row, int col, string text)
        {
            var r = sheet.GetRow(row) ?? sheet.CreateRow(row);
            var cell = r.GetCell(col) ?? r.CreateCell(col);
            var drawing = sheet.CreateDrawingPatriarch();
            var anchor = sheet.Workbook.GetCreationHelper().CreateClientAnchor();
            anchor.Col1 = col;
            anchor.Col2 = col + 2;
            anchor.Row1 = row;
            anchor.Row2 = row + 2;
            var comment = drawing.CreateCellComment(anchor);
            comment.String = new XSSFRichTextString(text);
            cell.CellComment = comment;
        }
    }
}
