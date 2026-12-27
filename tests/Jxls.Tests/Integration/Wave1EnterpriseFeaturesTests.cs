using System.Collections.Generic;
using System.IO;
using Jxls.Builder;
using Jxls.Common;
using Jxls.Npoi.Barcodes;
using Jxls.Transform.Npoi;
using NPOI.SS.UserModel;
using NPOI.XSSF.UserModel;
using Xunit;

namespace Jxls.Tests.Integration
{
    public class Wave1EnterpriseFeaturesTests
    {
        public sealed record SaleItem(string Product, decimal Revenue);

        [Fact]
        public void NamedRange_AutoPrintArea_RepeatingRows_And_Protection_AllWorkTogether()
        {
            using var templateMs = new MemoryStream();
            using (var wb = new XSSFWorkbook())
            {
                var sheet = wb.CreateSheet("Sales Report");
                var drawing = sheet.CreateDrawingPatriarch();
                var factory = wb.GetCreationHelper();

                var h0 = sheet.CreateRow(0);
                var c0 = h0.CreateCell(0);
                c0.SetCellValue("Product");
                var a1 = factory.CreateClientAnchor();
                a1.Col1 = 0; a1.Row1 = 0; a1.Col2 = 2; a1.Row2 = 1;
                var areaComment = drawing.CreateCellComment(a1);
                areaComment.String = factory.CreateRichTextString("jx:area(lastCell=\"B2\")");
                c0.CellComment = areaComment;
                h0.CreateCell(1).SetCellValue("Revenue");

                var r1 = sheet.CreateRow(1);
                var d0 = r1.CreateCell(0);
                d0.SetCellValue("${s.Product}");
                var a2 = factory.CreateClientAnchor();
                a2.Col1 = 0; a2.Row1 = 1; a2.Col2 = 2; a2.Row2 = 2;
                var eachComment = drawing.CreateCellComment(a2);
                eachComment.String = factory.CreateRichTextString("jx:each(items=\"sales\" var=\"s\" lastCell=\"B2\")");
                d0.CellComment = eachComment;
                r1.CreateCell(1).SetCellValue("${s.Revenue}");

                var namedRange = wb.CreateName();
                namedRange.NameName = "SalesData";
                namedRange.RefersToFormula = "'Sales Report'!$A$2:$B$2";

                wb.Write(templateMs, leaveOpen: true);
            }

            templateMs.Position = 0;
            var data = new Dictionary<string, object?>
            {
                ["sales"] = new[]
                {
                    new SaleItem("Alpha", 100m),
                    new SaleItem("Beta", 200m),
                    new SaleItem("Gamma", 300m),
                    new SaleItem("Delta", 400m)
                }
            };

            using var outputMs = new MemoryStream();
            JxlsNpoiTemplateFillerBuilder.NewInstance()
                .WithTemplate(templateMs)
                .WithAutoPrintArea(fitToOnePageWide: true)
                .WithRepeatingRows(0, 0, autoPrintArea: false)
                .WithSheetProtection("secret123")
                .Build()
                .Fill(data, new JxlsOutputStream(outputMs));

            using var outWb = new XSSFWorkbook(new MemoryStream(outputMs.ToArray()));
            var outSheet = outWb.GetSheet("Sales Report");

            // #1 Named Range expanded from row 2 to row 5
            var updatedName = outWb.GetName("SalesData");
            Assert.NotNull(updatedName);
            Assert.Equal("'Sales Report'!$A$2:$B$5", updatedName.RefersToFormula);

            // #2 Auto Print Area + Repeating Rows + FitToPage
            string printArea = outWb.GetPrintArea(outWb.GetSheetIndex("Sales Report"));
            Assert.Contains("$A$1:$B$5", printArea);
            Assert.NotNull(outSheet.RepeatingRows);
            Assert.Equal(0, outSheet.RepeatingRows.FirstRow);
            Assert.Equal(0, outSheet.RepeatingRows.LastRow);
            Assert.True(outSheet.FitToPage);

            // #4 Sheet Protection applied
            Assert.True(outSheet.Protect);
        }

        [Fact]
        public void ChartSeriesFormula_ExpandsWhenRowsGrow()
        {
            var refCell = new CellRef("Dashboard", 1, 0); // A2
            var size = new Size(2, 5); // grows rows 2..6

            string? r1 = ChartAndNameRangeAdjuster.TryExpandRangeFormula("Dashboard!$A$2:$A$2", refCell, size, null);
            Assert.Equal("Dashboard!$A$2:$A$6", r1);

            string? r2 = ChartAndNameRangeAdjuster.TryExpandRangeFormula("'My Sheet'!$B$2:$B$2", new CellRef("My Sheet", 1, 1), size, null);
            Assert.Equal("'My Sheet'!$B$2:$B$6", r2);

            string? r3 = ChartAndNameRangeAdjuster.TryExpandRangeFormula("A2:A2", refCell, size, "Dashboard");
            Assert.Equal("A2:A6", r3);

            string? unrelated = ChartAndNameRangeAdjuster.TryExpandRangeFormula("OtherSheet!$A$2:$A$2", refCell, size, null);
            Assert.Null(unrelated);
        }

        [Theory]
        [InlineData("Code128", "INV-2026-0001")]
        [InlineData("Code39", "SKU-42-A")]
        public void BarcodeCommand_RendersValidPngIntoWorkbook(string format, string payload)
        {
            using var templateMs = new MemoryStream();
            using (var wb = new XSSFWorkbook())
            {
                var sheet = wb.CreateSheet("Label");
                var drawing = sheet.CreateDrawingPatriarch();
                var factory = wb.GetCreationHelper();

                var c0 = sheet.CreateRow(0).CreateCell(0);
                var a1 = factory.CreateClientAnchor();
                a1.Col1 = 0; a1.Row1 = 0; a1.Col2 = 2; a1.Row2 = 1;
                var areaComment = drawing.CreateCellComment(a1);
                areaComment.String = factory.CreateRichTextString("jx:area(lastCell=\"C2\")");
                c0.CellComment = areaComment;

                var bcCell = sheet.CreateRow(1).CreateCell(0);
                var a2 = factory.CreateClientAnchor();
                a2.Col1 = 0; a2.Row1 = 1; a2.Col2 = 2; a2.Row2 = 2;
                var bcComment = drawing.CreateCellComment(a2);
                bcComment.String = factory.CreateRichTextString(
                    $"jx:barcode(value=\"code\" format=\"{format}\" height=\"50\" moduleWidth=\"2\" lastCell=\"C2\")");
                bcCell.CellComment = bcComment;

                wb.Write(templateMs, leaveOpen: true);
            }

            templateMs.Position = 0;
            var data = new Dictionary<string, object?> { ["code"] = payload };

            using var outputMs = new MemoryStream();
            JxlsNpoiTemplateFillerBuilder.NewInstance()
                .WithTemplate(templateMs)
                .WithBarcode()
                .Build()
                .Fill(data, new JxlsOutputStream(outputMs));

            using var outWb = new XSSFWorkbook(new MemoryStream(outputMs.ToArray()));
            var pictures = outWb.GetAllPictures();
            Assert.Single(pictures);
            var pic = Assert.IsAssignableFrom<IPictureData>(pictures[0]);
            Assert.Equal(PictureType.PNG, pic.PictureType);

            byte[] png = pic.Data;
            Assert.True(png.Length > 200);
            Assert.Equal(0x89, png[0]);
            Assert.Equal(0x50, png[1]);
            Assert.Equal(0x4E, png[2]);
            Assert.Equal(0x47, png[3]);
        }
    }
}
