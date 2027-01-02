using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Linq;
using Jxls.Builder;
using Jxls.Transform.Npoi;
using NPOI.SS.UserModel;
using NPOI.XSSF.UserModel;
using Xunit;

namespace Jxls.Tests
{
    public class ShapeAndSubtotalTests
    {
        [Fact]
        public void ShapeCommand_GeneratesNativeOoxmlDrawingShapeWithEvaluatedTextAndFill()
        {
            using var templateMs = new MemoryStream();
            using (var wb = new XSSFWorkbook())
            {
                var sheet = wb.CreateSheet("Dashboard");
                var r0 = sheet.CreateRow(0);
                var c0 = r0.CreateCell(0);
                c0.SetCellValue("");

                var drawing = sheet.CreateDrawingPatriarch();
                var comment = drawing.CreateCellComment(new XSSFClientAnchor(0, 0, 0, 0, 0, 0, 2, 2));
                comment.String = new XSSFRichTextString(
                    "jx:area(lastCell=\"E5\")\n" +
                    "jx:shape(lastCell=\"D4\" type=\"roundRect\" text=\"Revenue: ${rev}\" fill=\"#1E3A8A\" textColor=\"#FFFFFF\" borderColor=\"#0F172A\" fontSize=\"14\" bold=\"true\")");
                c0.CellComment = comment;

                wb.Write(templateMs, leaveOpen: true);
            }

            templateMs.Position = 0;
            using var outputMs = new MemoryStream();
            var data = new Dictionary<string, object?> { ["rev"] = "$1.25M" };

            JxlsNpoiTemplateFillerBuilder.NewInstance()
                .WithTemplate(templateMs)
                .Build()
                .Fill(data, new JxlsOutputStream(outputMs));

            using var zip = new ZipArchive(new MemoryStream(outputMs.ToArray()), ZipArchiveMode.Read);
            var drawingEntry = zip.Entries.FirstOrDefault(e => e.FullName.StartsWith("xl/drawings/drawing") && e.FullName.EndsWith(".xml"));
            Assert.NotNull(drawingEntry);

            using var reader = new StreamReader(drawingEntry!.Open());
            string xml = reader.ReadToEnd();
            Assert.Contains("roundRect", xml);
            Assert.Contains("Revenue: $1.25M", xml);
            Assert.Contains("1E3A8A", xml);
            Assert.Contains("FFFFFF", xml);
        }

        [Fact]
        public void SubtotalCommand_GeneratesNativeSubtotalFormulaAndCollapsibleOutline()
        {
            using var templateMs = new MemoryStream();
            using (var wb = new XSSFWorkbook())
            {
                var sheet = wb.CreateSheet("Report");
                var drawing = sheet.CreateDrawingPatriarch();

                // Row 0: Header
                var r0 = sheet.CreateRow(0);
                var h0 = r0.CreateCell(0);
                h0.SetCellValue("Item");
                r0.CreateCell(1).SetCellValue("Amount");
                var areaComment = drawing.CreateCellComment(new XSSFClientAnchor(0, 0, 0, 0, 0, 0, 2, 1));
                areaComment.String = new XSSFRichTextString("jx:area(lastCell=\"B3\")");
                h0.CellComment = areaComment;

                // Row 1: jx:each over items
                var r1 = sheet.CreateRow(1);
                var c1 = r1.CreateCell(0);
                c1.SetCellValue("${item.Name}");
                r1.CreateCell(1).SetCellValue("${item.Amount}");
                var eachComment = drawing.CreateCellComment(new XSSFClientAnchor(0, 0, 0, 0, 0, 1, 2, 2));
                eachComment.String = new XSSFRichTextString("jx:each(items=\"items\" var=\"item\" lastCell=\"B2\")");
                c1.CellComment = eachComment;

                // Row 2: jx:subtotal
                var r2 = sheet.CreateRow(2);
                var c2 = r2.CreateCell(0);
                c2.SetCellValue("");
                r2.CreateCell(1).SetCellValue("");
                var subComment = drawing.CreateCellComment(new XSSFClientAnchor(0, 0, 0, 0, 0, 2, 2, 3));
                subComment.String = new XSSFRichTextString("jx:subtotal(lastCell=\"B3\" function=\"SUM\" range=\"B2:B2\" label=\"Total\" groupOutline=\"true\" collapse=\"false\")");
                c2.CellComment = subComment;

                wb.Write(templateMs, leaveOpen: true);
            }

            templateMs.Position = 0;
            using var outputMs = new MemoryStream();
            var items = new List<object>
            {
                new { Name = "Widget A", Amount = 100.0 },
                new { Name = "Widget B", Amount = 250.0 },
                new { Name = "Widget C", Amount = 150.0 }
            };
            var data = new Dictionary<string, object?> { ["items"] = items };

            JxlsNpoiTemplateFillerBuilder.NewInstance()
                .WithTemplate(templateMs)
                .WithFormulaEvaluation()
                .Build()
                .Fill(data, new JxlsOutputStream(outputMs));

            using var resultWb = new XSSFWorkbook(new MemoryStream(outputMs.ToArray()));
            var outSheet = resultWb.GetSheet("Report");

            // Expanded rows: 1, 2, 3; Subtotal at row 4 (1-based row 5)
            Assert.Equal("Total", outSheet.GetRow(4).GetCell(0).StringCellValue);
            var formulaCell = outSheet.GetRow(4).GetCell(1);
            Assert.Equal(CellType.Formula, formulaCell.CellType);
            Assert.Equal("SUBTOTAL(9,B2:B4)", formulaCell.CellFormula);

            // Verify evaluated value = 500
            var eval = resultWb.GetCreationHelper().CreateFormulaEvaluator().Evaluate(formulaCell);
            Assert.Equal(500.0, eval.NumberValue, 6);

            // Verify outline grouping on detail rows (rows 1..3)
            Assert.True(outSheet.GetRow(1).OutlineLevel > 0);
            Assert.True(outSheet.GetRow(2).OutlineLevel > 0);
            Assert.True(outSheet.GetRow(3).OutlineLevel > 0);
        }
    }
}
