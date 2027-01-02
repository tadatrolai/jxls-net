using System;
using System.Collections.Generic;
using System.IO;
using Jxls.Builder;
using Jxls.Transform.Npoi;
using NPOI.SS.UserModel;
using NPOI.SS.Util;
using NPOI.XSSF.UserModel;
using Xunit;

namespace Jxls.Tests.Integration
{
    public class Wave2VisualAndReportingTests
    {
        public sealed class ReportItem
        {
            public string Name { get; set; } = string.Empty;
            public string Dept { get; set; } = string.Empty;
            public double Score { get; set; }
            public string Note { get; set; } = string.Empty;
            public string Author { get; set; } = string.Empty;
            public bool HasNote { get; set; }
        }

        private static void AddComment(ISheet sheet, int row, int col, string text)
        {
            IDrawing<IShape> drawing = sheet.CreateDrawingPatriarch();
            IClientAnchor anchor = sheet.Workbook.GetCreationHelper().CreateClientAnchor();
            anchor.Col1 = col;
            anchor.Row1 = row;
            anchor.Col2 = col + 4;
            anchor.Row2 = row + 3;
            IComment comment = drawing.CreateCellComment(anchor);
            comment.String = sheet.Workbook.GetCreationHelper().CreateRichTextString(text);
            IRow r = sheet.GetRow(row) ?? sheet.CreateRow(row);
            ICell c = r.GetCell(col) ?? r.CreateCell(col);
            c.CellComment = comment;
        }

        private static byte[] ToBytes(XSSFWorkbook wb)
        {
            using var ms = new MemoryStream();
            wb.Write(ms, leaveOpen: true);
            return ms.ToArray();
        }

        [Fact]
        public void TC01_TextWatermark_GeneratesValidPngAndAttachesSheetBackground()
        {
            using var templateWb = new XSSFWorkbook();
            ISheet sheet = templateWb.CreateSheet("Report");
            sheet.CreateRow(0).CreateCell(0).SetCellValue("Title: ${title}");
            AddComment(sheet, 0, 0, "jx:area(lastCell=\"A1\")");
            byte[] templateBytes = ToBytes(templateWb);

            var data = new Dictionary<string, object?>
            {
                ["title"] = "Q4 Financials",
                ["watermarkLabel"] = "CONFIDENTIAL"
            };

            using var input = new MemoryStream(templateBytes);
            using var output = new MemoryStream();
            JxlsNpoiTemplateFillerBuilder.NewInstance()
                .WithTemplate(input)
                .WithWatermark("${watermarkLabel}", opacity: 56)
                .Build()
                .Fill(data, new JxlsOutputStream(output));

            using var resultWb = new XSSFWorkbook(new MemoryStream(output.ToArray()));
            var resultSheet = Assert.IsType<XSSFSheet>(resultWb.GetSheet("Report"));
            var ctPicture = resultSheet.GetCTWorksheet().picture;
            Assert.NotNull(ctPicture);
            Assert.False(string.IsNullOrWhiteSpace(ctPicture.id));

            var pictures = resultWb.GetAllPictures();
            Assert.Single(pictures);
            var picData = Assert.IsAssignableFrom<IPictureData>(pictures[0]);
            byte[] png = picData.Data;
            Assert.True(png.Length > 32);
            // Verify PNG signature
            Assert.Equal(137, png[0]);
            Assert.Equal(80, png[1]);
            Assert.Equal(78, png[2]);
            Assert.Equal(71, png[3]);
        }

        [Fact]
        public void TC02_CustomImageWatermark_RespectsSheetFilter()
        {
            using var templateWb = new XSSFWorkbook();
            ISheet sheet1 = templateWb.CreateSheet("Sheet1");
            sheet1.CreateRow(0).CreateCell(0).SetCellValue("Public");
            AddComment(sheet1, 0, 0, "jx:area(lastCell=\"A1\")");

            ISheet sheet2 = templateWb.CreateSheet("Sheet2");
            sheet2.CreateRow(0).CreateCell(0).SetCellValue("Internal");
            AddComment(sheet2, 0, 0, "jx:area(lastCell=\"A1\")");
            byte[] templateBytes = ToBytes(templateWb);

            byte[] customPng = WatermarkPreWriteAction.GenerateDiagonalTextPng("DRAFT", 240, 160, 64);

            using var input = new MemoryStream(templateBytes);
            using var output = new MemoryStream();
            JxlsNpoiTemplateFillerBuilder.NewInstance()
                .WithTemplate(input)
                .WithWatermark(customPng, "Sheet2")
                .Build()
                .Fill(new Dictionary<string, object?>(), new JxlsOutputStream(output));

            using var resultWb = new XSSFWorkbook(new MemoryStream(output.ToArray()));
            var outSheet1 = Assert.IsType<XSSFSheet>(resultWb.GetSheet("Sheet1"));
            var outSheet2 = Assert.IsType<XSSFSheet>(resultWb.GetSheet("Sheet2"));
            Assert.Null(outSheet1.GetCTWorksheet().picture);
            Assert.NotNull(outSheet2.GetCTWorksheet().picture);
        }

        [Fact]
        public void TC03_CommentCommand_EvaluatesTextAuthorAndConditionDynamically()
        {
            using var templateWb = new XSSFWorkbook();
            ISheet sheet = templateWb.CreateSheet("Review");
            sheet.CreateRow(0).CreateCell(0).SetCellValue("Name");
            sheet.GetRow(0).CreateCell(1).SetCellValue("Score");
            IRow dataRow = sheet.CreateRow(1);
            dataRow.CreateCell(0).SetCellValue("${item.Name}");
            dataRow.CreateCell(1).SetCellValue("${item.Score}");
            AddComment(sheet, 0, 0, "jx:area(lastCell=\"B2\")");
            AddComment(sheet, 1, 0, "jx:each(items=\"items\" var=\"item\" lastCell=\"B2\")");
            AddComment(sheet, 1, 1, "jx:comment(text=\"item.Note\" author=\"item.Author\" condition=\"item.HasNote\" lastCell=\"B2\")");
            byte[] templateBytes = ToBytes(templateWb);

            var data = new Dictionary<string, object?>
            {
                ["items"] = new List<ReportItem>
                {
                    new() { Name = "Alice", Score = 95, Note = "Top performer", Author = "Manager A", HasNote = true },
                    new() { Name = "Bob", Score = 80, Note = "Ignored note", Author = "Manager B", HasNote = false },
                    new() { Name = "Charlie", Score = 62, Note = "Needs follow-up", Author = "Manager C", HasNote = true }
                }
            };

            using var input = new MemoryStream(templateBytes);
            using var output = new MemoryStream();
            JxlsNpoiTemplateFillerBuilder.NewInstance()
                .WithTemplate(input)
                .Build()
                .Fill(data, new JxlsOutputStream(output));

            using var resultWb = new XSSFWorkbook(new MemoryStream(output.ToArray()));
            ISheet resultSheet = resultWb.GetSheet("Review");

            IComment? aliceComment = resultSheet.GetRow(1).GetCell(1).CellComment;
            Assert.NotNull(aliceComment);
            Assert.Equal("Top performer", aliceComment!.String.String);
            Assert.Equal("Manager A", aliceComment.Author);

            IComment? bobComment = resultSheet.GetRow(2).GetCell(1).CellComment;
            Assert.Null(bobComment);

            IComment? charlieComment = resultSheet.GetRow(3).GetCell(1).CellComment;
            Assert.NotNull(charlieComment);
            Assert.Equal("Needs follow-up", charlieComment!.String.String);
            Assert.Equal("Manager C", charlieComment.Author);
        }

        [Fact]
        public void TC04_InternalSheetHyperlink_FormatsQuotedAndUnquotedDocumentLinks()
        {
            using var templateWb = new XSSFWorkbook();
            ISheet tocSheet = templateWb.CreateSheet("TOC");
            tocSheet.CreateRow(0).CreateCell(0).SetCellValue("${util.SheetLink(\"Sales Summary\", \"B5\", \"Open Sales\")}");
            tocSheet.CreateRow(1).CreateCell(0).SetCellValue("${util.SheetLink(\"Details\", \"A1\", \"Open Details\")}");
            AddComment(tocSheet, 0, 0, "jx:area(lastCell=\"A2\")");
            templateWb.CreateSheet("Sales Summary");
            templateWb.CreateSheet("Details");
            byte[] templateBytes = ToBytes(templateWb);

            var data = new Dictionary<string, object?>
            {
                ["util"] = new NpoiUtil()
            };

            using var input = new MemoryStream(templateBytes);
            using var output = new MemoryStream();
            JxlsNpoiTemplateFillerBuilder.NewInstance()
                .WithTemplate(input)
                .Build()
                .Fill(data, new JxlsOutputStream(output));

            using var resultWb = new XSSFWorkbook(new MemoryStream(output.ToArray()));
            ISheet outToc = resultWb.GetSheet("TOC");

            ICell cell0 = outToc.GetRow(0).GetCell(0);
            Assert.Equal("Open Sales", cell0.StringCellValue);
            Assert.NotNull(cell0.Hyperlink);
            Assert.Equal(HyperlinkType.Document, cell0.Hyperlink.Type);
            Assert.Equal("'Sales Summary'!B5", cell0.Hyperlink.Address);

            ICell cell1 = outToc.GetRow(1).GetCell(0);
            Assert.Equal("Open Details", cell1.StringCellValue);
            Assert.NotNull(cell1.Hyperlink);
            Assert.Equal(HyperlinkType.Document, cell1.Hyperlink.Type);
            Assert.Equal("Details!A1", cell1.Hyperlink.Address);
        }

        [Fact]
        public void TC05_ConditionalFormatting_ConsolidatesExpandedEachRangeIntoSingleContiguousBlock()
        {
            using var templateWb = new XSSFWorkbook();
            ISheet sheet = templateWb.CreateSheet("Scores");
            sheet.CreateRow(0).CreateCell(0).SetCellValue("Name");
            sheet.GetRow(0).CreateCell(1).SetCellValue("Score");
            IRow dataRow = sheet.CreateRow(1);
            dataRow.CreateCell(0).SetCellValue("${item.Name}");
            dataRow.CreateCell(1).SetCellValue("${item.Score}");
            AddComment(sheet, 0, 0, "jx:area(lastCell=\"B2\")");
            AddComment(sheet, 1, 0, "jx:each(items=\"items\" var=\"item\" lastCell=\"B2\")");

            // Add a Conditional Formatting rule on B2:B2
            ISheetConditionalFormatting sheetCf = sheet.SheetConditionalFormatting;
            IConditionalFormattingRule rule = sheetCf.CreateConditionalFormattingRule(ComparisonOperator.GreaterThan, "80");
            IPatternFormatting fill = rule.CreatePatternFormatting();
            fill.FillBackgroundColor = IndexedColors.LightGreen.Index;
            fill.FillPattern = FillPattern.SolidForeground;
            sheetCf.AddConditionalFormatting(new[] { new CellRangeAddress(1, 1, 1, 1) }, rule);
            byte[] templateBytes = ToBytes(templateWb);

            var data = new Dictionary<string, object?>
            {
                ["items"] = new List<ReportItem>
                {
                    new() { Name = "A", Score = 90 },
                    new() { Name = "B", Score = 70 },
                    new() { Name = "C", Score = 85 },
                    new() { Name = "D", Score = 60 },
                    new() { Name = "E", Score = 99 }
                }
            };

            using var input = new MemoryStream(templateBytes);
            using var output = new MemoryStream();
            JxlsNpoiTemplateFillerBuilder.NewInstance()
                .WithTemplate(input)
                .Build()
                .Fill(data, new JxlsOutputStream(output));

            using var resultWb = new XSSFWorkbook(new MemoryStream(output.ToArray()));
            ISheet resultSheet = resultWb.GetSheet("Scores");
            ISheetConditionalFormatting outCf = resultSheet.SheetConditionalFormatting;

            // Find non-empty CF blocks (original template CF inside reset area has 0 ranges; consolidated CF has 1 range B2:B6)
            var nonEmptyRanges = new List<string>();
            for (int i = 0; i < outCf.NumConditionalFormattings; i++)
            {
                IConditionalFormatting cf = outCf.GetConditionalFormattingAt(i);
                foreach (CellRangeAddress range in cf.GetFormattingRanges())
                {
                    nonEmptyRanges.Add(range.FormatAsString());
                }
            }

            Assert.Single(nonEmptyRanges);
            Assert.Equal("B2:B6", nonEmptyRanges[0]);
        }

        [Fact]
        public void TC06_AutoFilter_ExpandsExistingFilterAndSupportsFluentWithAutoFilter()
        {
            using var templateWb = new XSSFWorkbook();
            ISheet sheet = templateWb.CreateSheet("Data");
            IRow header = sheet.CreateRow(0);
            header.CreateCell(0).SetCellValue("Name");
            header.CreateCell(1).SetCellValue("Dept");
            header.CreateCell(2).SetCellValue("Score");
            IRow row = sheet.CreateRow(1);
            row.CreateCell(0).SetCellValue("${item.Name}");
            row.CreateCell(1).SetCellValue("${item.Dept}");
            row.CreateCell(2).SetCellValue("${item.Score}");
            AddComment(sheet, 0, 0, "jx:area(lastCell=\"C2\")");
            AddComment(sheet, 1, 0, "jx:each(items=\"items\" var=\"item\" lastCell=\"C2\")");
            sheet.SetAutoFilter(new CellRangeAddress(0, 1, 0, 2)); // A1:C2 in template
            byte[] templateBytes = ToBytes(templateWb);

            var data = new Dictionary<string, object?>
            {
                ["items"] = new List<ReportItem>
                {
                    new() { Name = "A", Dept = "Eng", Score = 90 },
                    new() { Name = "B", Dept = "Eng", Score = 85 },
                    new() { Name = "C", Dept = "Sales", Score = 78 },
                    new() { Name = "D", Dept = "Sales", Score = 92 },
                    new() { Name = "E", Dept = "HR", Score = 88 }
                }
            };

            // 1) Existing template AutoFilter auto-expands from A1:C2 -> A1:C6
            using (var input = new MemoryStream(templateBytes))
            using (var output = new MemoryStream())
            {
                JxlsNpoiTemplateFillerBuilder.NewInstance()
                    .WithTemplate(input)
                    .Build()
                    .Fill(data, new JxlsOutputStream(output));

                using var resultWb = new XSSFWorkbook(new MemoryStream(output.ToArray()));
                var resultSheet = Assert.IsType<XSSFSheet>(resultWb.GetSheet("Data"));
                Assert.NotNull(resultSheet.GetCTWorksheet().autoFilter);
                Assert.Equal("A1:C6", resultSheet.GetCTWorksheet().autoFilter.@ref);
            }

            // 2) Fluent .WithAutoFilter(0) on a template without prior AutoFilter
            using var templateNoAf = new XSSFWorkbook();
            ISheet s2 = templateNoAf.CreateSheet("Plain");
            IRow h2 = s2.CreateRow(0);
            h2.CreateCell(0).SetCellValue("Name");
            h2.CreateCell(1).SetCellValue("Dept");
            IRow r2 = s2.CreateRow(1);
            r2.CreateCell(0).SetCellValue("${item.Name}");
            r2.CreateCell(1).SetCellValue("${item.Dept}");
            AddComment(s2, 0, 0, "jx:area(lastCell=\"B2\")");
            AddComment(s2, 1, 0, "jx:each(items=\"items\" var=\"item\" lastCell=\"B2\")");
            byte[] noAfBytes = ToBytes(templateNoAf);

            using (var input = new MemoryStream(noAfBytes))
            using (var output = new MemoryStream())
            {
                JxlsNpoiTemplateFillerBuilder.NewInstance()
                    .WithTemplate(input)
                    .WithAutoFilter(headerRowIndex: 0)
                    .Build()
                    .Fill(data, new JxlsOutputStream(output));

                using var resultWb = new XSSFWorkbook(new MemoryStream(output.ToArray()));
                var resultSheet = Assert.IsType<XSSFSheet>(resultWb.GetSheet("Plain"));
                Assert.NotNull(resultSheet.GetCTWorksheet().autoFilter);
                Assert.Equal("A1:B6", resultSheet.GetCTWorksheet().autoFilter.@ref);
            }
        }

        [Fact]
        public void TC07_OutlineRowGrouping_GroupsAndCollapsesDetailRowsUnderGroupHeader()
        {
            using var templateWb = new XSSFWorkbook();
            ISheet sheet = templateWb.CreateSheet("Grouped");
            sheet.CreateRow(0).CreateCell(0).SetCellValue("Department / Employee");
            sheet.GetRow(0).CreateCell(1).SetCellValue("Score");

            // Row 1: Group header
            IRow groupHeader = sheet.CreateRow(1);
            groupHeader.CreateCell(0).SetCellValue("${g.Item.Dept}");
            groupHeader.CreateCell(1).SetCellValue("Group");

            // Row 2: Detail row
            IRow detailRow = sheet.CreateRow(2);
            detailRow.CreateCell(0).SetCellValue("${e.Name}");
            detailRow.CreateCell(1).SetCellValue("${e.Score}");

            AddComment(sheet, 0, 0, "jx:area(lastCell=\"B3\")");
            AddComment(sheet, 1, 0, "jx:each(items=\"items\" var=\"g\" groupBy=\"Dept\" groupOutline=\"true\" collapseOutline=\"true\" lastCell=\"B3\")");
            AddComment(sheet, 2, 0, "jx:each(items=\"g.Items\" var=\"e\" lastCell=\"B3\")");
            byte[] templateBytes = ToBytes(templateWb);

            var data = new Dictionary<string, object?>
            {
                ["items"] = new List<ReportItem>
                {
                    new() { Dept = "Engineering", Name = "Alice", Score = 95 },
                    new() { Dept = "Engineering", Name = "Bob", Score = 88 },
                    new() { Dept = "Sales", Name = "Charlie", Score = 91 }
                }
            };

            using var input = new MemoryStream(templateBytes);
            using var output = new MemoryStream();
            JxlsNpoiTemplateFillerBuilder.NewInstance()
                .WithTemplate(input)
                .Build()
                .Fill(data, new JxlsOutputStream(output));

            using var resultWb = new XSSFWorkbook(new MemoryStream(output.ToArray()));
            var resultSheet = Assert.IsType<XSSFSheet>(resultWb.GetSheet("Grouped"));

            Assert.False(resultSheet.RowSumsBelow);
            // Row 1 = Engineering header (outline 0, visible)
            Assert.Equal("Engineering", resultSheet.GetRow(1).GetCell(0).StringCellValue);
            Assert.Equal(0, resultSheet.GetRow(1).OutlineLevel);
            Assert.False(resultSheet.GetRow(1).ZeroHeight);

            // Rows 2, 3 = Alice, Bob (outline 1, collapsed/hidden)
            Assert.Equal("Alice", resultSheet.GetRow(2).GetCell(0).StringCellValue);
            Assert.Equal(1, resultSheet.GetRow(2).OutlineLevel);
            Assert.True(resultSheet.GetRow(2).ZeroHeight);

            Assert.Equal("Bob", resultSheet.GetRow(3).GetCell(0).StringCellValue);
            Assert.Equal(1, resultSheet.GetRow(3).OutlineLevel);
            Assert.True(resultSheet.GetRow(3).ZeroHeight);

            // Row 4 = Sales header (outline 0, visible)
            Assert.Equal("Sales", resultSheet.GetRow(4).GetCell(0).StringCellValue);
            Assert.Equal(0, resultSheet.GetRow(4).OutlineLevel);
            Assert.False(resultSheet.GetRow(4).ZeroHeight);

            // Row 5 = Charlie (outline 1, collapsed/hidden)
            Assert.Equal("Charlie", resultSheet.GetRow(5).GetCell(0).StringCellValue);
            Assert.Equal(1, resultSheet.GetRow(5).OutlineLevel);
            Assert.True(resultSheet.GetRow(5).ZeroHeight);
        }
    }
}
