using System;
using System.Collections.Generic;
using System.IO;
using Jxls.Builder;
using Jxls.Transform.Npoi;
using NPOI.SS.UserModel;
using NPOI.XSSF.UserModel;
using Xunit;

namespace Jxls.Tests
{
    public class HyperlinkAndTocTests
    {
        private class LinkItem
        {
            public string Name { get; set; } = string.Empty;
            public string Url { get; set; } = string.Empty;
            public string TargetSheet { get; set; } = string.Empty;
        }

        [Fact]
        public void HyperlinkCommand_CreatesDynamicExternalAndInternalLinksInsideEach()
        {
            using var templateMs = new MemoryStream();
            using (var wb = new XSSFWorkbook())
            {
                var sheet = wb.CreateSheet("Links");
                var drawing = sheet.CreateDrawingPatriarch();

                var r0 = sheet.CreateRow(0);
                var a1 = r0.CreateCell(0);
                a1.SetCellValue("Website");
                var cArea = drawing.CreateCellComment(new XSSFClientAnchor(0, 0, 0, 0, 0, 0, 2, 2));
                cArea.String = new XSSFRichTextString("jx:area(lastCell=\"B2\")");
                a1.CellComment = cArea;
                r0.CreateCell(1).SetCellValue("Sheet Jump");

                var r1 = sheet.CreateRow(1);
                var a2 = r1.CreateCell(0);
                a2.SetCellValue("${item.Name}");
                var cEachAndLink = drawing.CreateCellComment(new XSSFClientAnchor(0, 0, 0, 0, 0, 1, 2, 3));
                cEachAndLink.String = new XSSFRichTextString(
                    "jx:each(items=\"items\" var=\"item\" lastCell=\"B2\")\n" +
                    "jx:hyperlink(url=\"${item.Url}\" label=\"${item.Name}\" lastCell=\"A2\")");
                a2.CellComment = cEachAndLink;

                var b2 = r1.CreateCell(1);
                b2.SetCellValue("Go");
                var cInternal = drawing.CreateCellComment(new XSSFClientAnchor(0, 0, 0, 0, 1, 1, 3, 3));
                cInternal.String = new XSSFRichTextString("jx:hyperlink(sheet=\"${item.TargetSheet}!A1\" label=\"Jump to ${item.TargetSheet}\" lastCell=\"B2\")");
                b2.CellComment = cInternal;

                wb.CreateSheet("Sales Q1").CreateRow(0).CreateCell(0).SetCellValue("Q1 Details");
                wb.CreateSheet("Sales Q2").CreateRow(0).CreateCell(0).SetCellValue("Q2 Details");

                wb.Write(templateMs, leaveOpen: true);
            }

            var items = new List<LinkItem>
            {
                new() { Name = "Jxls.Net", Url = "https://github.com/tadatrolai/jxls-net", TargetSheet = "Sales Q1" },
                new() { Name = "NuGet", Url = "https://www.nuget.org/packages/Jxls.Npoi", TargetSheet = "Sales Q2" }
            };

            templateMs.Position = 0;
            using var outputMs = new MemoryStream();
            JxlsNpoiTemplateFillerBuilder.NewInstance()
                .WithTemplate(templateMs)
                .Build()
                .Fill(new Dictionary<string, object?> { ["items"] = items }, new JxlsOutputStream(outputMs));

            using var outReadMs = new MemoryStream(outputMs.ToArray());
            using var outWb = new XSSFWorkbook(outReadMs);
            var outSheet = outWb.GetSheet("Links");

            var link1 = outSheet.GetRow(1).GetCell(0);
            Assert.NotNull(link1.Hyperlink);
            Assert.Equal(HyperlinkType.Url, link1.Hyperlink.Type);
            Assert.Equal("https://github.com/tadatrolai/jxls-net", link1.Hyperlink.Address);
            Assert.Equal("Jxls.Net", link1.StringCellValue);

            var jump1 = outSheet.GetRow(1).GetCell(1);
            Assert.NotNull(jump1.Hyperlink);
            Assert.Equal(HyperlinkType.Document, jump1.Hyperlink.Type);
            Assert.Equal("'Sales Q1'!A1", jump1.Hyperlink.Address);
            Assert.Equal("Jump to Sales Q1", jump1.StringCellValue);

            var jump2 = outSheet.GetRow(2).GetCell(1);
            Assert.NotNull(jump2.Hyperlink);
            Assert.Equal("'Sales Q2'!A1", jump2.Hyperlink.Address);
        }

        [Fact]
        public void WithTableOfContents_CreatesIndexSheetAtZeroWithJumpAndBackLinks()
        {
            using var templateMs = new MemoryStream();
            using (var wb = new XSSFWorkbook())
            {
                var s1 = wb.CreateSheet("Summary");
                var drawing = s1.CreateDrawingPatriarch();
                var c = s1.CreateRow(0).CreateCell(0);
                c.SetCellValue("${header}");
                var cm = drawing.CreateCellComment(new XSSFClientAnchor(0, 0, 0, 0, 0, 0, 2, 2));
                cm.String = new XSSFRichTextString("jx:area(lastCell=\"A1\")");
                c.CellComment = cm;

                wb.CreateSheet("Revenue Details").CreateRow(0).CreateCell(0).SetCellValue("Rev");
                wb.CreateSheet("HiddenMeta").CreateRow(0).CreateCell(0).SetCellValue("Secret");
                wb.SetSheetHidden(2, true);

                wb.Write(templateMs, leaveOpen: true);
            }

            templateMs.Position = 0;
            using var outputMs = new MemoryStream();
            JxlsNpoiTemplateFillerBuilder.NewInstance()
                .WithTemplate(templateMs)
                .WithTableOfContents(opt =>
                {
                    opt.SheetName = "Contents";
                    opt.Title = "Annual Report Navigation";
                    opt.IncludeBackLinks = true;
                    opt.IncludeHiddenSheets = false;
                })
                .Build()
                .Fill(new Dictionary<string, object?> { ["header"] = "Executive Overview" }, new JxlsOutputStream(outputMs));

            using var outReadMs = new MemoryStream(outputMs.ToArray());
            using var outWb = new XSSFWorkbook(outReadMs);

            // TOC sheet must be at index 0
            Assert.Equal("Contents", outWb.GetSheetName(0));
            Assert.Equal(0, outWb.ActiveSheetIndex);

            var toc = outWb.GetSheetAt(0);
            Assert.Equal("Annual Report Navigation", toc.GetRow(0).GetCell(0).StringCellValue);

            // Should list Summary and Revenue Details, but NOT HiddenMeta
            Assert.Equal("Summary", toc.GetRow(3).GetCell(1).StringCellValue);
            Assert.Equal("Summary!A1", toc.GetRow(3).GetCell(3).Hyperlink.Address);

            Assert.Equal("Revenue Details", toc.GetRow(4).GetCell(1).StringCellValue);
            Assert.Equal("'Revenue Details'!A1", toc.GetRow(4).GetCell(3).Hyperlink.Address);

            Assert.Null(toc.GetRow(5));

            // Verify back-link placed in free column on Row 0 (B1, since A1 is occupied)
            var summary = outWb.GetSheet("Summary");
            Assert.Equal("Executive Overview", summary.GetRow(0).GetCell(0).StringCellValue);
            var backCell = summary.GetRow(0).GetCell(1);
            Assert.NotNull(backCell);
            Assert.NotNull(backCell.Hyperlink);
            Assert.Equal(HyperlinkType.Document, backCell.Hyperlink.Type);
            Assert.Equal("Contents!A1", backCell.Hyperlink.Address);
        }
    }
}
