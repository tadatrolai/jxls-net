using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Text;
using Jxls.Builder;
using Jxls.Transform.Npoi;
using NPOI.XSSF.UserModel;
using Xunit;

namespace Jxls.Tests
{
    public class WorkbookThemeTests
    {
        [Fact]
        public void WithTheme_CorporateBlue_InjectsValidThemeXmlAndRelationships()
        {
            using var templateMs = new MemoryStream();
            using (var wb = new XSSFWorkbook())
            {
                var sheet = wb.CreateSheet("Report");
                var drawing = sheet.CreateDrawingPatriarch();
                var r0 = sheet.CreateRow(0);
                var c0 = r0.CreateCell(0);
                c0.SetCellValue("${title}");
                var comment = drawing.CreateCellComment(new XSSFClientAnchor(0, 0, 0, 0, 0, 0, 2, 2));
                comment.String = new XSSFRichTextString("jx:area(lastCell=\"A1\")");
                c0.CellComment = comment;
                wb.Write(templateMs, leaveOpen: true);
            }

            templateMs.Position = 0;
            using var outputMs = new MemoryStream();

            JxlsNpoiTemplateFillerBuilder.NewInstance()
                .WithTemplate(templateMs)
                .WithTheme(WorkbookThemeOptions.CorporateBlue)
                .Build()
                .Fill(new Dictionary<string, object?> { ["title"] = "Q4 Executive Summary" }, new JxlsOutputStream(outputMs));

            byte[] outBytes = outputMs.ToArray();

            // 1. Verify ZIP structure contains xl/theme/theme1.xml, Content_Types override & workbook.xml.rels link
            using (var zipMs = new MemoryStream(outBytes))
            using (var archive = new ZipArchive(zipMs, ZipArchiveMode.Read, leaveOpen: true))
            {
                var themeEntry = archive.GetEntry("xl/theme/theme1.xml");
                Assert.NotNull(themeEntry);
                using var sr = new StreamReader(themeEntry!.Open(), Encoding.UTF8);
                string themeXml = sr.ReadToEnd();
                Assert.Contains("Corporate Blue", themeXml);
                Assert.Contains("1D4ED8", themeXml);
                Assert.Contains("Segoe UI", themeXml);

                var ctEntry = archive.GetEntry("[Content_Types].xml");
                Assert.NotNull(ctEntry);
                using var ctSr = new StreamReader(ctEntry!.Open(), Encoding.UTF8);
                Assert.Contains("/xl/theme/theme1.xml", ctSr.ReadToEnd());

                var relsEntry = archive.GetEntry("xl/_rels/workbook.xml.rels");
                Assert.NotNull(relsEntry);
                using var relsSr = new StreamReader(relsEntry!.Open(), Encoding.UTF8);
                Assert.Contains("theme/theme1.xml", relsSr.ReadToEnd());
            }

            // 2. Verify NPOI can reopen cleanly and data is intact
            using var reopenMs = new MemoryStream(outBytes);
            using var reopened = new XSSFWorkbook(reopenMs);
            Assert.Equal("Q4 Executive Summary", reopened.GetSheet("Report").GetRow(0).GetCell(0).StringCellValue);
        }
    }
}
