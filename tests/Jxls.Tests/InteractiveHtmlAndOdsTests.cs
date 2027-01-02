using System;
using System.IO;
using System.IO.Compression;
using System.Text;
using Jxls.Npoi.Export;
using NPOI.SS.Util;
using NPOI.XSSF.UserModel;
using Xunit;

namespace Jxls.Tests
{
    public class InteractiveHtmlAndOdsTests
    {
        [Fact]
        public void TC21_InteractiveHtml5Viewer_HasTabsSearchSortCsvAndEscapesXss()
        {
            using var wb = new XSSFWorkbook();
            var s1 = wb.CreateSheet("Orders");
            var h = s1.CreateRow(0);
            h.CreateCell(0).SetCellValue("Customer");
            h.CreateCell(1).SetCellValue("Amount");

            var r1 = s1.CreateRow(1);
            r1.CreateCell(0).SetCellValue("<script>alert(1)</script>");
            r1.CreateCell(1).SetCellValue(250.5);

            var s2 = wb.CreateSheet("Summary");
            s2.CreateRow(0).CreateCell(0).SetCellValue("Total");
            s2.CreateRow(1).CreateCell(0).SetCellValue(250.5);

            string html = NpoiHtmlExporter.ExportToString(wb, new HtmlExportOptions
            {
                Interactive = true,
                Title = "Interactive Report"
            });

            Assert.Contains("jxls-tabs", html);
            Assert.Contains("id=\"jxls-search\"", html);
            Assert.Contains("jxlsSort(this,0)", html);
            Assert.Contains("jxlsExportCsv()", html);
            Assert.Contains("Orders", html);
            Assert.Contains("Summary", html);
            // Zero external CDN dependencies
            Assert.DoesNotContain("https://cdn", html);
            Assert.DoesNotContain("http://", html);
            // Strict XSS escaping
            Assert.DoesNotContain("<script>alert(1)</script>", html);
            Assert.Contains("&lt;script&gt;alert(1)&lt;/script&gt;", html);
        }

        [Fact]
        public void TC22_OdsExporter_ProducesValidOdf12PackageWithFormulasDatesAndMerges()
        {
            using var wb = new XSSFWorkbook();
            var sheet = wb.CreateSheet("Finance");
            var r0 = sheet.CreateRow(0);
            r0.CreateCell(0).SetCellValue("Q1 Financial Summary");
            sheet.AddMergedRegion(new CellRangeAddress(0, 0, 0, 2));

            var r1 = sheet.CreateRow(1);
            r1.CreateCell(0).SetCellValue(100.0);
            r1.CreateCell(1).SetCellValue(250.0);
            r1.CreateCell(2).SetCellFormula("SUM(A2:B2)");

            var dateStyle = wb.CreateCellStyle();
            dateStyle.DataFormat = wb.CreateDataFormat().GetFormat("yyyy-mm-dd");
            var r2 = sheet.CreateRow(2);
            var dCell = r2.CreateCell(0);
            dCell.SetCellValue(new DateTime(2027, 1, 15));
            dCell.CellStyle = dateStyle;
            r2.CreateCell(1).SetCellValue(true);

            byte[] odsBytes = NpoiOdsExporter.ExportToBytes(wb, new OdsExportOptions
            {
                Title = "Finance ODS",
                Author = "Jxls.Net"
            });

            using var ms = new MemoryStream(odsBytes);
            using var zip = new ZipArchive(ms, ZipArchiveMode.Read);

            // ODF 1.2 requires 'mimetype' as the very first entry, uncompressed
            Assert.Equal("mimetype", zip.Entries[0].FullName);
            Assert.Equal(zip.Entries[0].Length, zip.Entries[0].CompressedLength);

            using (var sr = new StreamReader(zip.Entries[0].Open(), Encoding.ASCII))
            {
                Assert.Equal("application/vnd.oasis.opendocument.spreadsheet", sr.ReadToEnd());
            }

            Assert.NotNull(zip.GetEntry("META-INF/manifest.xml"));
            Assert.NotNull(zip.GetEntry("meta.xml"));
            Assert.NotNull(zip.GetEntry("styles.xml"));

            var contentEntry = zip.GetEntry("content.xml");
            Assert.NotNull(contentEntry);
            using var csr = new StreamReader(contentEntry!.Open(), Encoding.UTF8);
            string contentXml = csr.ReadToEnd();

            Assert.Contains("table:name=\"Finance\"", contentXml);
            Assert.Contains("table:number-columns-spanned=\"3\"", contentXml);
            Assert.Contains("table:covered-table-cell", contentXml);
            Assert.Contains("of:=SUM([.A2:.B2])", contentXml);
            Assert.Contains("office:value=\"350\"", contentXml);
            Assert.Contains("office:date-value=\"2027-01-15\"", contentXml);
            Assert.Contains("office:boolean-value=\"true\"", contentXml);
        }
    }
}
