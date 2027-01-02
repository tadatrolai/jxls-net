using System;
using System.IO;
using System.Text;
using Jxls.Npoi.Pdf;
using NPOI.SS.UserModel;
using NPOI.SS.Util;
using NPOI.XDDF.UserModel.Chart;
using NPOI.XSSF.UserModel;
using Xunit;

namespace Jxls.Tests
{
    public class PdfChartAndComplianceTests
    {
        [Fact]
        public void TC15_PdfExporter_RendersVectorChart_InContentStream()
        {
            using var wb = new XSSFWorkbook();
            var sheet = (XSSFSheet)wb.CreateSheet("ChartSheet");
            sheet.CreateRow(0).CreateCell(0).SetCellValue("Month");
            sheet.GetRow(0).CreateCell(1).SetCellValue("Sales");
            for (int i = 1; i <= 3; i++)
            {
                var r = sheet.CreateRow(i);
                r.CreateCell(0).SetCellValue($"M{i}");
                r.CreateCell(1).SetCellValue(i * 100.0);
            }

            var drawing = (XSSFDrawing)sheet.CreateDrawingPatriarch();
            var anchor = drawing.CreateAnchor(0, 0, 0, 0, 3, 0, 9, 12);
            var chart = (XSSFChart)drawing.CreateChart(anchor);
            chart.SetTitleText("Sales Trend");
            var xAxis = chart.CreateCategoryAxis(AxisPosition.Bottom);
            var yAxis = chart.CreateValueAxis(AxisPosition.Left);
            var lineData = chart.CreateData<string, double>(ChartTypes.LINE, xAxis, yAxis);
            var cats = XDDFDataSourcesFactory.FromStringCellRange(sheet, new CellRangeAddress(1, 3, 0, 0));
            var vals = XDDFDataSourcesFactory.FromNumericCellRange(sheet, new CellRangeAddress(1, 3, 1, 1));
            lineData.AddSeries(cats, vals).SetTitle("Sales", null);
            chart.Plot(lineData);

            byte[] pdf = NpoiPdfExporter.ExportToBytes(wb, new PdfExportOptions
            {
                CompressStreams = false,
                AutoDiscoverSystemUnicodeFont = false,
                IncludeCharts = true
            });

            string text = Encoding.ASCII.GetString(pdf);
            Assert.StartsWith("%PDF-1.4", text);
            Assert.Contains("Sales Trend", text);
            Assert.Contains(" l S Q", text); // Vector polyline stroke
        }

        [Fact]
        public void TC16_PdfExporter_PdfA2b_EmitsXmpMetadata_OutputIntents_AndFileId()
        {
            using var wb = new XSSFWorkbook();
            var sheet = wb.CreateSheet("Archive");
            sheet.CreateRow(0).CreateCell(0).SetCellValue("Archival Invoice 2027");

            byte[] pdf = NpoiPdfExporter.ExportToBytes(wb, new PdfExportOptions
            {
                Compliance = PdfCompliance.PdfA2b,
                Title = "Archival Invoice",
                Author = "Finance Dept",
                CompressStreams = false,
                AutoDiscoverSystemUnicodeFont = false
            });

            string text = Encoding.UTF8.GetString(pdf);
            Assert.StartsWith("%PDF-1.7", text);
            Assert.Contains("/OutputIntents", text);
            Assert.Contains("/GTS_PDFA1", text);
            Assert.Contains("sRGB IEC61966-2.1", text);
            Assert.Contains("<pdfaid:part>2</pdfaid:part>", text);
            Assert.Contains("<pdfaid:conformance>B</pdfaid:conformance>", text);
            Assert.Contains("/ID [ <", text);

            // ISO 19005-2 forbids encryption in PDF/A-2b
            Assert.Throws<InvalidOperationException>(() =>
                NpoiPdfExporter.ExportToBytes(wb, new PdfExportOptions
                {
                    Compliance = PdfCompliance.PdfA2b,
                    UserPassword = "secret"
                }));
        }

        [Fact]
        public void TC17_PdfExporter_Encryption_EmitsStandardRc4128EncryptDictionary()
        {
            using var wb = new XSSFWorkbook();
            var sheet = wb.CreateSheet("Secret");
            sheet.CreateRow(0).CreateCell(0).SetCellValue("TOP SECRET PAYROLL 99999");

            byte[] pdf = NpoiPdfExporter.ExportToBytes(wb, new PdfExportOptions
            {
                UserPassword = "open123",
                OwnerPassword = "admin456",
                AllowPrint = true,
                AllowCopy = false,
                AllowModify = false,
                CompressStreams = false,
                AutoDiscoverSystemUnicodeFont = false
            });

            string text = Encoding.ASCII.GetString(pdf);
            Assert.Contains("/Encrypt ", text);
            Assert.Contains("/Filter /Standard /V 2 /R 3 /Length 128", text);
            Assert.Contains("/ID [ <", text);
            // Plaintext content must not leak in clear inside encrypted PDF stream
            Assert.DoesNotContain("TOP SECRET PAYROLL 99999", text);
        }

        [Fact]
        public void TC18_PdfExporter_ClickableHyperlinks_ExternalAndInternalSheetLinks()
        {
            using var wb = new XSSFWorkbook();
            var toc = wb.CreateSheet("Summary");
            var details = wb.CreateSheet("Details");

            var helper = wb.GetCreationHelper();
            var extCell = toc.CreateRow(0).CreateCell(0);
            extCell.SetCellValue("Visit Docs");
            var extLink = helper.CreateHyperlink(HyperlinkType.Url);
            extLink.Address = "https://github.com/tadatrolai/jxls-net";
            extCell.Hyperlink = extLink;

            var intCell = toc.CreateRow(1).CreateCell(0);
            intCell.SetCellValue("Go to Details");
            var intLink = helper.CreateHyperlink(HyperlinkType.Document);
            intLink.Address = "'Details'!A1";
            intCell.Hyperlink = intLink;

            details.CreateRow(0).CreateCell(0).SetCellValue("Detail Data");

            byte[] pdf = NpoiPdfExporter.ExportToBytes(wb, new PdfExportOptions
            {
                CompressStreams = false,
                AutoDiscoverSystemUnicodeFont = false,
                IncludeHyperlinks = true
            });

            string text = Encoding.ASCII.GetString(pdf);
            Assert.Contains("/Annots [", text);
            Assert.Contains("/Subtype /Link", text);
            Assert.Contains("/S /URI /URI (https://github.com/tadatrolai/jxls-net)", text);
            Assert.Contains("/Dest [ ", text);
        }
    }
}
