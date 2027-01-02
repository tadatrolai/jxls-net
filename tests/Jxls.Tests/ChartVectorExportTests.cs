using System.IO;
using Jxls.Npoi.Export;
using NPOI.SS.Util;
using NPOI.XDDF.UserModel.Chart;
using NPOI.XSSF.UserModel;
using Xunit;

namespace Jxls.Tests
{
    public class ChartVectorExportTests
    {
        [Fact]
        public void TC14_SvgExporter_RendersVectorCharts_ColumnLineAndPie()
        {
            using var wb = new XSSFWorkbook();
            var sheet = (XSSFSheet)wb.CreateSheet("Dashboard");

            var hdr = sheet.CreateRow(0);
            hdr.CreateCell(0).SetCellValue("Quarter");
            hdr.CreateCell(1).SetCellValue("Revenue");
            hdr.CreateCell(2).SetCellValue("Cost");

            var quarters = new[] { "Q1", "Q2", "Q3", "Q4" };
            var rev = new[] { 120.0, 180.0, 150.0, 240.0 };
            var cost = new[] { 80.0, 110.0, 95.0, 140.0 };
            for (int i = 0; i < 4; i++)
            {
                var r = sheet.CreateRow(i + 1);
                r.CreateCell(0).SetCellValue(quarters[i]);
                r.CreateCell(1).SetCellValue(rev[i]);
                r.CreateCell(2).SetCellValue(cost[i]);
            }

            var drawing = (XSSFDrawing)sheet.CreateDrawingPatriarch();

            // 1. Column Chart
            var colAnchor = drawing.CreateAnchor(0, 0, 0, 0, 4, 0, 10, 12);
            var colChart = (XSSFChart)drawing.CreateChart(colAnchor);
            colChart.SetTitleText("Quarterly Revenue");
            colChart.GetOrAddLegend().Position = LegendPosition.Bottom;
            var xAxis = colChart.CreateCategoryAxis(AxisPosition.Bottom);
            var yAxis = colChart.CreateValueAxis(AxisPosition.Left);
            var barData = (XDDFBarChartData<string, double>)colChart.CreateData<string, double>(ChartTypes.BAR, xAxis, yAxis);
            barData.BarDirection = BarDirection.Col;
            var cats = XDDFDataSourcesFactory.FromStringCellRange(sheet, new CellRangeAddress(1, 4, 0, 0));
            var vals1 = XDDFDataSourcesFactory.FromNumericCellRange(sheet, new CellRangeAddress(1, 4, 1, 1));
            var vals2 = XDDFDataSourcesFactory.FromNumericCellRange(sheet, new CellRangeAddress(1, 4, 2, 2));
            barData.AddSeries(cats, vals1).SetTitle("Revenue", null);
            barData.AddSeries(cats, vals2).SetTitle("Cost", null);
            colChart.Plot(barData);

            // 2. Pie Chart
            var pieAnchor = drawing.CreateAnchor(0, 0, 0, 0, 4, 13, 10, 24);
            var pieChart = (XSSFChart)drawing.CreateChart(pieAnchor);
            pieChart.SetTitleText("Revenue Share");
            var pieData = pieChart.CreateData<string, double>(ChartTypes.PIE, null, null);
            pieData.AddSeries(cats, vals1).SetTitle("Share", null);
            pieChart.Plot(pieData);

            // Round-trip via stream to also verify persisted OOXML chart XML extraction
            using var ms = new MemoryStream();
            wb.Write(ms, leaveOpen: true);
            ms.Position = 0;

            string svg = NpoiSvgExporter.ExportToString(ms, new SvgExportOptions { IncludeCharts = true });

            Assert.Contains("<g class=\"charts\">", svg);
            Assert.Contains("data-chart-type=\"column\"", svg);
            Assert.Contains("data-chart-type=\"pie\"", svg);
            Assert.Contains("Quarterly Revenue", svg);
            Assert.Contains("Revenue Share", svg);
            Assert.Contains("<path d=\"M ", svg); // Pie wedge vector path
        }
    }
}
