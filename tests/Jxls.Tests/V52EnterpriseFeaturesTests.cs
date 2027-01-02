using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Xml.Linq;
using Jxls.Builder;
using Jxls.Cli;
using Jxls.Npoi.Export;
using Jxls.Transform.Npoi;
using Jxls.Validation.Npoi;
using NPOI.OpenXmlFormats.Spreadsheet;
using NPOI.SS.UserModel;
using NPOI.SS.Util;
using NPOI.XSSF.UserModel;
using Xunit;

namespace Jxls.Tests
{
    public class V52EnterpriseFeaturesTests
    {
        private static void AddComment(XSSFSheet sheet, ICell cell, string text)
        {
            var drawing = sheet.CreateDrawingPatriarch();
            var anchor = drawing.CreateAnchor(0, 0, 0, 0, cell.ColumnIndex, cell.RowIndex, cell.ColumnIndex + 3, cell.RowIndex + 3);
            var comment = drawing.CreateCellComment(anchor);
            comment.String = new XSSFRichTextString(text);
            cell.CellComment = comment;
        }

        private static byte[] WorkbookToBytes(XSSFWorkbook wb)
        {
            using var ms = new MemoryStream();
            wb.Write(ms, leaveOpen: true);
            return ms.ToArray();
        }

        private static XSSFWorkbook FillTemplate(byte[] templateBytes, IDictionary<string, object?> data, Action<JxlsNpoiTemplateFillerBuilder>? configure = null)
        {
            using var input = new MemoryStream(templateBytes);
            using var output = new MemoryStream();
            var builder = JxlsNpoiTemplateFillerBuilder.NewInstance().WithTemplate(input);
            configure?.Invoke(builder);
            builder.BuildAndFill(data, new JxlsOutputStream(output));
            return new XSSFWorkbook(new MemoryStream(output.ToArray()));
        }

        private static string ReadChartXml(XSSFChart chart)
        {
            using var stream = chart.GetPackagePart().GetInputStream();
            using var reader = new StreamReader(stream);
            return reader.ReadToEnd();
        }

        // ============================================================
        // Feature #5: Declarative Native Excel Charts (jx:chart)
        // ============================================================

        [Fact]
        public void TC21_JxChart_ColumnChart_AutoBindsExpandedJxEachRanges()
        {
            using var tpl = new XSSFWorkbook();
            var sheet = (XSSFSheet)tpl.CreateSheet("Sales");

            var r0 = sheet.CreateRow(0);
            r0.CreateCell(0).SetCellValue("Month");
            r0.CreateCell(1).SetCellValue("Revenue");
            r0.CreateCell(2).SetCellValue("Cost");
            AddComment(sheet, r0.GetCell(0), "jx:area(lastCell=\"E2\")");

            var r1 = sheet.CreateRow(1);
            r1.CreateCell(0).SetCellValue("${m.Name}");
            r1.CreateCell(1).SetCellValue("${m.Revenue}");
            r1.CreateCell(2).SetCellValue("${m.Cost}");
            r1.CreateCell(4).SetCellValue("");
            AddComment(sheet, r1.GetCell(0), "jx:each(items=\"months\" var=\"m\" lastCell=\"C2\")");
            AddComment(sheet, r1.GetCell(4), "jx:chart(lastCell=\"E2\" type=\"column\" categories=\"A2:A2\" series=\"B2:B2,C2:C2\" seriesTitles=\"Revenue,Cost\" title=\"${chartTitle}\" width=\"8\" height=\"12\" legend=\"bottom\")");

            var data = new Dictionary<string, object?>
            {
                ["chartTitle"] = "Q1-Q4 Sales",
                ["months"] = new[]
                {
                    new { Name = "Jan", Revenue = 120.0, Cost = 70.0 },
                    new { Name = "Feb", Revenue = 150.0, Cost = 80.0 },
                    new { Name = "Mar", Revenue = 180.0, Cost = 95.0 },
                    new { Name = "Apr", Revenue = 210.0, Cost = 100.0 }
                }
            };

            using var outWb = FillTemplate(WorkbookToBytes(tpl), data);
            var outSheet = (XSSFSheet)outWb.GetSheet("Sales");
            var drawing = (XSSFDrawing)outSheet.DrawingPatriarch;
            Assert.NotNull(drawing);

            var charts = drawing.GetCharts();
            Assert.Single(charts);

            string xml = ReadChartXml(charts[0]);
            Assert.Contains("Q1-Q4 Sales", xml);
            Assert.Contains("$A$2:$A$5", xml);
            Assert.Contains("$B$2:$B$5", xml);
            Assert.Contains("$C$2:$C$5", xml);
            Assert.Contains("barChart", xml);
        }

        [Theory]
        [InlineData("pie", "pieChart")]
        [InlineData("bar", "barChart")]
        [InlineData("line", "lineChart")]
        [InlineData("area", "areaChart")]
        [InlineData("scatter", "scatterChart")]
        public void TC22_JxChart_SupportsAllChartTypes(string chartType, string expectedXmlElement)
        {
            using var tpl = new XSSFWorkbook();
            var sheet = (XSSFSheet)tpl.CreateSheet("Data");

            var r0 = sheet.CreateRow(0);
            r0.CreateCell(0).SetCellValue("X");
            r0.CreateCell(1).SetCellValue("Y");
            AddComment(sheet, r0.GetCell(0), "jx:area(lastCell=\"D2\")");

            var r1 = sheet.CreateRow(1);
            r1.CreateCell(0).SetCellValue("${p.X}");
            r1.CreateCell(1).SetCellValue("${p.Y}");
            r1.CreateCell(3).SetCellValue("");
            AddComment(sheet, r1.GetCell(0), "jx:each(items=\"pts\" var=\"p\" lastCell=\"B2\")");
            AddComment(sheet, r1.GetCell(3), $"jx:chart(lastCell=\"D2\" type=\"{chartType}\" categories=\"A2:A2\" series=\"B2:B2\" title=\"Test {chartType}\")");

            var data = new Dictionary<string, object?>
            {
                ["pts"] = new[]
                {
                    new { X = 1.0, Y = 10.0 },
                    new { X = 2.0, Y = 25.0 },
                    new { X = 3.0, Y = 40.0 }
                }
            };

            using var outWb = FillTemplate(WorkbookToBytes(tpl), data);
            var outSheet = (XSSFSheet)outWb.GetSheet("Data");
            var drawing = (XSSFDrawing)outSheet.DrawingPatriarch;
            var charts = drawing.GetCharts();
            Assert.Single(charts);

            string xml = ReadChartXml(charts[0]);
            Assert.Contains(expectedXmlElement, xml);
            Assert.Contains("$B$2:$B$4", xml);
        }

        // ============================================================
        // Feature #6: Rich Conditional Formatting (jx:format)
        // ============================================================

        [Fact]
        public void TC23_JxFormat_DataBar_ConsolidatesAcrossExpandedJxEachRows()
        {
            using var tpl = new XSSFWorkbook();
            var sheet = (XSSFSheet)tpl.CreateSheet("Metrics");

            var r0 = sheet.CreateRow(0);
            r0.CreateCell(0).SetCellValue("Metric");
            r0.CreateCell(1).SetCellValue("Score");
            AddComment(sheet, r0.GetCell(0), "jx:area(lastCell=\"B2\")");

            var r1 = sheet.CreateRow(1);
            r1.CreateCell(0).SetCellValue("${m.Name}");
            r1.CreateCell(1).SetCellValue("${m.Score}");
            AddComment(sheet, r1.GetCell(0), "jx:each(items=\"items\" var=\"m\" lastCell=\"B2\")");
            AddComment(sheet, r1.GetCell(1), "jx:format(lastCell=\"B2\" type=\"dataBar\" color=\"#3B82F6\")");

            var data = new Dictionary<string, object?>
            {
                ["items"] = new[]
                {
                    new { Name = "A", Score = 20 },
                    new { Name = "B", Score = 50 },
                    new { Name = "C", Score = 85 },
                    new { Name = "D", Score = 100 }
                }
            };

            using var outWb = FillTemplate(WorkbookToBytes(tpl), data);
            var outSheet = outWb.GetSheet("Metrics");
            var cf = outSheet.SheetConditionalFormatting;

            Assert.Equal(1, cf.NumConditionalFormattings);
            var formatting = cf.GetConditionalFormattingAt(0);
            var range = formatting.GetFormattingRanges().Single();
            Assert.Equal("B2:B5", range.FormatAsString());
            Assert.NotNull(formatting.GetRule(0).DataBarFormatting);
        }

        [Fact]
        public void TC24_JxFormat_ColorScale_SupportsThreeColorAndTwoColor()
        {
            using var tpl = new XSSFWorkbook();
            var sheet = (XSSFSheet)tpl.CreateSheet("Heatmap");

            var r0 = sheet.CreateRow(0);
            r0.CreateCell(0).SetCellValue("ThreeColor");
            r0.CreateCell(1).SetCellValue("TwoColor");
            AddComment(sheet, r0.GetCell(0), "jx:area(lastCell=\"B2\")");

            var r1 = sheet.CreateRow(1);
            r1.CreateCell(0).SetCellValue("${v.A}");
            r1.CreateCell(1).SetCellValue("${v.B}");
            AddComment(sheet, r1.GetCell(0), "jx:each(items=\"rows\" var=\"v\" lastCell=\"B2\")\njx:format(lastCell=\"A2\" type=\"colorScale\" minColor=\"#F8696B\" midColor=\"#FFEB84\" maxColor=\"#63BE7B\")");
            AddComment(sheet, r1.GetCell(1), "jx:format(lastCell=\"B2\" type=\"colorScale\" minColor=\"#FFFFFF\" maxColor=\"#1D4ED8\")");

            var data = new Dictionary<string, object?>
            {
                ["rows"] = new[] { new { A = 10, B = 1 }, new { A = 50, B = 5 }, new { A = 90, B = 10 } }
            };

            using var outWb = FillTemplate(WorkbookToBytes(tpl), data);
            var cf = outWb.GetSheet("Heatmap").SheetConditionalFormatting;
            Assert.Equal(2, cf.NumConditionalFormattings);

            var scale3 = cf.GetConditionalFormattingAt(0).GetRule(0).ColorScaleFormatting;
            var scale2 = cf.GetConditionalFormattingAt(1).GetRule(0).ColorScaleFormatting;
            Assert.NotNull(scale3);
            Assert.NotNull(scale2);
            Assert.Equal(3, scale3.NumControlPoints);
            Assert.Equal(2, scale2.NumControlPoints);
        }

        [Fact]
        public void TC25_JxFormat_IconSet_AppliesToExpandedColumn()
        {
            using var tpl = new XSSFWorkbook();
            var sheet = (XSSFSheet)tpl.CreateSheet("KPI");

            var r0 = sheet.CreateRow(0);
            r0.CreateCell(0).SetCellValue("KPI");
            AddComment(sheet, r0.GetCell(0), "jx:area(lastCell=\"A2\")");

            var r1 = sheet.CreateRow(1);
            r1.CreateCell(0).SetCellValue("${k.Val}");
            AddComment(sheet, r1.GetCell(0), "jx:each(items=\"kpis\" var=\"k\" lastCell=\"A2\")\njx:format(lastCell=\"A2\" type=\"iconSet\" iconSet=\"3TrafficLights1\")");

            var data = new Dictionary<string, object?>
            {
                ["kpis"] = new[] { new { Val = 10 }, new { Val = 50 }, new { Val = 95 } }
            };

            using var outWb = FillTemplate(WorkbookToBytes(tpl), data);
            var cf = outWb.GetSheet("KPI").SheetConditionalFormatting;
            Assert.Equal(1, cf.NumConditionalFormattings);
            Assert.Equal("A2:A4", cf.GetConditionalFormattingAt(0).GetFormattingRanges().Single().FormatAsString());
            Assert.NotNull(cf.GetConditionalFormattingAt(0).GetRule(0).MultiStateFormatting);
        }

        [Fact]
        public void TC26_JxFormat_CellIs_Expression_Top10_Duplicate_AllCreateValidRules()
        {
            using var tpl = new XSSFWorkbook();
            var sheet = (XSSFSheet)tpl.CreateSheet("Rules");

            var r0 = sheet.CreateRow(0);
            r0.CreateCell(0).SetCellValue("CellIs");
            r0.CreateCell(1).SetCellValue("Expr");
            r0.CreateCell(2).SetCellValue("Top10");
            r0.CreateCell(3).SetCellValue("Dup");
            AddComment(sheet, r0.GetCell(0), "jx:area(lastCell=\"D2\")");

            var r1 = sheet.CreateRow(1);
            r1.CreateCell(0).SetCellValue("${r.V}");
            r1.CreateCell(1).SetCellValue("${r.V}");
            r1.CreateCell(2).SetCellValue("${r.V}");
            r1.CreateCell(3).SetCellValue("${r.Tag}");
            AddComment(sheet, r1.GetCell(0), "jx:each(items=\"rows\" var=\"r\" lastCell=\"D2\")\njx:format(lastCell=\"A2\" type=\"cellIs\" operator=\"gt\" formula=\"50\" color=\"#DCFCE7\" fontColor=\"#166534\")");
            AddComment(sheet, r1.GetCell(1), "jx:format(lastCell=\"B2\" type=\"expression\" formula=\"B2>50\" color=\"#FEF08A\")");
            AddComment(sheet, r1.GetCell(2), "jx:format(lastCell=\"C2\" type=\"top10\" rank=\"2\" color=\"#DBEAFE\")");
            AddComment(sheet, r1.GetCell(3), "jx:format(lastCell=\"D2\" type=\"duplicate\" color=\"#FEE2E2\" fontColor=\"#991B1B\")");

            var data = new Dictionary<string, object?>
            {
                ["rows"] = new[]
                {
                    new { V = 10, Tag = "A" },
                    new { V = 60, Tag = "B" },
                    new { V = 90, Tag = "A" }
                }
            };

            using var outWb = FillTemplate(WorkbookToBytes(tpl), data);
            var xssfSheet = (XSSFSheet)outWb.GetSheet("Rules");
            var ctCfs = xssfSheet.GetCTWorksheet().conditionalFormatting;
            Assert.Equal(4, ctCfs.Count);
            Assert.Contains(ctCfs, c => c.cfRule.Any(r => r.type == ST_CfType.top10 && r.rank == 2));
            Assert.Contains(ctCfs, c => c.cfRule.Any(r => r.type == ST_CfType.duplicateValues));
        }

        // ============================================================
        // Feature #7: Pure-Managed Sheet/Range -> SVG Export
        // ============================================================

        [Fact]
        public void TC27_SvgExport_ProducesValidEscapedSvgWithFillsAndMerges()
        {
            using var wb = new XSSFWorkbook();
            var sheet = (XSSFSheet)wb.CreateSheet("Summary");

            var headerStyle = (XSSFCellStyle)wb.CreateCellStyle();
            headerStyle.FillPattern = FillPattern.SolidForeground;
            headerStyle.SetFillForegroundColor(new XSSFColor(new byte[] { 0x1E, 0x3A, 0x8A }, null));
            var headerFont = (XSSFFont)wb.CreateFont();
            headerFont.IsBold = true;
            headerFont.SetColor(new XSSFColor(new byte[] { 0xFF, 0xFF, 0xFF }, null));
            headerStyle.SetFont(headerFont);

            var r0 = sheet.CreateRow(0);
            var c0 = r0.CreateCell(0);
            c0.SetCellValue("Q4 Report <script>&\"test\"");
            c0.CellStyle = headerStyle;
            sheet.AddMergedRegion(new CellRangeAddress(0, 0, 0, 1));

            var r1 = sheet.CreateRow(1);
            r1.CreateCell(0).SetCellValue("Revenue");
            r1.CreateCell(1).SetCellValue(12500.5);

            string svg = NpoiSvgExporter.ExportToString(wb);

            // Must parse as strict valid XML
            var doc = XDocument.Parse(svg);
            Assert.Equal("svg", doc.Root!.Name.LocalName);
            Assert.Contains("#1E3A8A", svg);
            Assert.Contains("font-weight=\"bold\"", svg);
            Assert.Contains("Q4 Report &lt;script&gt;&amp;&quot;test&quot;", svg);
            Assert.DoesNotContain("<script>", svg);
            Assert.Contains("12500.5", svg);
        }

        [Fact]
        public void TC28_SvgExport_RangeCrop_And_ExportAllSheets()
        {
            using var wb = new XSSFWorkbook();
            var s1 = wb.CreateSheet("S1");
            s1.CreateRow(0).CreateCell(0).SetCellValue("Inside");
            s1.CreateRow(5).CreateCell(5).SetCellValue("Outside");

            var s2 = wb.CreateSheet("S2");
            s2.CreateRow(0).CreateCell(0).SetCellValue("SecondSheet");

            string cropped = NpoiSvgExporter.ExportToString(wb, new SvgExportOptions { SheetName = "S1", Range = "A1:B2" });
            Assert.Contains("Inside", cropped);
            Assert.DoesNotContain("Outside", cropped);

            var all = NpoiSvgExporter.ExportAllSheets(wb);
            Assert.Equal(2, all.Count);
            Assert.Contains("SecondSheet", all["S2"]);
        }

        [Fact]
        public void TC29_SvgExport_EmbedsWorksheetPicturesAsBase64Image()
        {
            using var wb = new XSSFWorkbook();
            var sheet = (XSSFSheet)wb.CreateSheet("Logo");
            sheet.CreateRow(0).CreateCell(0).SetCellValue("Header");

            // Minimal 1x1 valid PNG
            byte[] png1x1 = Convert.FromBase64String("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==");
            int picIdx = wb.AddPicture(png1x1, PictureType.PNG);
            var drawing = sheet.CreateDrawingPatriarch();
            var anchor = drawing.CreateAnchor(0, 0, 0, 0, 0, 1, 2, 3);
            drawing.CreatePicture(anchor, picIdx);

            string svg = NpoiSvgExporter.ExportToString(wb);
            var doc = XDocument.Parse(svg);
            Assert.NotNull(doc.Root);
            Assert.Contains("data:image/png;base64,", svg);
        }

        // ============================================================
        // Feature #8: jx:checkbox & WithSheetView
        // ============================================================

        [Fact]
        public void TC30_JxCheckbox_RendersStyledSymbolsAndNativeBoolean()
        {
            using var tpl = new XSSFWorkbook();
            var sheet = (XSSFSheet)tpl.CreateSheet("Tasks");

            var r0 = sheet.CreateRow(0);
            r0.CreateCell(0).SetCellValue("Task");
            r0.CreateCell(1).SetCellValue("Done");
            r0.CreateCell(2).SetCellValue("NativeBool");
            AddComment(sheet, r0.GetCell(0), "jx:area(lastCell=\"C2\")");

            var r1 = sheet.CreateRow(1);
            r1.CreateCell(0).SetCellValue("${t.Title}");
            r1.CreateCell(1).SetCellValue("");
            r1.CreateCell(2).SetCellValue("");
            AddComment(sheet, r1.GetCell(0), "jx:each(items=\"tasks\" var=\"t\" lastCell=\"C2\")");
            AddComment(sheet, r1.GetCell(1), "jx:checkbox(lastCell=\"B2\" value=\"${t.Done}\" checkedText=\"☑\" uncheckedText=\"☐\")");
            AddComment(sheet, r1.GetCell(2), "jx:checkbox(lastCell=\"C2\" value=\"${t.Done}\" nativeBoolean=\"true\")");

            var data = new Dictionary<string, object?>
            {
                ["tasks"] = new[]
                {
                    new { Title = "Ship v5.1", Done = true },
                    new { Title = "Ship v6.0", Done = false }
                }
            };

            using var outWb = FillTemplate(WorkbookToBytes(tpl), data);
            var outSheet = outWb.GetSheet("Tasks");

            Assert.Equal("☑", outSheet.GetRow(1).GetCell(1).StringCellValue);
            Assert.Equal("☐", outSheet.GetRow(2).GetCell(1).StringCellValue);
            Assert.Equal(HorizontalAlignment.Center, outSheet.GetRow(1).GetCell(1).CellStyle.Alignment);

            Assert.Equal(CellType.Boolean, outSheet.GetRow(1).GetCell(2).CellType);
            Assert.True(outSheet.GetRow(1).GetCell(2).BooleanCellValue);
            Assert.False(outSheet.GetRow(2).GetCell(2).BooleanCellValue);
        }

        [Fact]
        public void TC31_WithSheetView_AppliesTabColorGridlinesZoomAndVeryHidden()
        {
            using var tpl = new XSSFWorkbook();
            var main = (XSSFSheet)tpl.CreateSheet("Dashboard");
            var c0 = main.CreateRow(0).CreateCell(0);
            c0.SetCellValue("Hello ${user}");
            AddComment(main, c0, "jx:area(lastCell=\"A1\")");

            var secret = (XSSFSheet)tpl.CreateSheet("AuditData");
            secret.CreateRow(0).CreateCell(0).SetCellValue("Internal");

            var data = new Dictionary<string, object?> { ["user"] = "Admin" };

            using var outWb = FillTemplate(WorkbookToBytes(tpl), data, b => b
                .WithSheetView("Dashboard", v =>
                {
                    v.TabColorHex = "#2563EB";
                    v.ShowGridLines = false;
                    v.ZoomPercent = 85;
                    v.DisplayFormulas = true;
                    v.RightToLeft = true;
                    v.IsActiveSheet = true;
                })
                .WithSheetView("AuditData", v =>
                {
                    v.Visibility = JxlsSheetVisibility.VeryHidden;
                }));

            var dash = (XSSFSheet)outWb.GetSheet("Dashboard");
            Assert.False(dash.DisplayGridlines);
            Assert.True(dash.DisplayFormulas);
            Assert.True(dash.IsRightToLeft);
            Assert.NotNull(dash.TabColor);
            Assert.Equal(new byte[] { 0x25, 0x63, 0xEB }, dash.TabColor.RGB);

            int auditIdx = outWb.GetSheetIndex("AuditData");
            Assert.True(outWb.IsSheetVeryHidden(auditIdx));
        }

        // ============================================================
        // Validator & CLI Integration
        // ============================================================

        [Fact]
        public void TC32_Validator_RecognizesChartFormatAndCheckboxBuiltInCommands()
        {
            using var tpl = new XSSFWorkbook();
            var sheet = (XSSFSheet)tpl.CreateSheet("S1");
            var r0 = sheet.CreateRow(0);
            r0.CreateCell(0).SetCellValue("Val");
            r0.CreateCell(1).SetCellValue("Flag");
            r0.CreateCell(2).SetCellValue("");
            AddComment(sheet, r0.GetCell(0), "jx:area(lastCell=\"C2\")");

            var r1 = sheet.CreateRow(1);
            r1.CreateCell(0).SetCellValue("${v}");
            r1.CreateCell(1).SetCellValue("");
            r1.CreateCell(2).SetCellValue("");
            AddComment(sheet, r1.GetCell(0), "jx:format(lastCell=\"A2\" type=\"dataBar\" color=\"#3B82F6\")");
            AddComment(sheet, r1.GetCell(1), "jx:checkbox(lastCell=\"B2\" value=\"${ok}\")");
            AddComment(sheet, r1.GetCell(2), "jx:chart(lastCell=\"C2\" type=\"line\" categories=\"A2:A2\" series=\"A2:A2\")");

            using var ms = new MemoryStream(WorkbookToBytes(tpl));
            var result = JxlsTemplateValidator.Validate(ms);
            Assert.True(result.IsValid, string.Join("; ", result.Issues.Select(i => $"{i.Code}:{i.Message}")));
            Assert.Empty(result.Issues);
        }

        [Fact]
        public void TC33_Cli_FillFormatSvg_GeneratesValidSvgFile()
        {
            string tempDir = Path.Combine(Path.GetTempPath(), "jxls-v52-cli-" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(tempDir);
            try
            {
                string tplPath = Path.Combine(tempDir, "tpl.xlsx");
                string dataPath = Path.Combine(tempDir, "data.json");
                string outSvgPath = Path.Combine(tempDir, "out.svg");

                using (var wb = new XSSFWorkbook())
                {
                    var s = (XSSFSheet)wb.CreateSheet("Sheet1");
                    var c = s.CreateRow(0).CreateCell(0);
                    c.SetCellValue("Total: ${amount}");
                    AddComment(s, c, "jx:area(lastCell=\"A1\")");
                    File.WriteAllBytes(tplPath, WorkbookToBytes(wb));
                }

                File.WriteAllText(dataPath, "{\"amount\": 999}");

                using var stdout = new StringWriter();
                using var stderr = new StringWriter();
                int exitCode = CliRunner.Run(new[] { "fill", tplPath, "--data", dataPath, "--out", outSvgPath, "--format", "svg" }, stdout, stderr);

                Assert.Equal(0, exitCode);
                Assert.True(File.Exists(outSvgPath));
                string svg = File.ReadAllText(outSvgPath);
                var doc = XDocument.Parse(svg);
                Assert.Equal("svg", doc.Root!.Name.LocalName);
                Assert.Contains("Total: 999", svg);
            }
            finally
            {
                if (Directory.Exists(tempDir)) Directory.Delete(tempDir, true);
            }
        }
    }
}
