using System;
using System.Collections.Generic;
using System.Linq;
using Jxls.Command.Npoi;
using Jxls.Common;
using NPOI.OpenXmlFormats.Dml.Chart;
using NPOI.SS.UserModel;
using NPOI.SS.Util;
using NPOI.XDDF.UserModel.Chart;
using NPOI.XSSF.Streaming;
using NPOI.XSSF.UserModel;

namespace Jxls.Transform.Npoi
{
    /// <summary>
    /// Pre-write action that materializes <c>jx:chart</c> definitions into native OOXML <see cref="XSSFChart"/>
    /// objects after all <c>jx:each</c> areas have expanded, automatically resolving dynamic target ranges.
    /// Automatically registered by <see cref="JxlsNpoiTemplateFillerBuilder"/>.
    /// </summary>
    public sealed class ChartPreWriteAction : IPreWriteAction
    {
        public void PreWrite(ITransformer transformer, IPublicContext context)
        {
            if (transformer is not NpoiTransformer npoiTransformer)
            {
                return;
            }

            var workbook = npoiTransformer.Workbook;
            var targetWb = workbook is SXSSFWorkbook sxssf ? (IWorkbook)sxssf.XssfWorkbook : workbook;

            if (!ChartCommand.WorkbookCharts.TryGetValue(targetWb, out var charts) || charts.Count == 0)
            {
                return;
            }

            if (targetWb is not XSSFWorkbook xssfWorkbook)
            {
                return; // Native OOXML charts require .xlsx
            }

            List<ChartDefinition> snapshot;
            lock (charts)
            {
                snapshot = charts.ToList();
                charts.Clear();
            }

            foreach (var def in snapshot)
            {
                var anchorSheet = xssfWorkbook.GetSheet(def.AnchorSheetName) as XSSFSheet;
                if (anchorSheet == null) continue;

                var drawing = (XSSFDrawing)anchorSheet.CreateDrawingPatriarch();
                var anchor = drawing.CreateAnchor(
                    0, 0, 0, 0,
                    def.AnchorCol, def.AnchorRow,
                    def.AnchorCol + def.WidthCols, def.AnchorRow + def.HeightRows);

                var chart = (XSSFChart)drawing.CreateChart(anchor);

                if (!string.IsNullOrWhiteSpace(def.Title))
                {
                    chart.SetTitleText(def.Title);
                    chart.TitleOverlay = false;
                }

                ConfigureLegend(chart, def.LegendPosition);

                var (catSheet, catRange) = ResolveExpandedRange(
                    npoiTransformer, xssfWorkbook, def.CategoriesRange, def.SourceSheetName, def.AnchorSheetName);

                var resolvedSeries = new List<(XSSFSheet Sheet, CellRangeAddress Range, string? Title)>();
                for (int i = 0; i < def.SeriesRanges.Count; i++)
                {
                    var (serSheet, serRange) = ResolveExpandedRange(
                        npoiTransformer, xssfWorkbook, def.SeriesRanges[i], def.SourceSheetName, def.AnchorSheetName);
                    if (serSheet != null && serRange != null)
                    {
                        string? serTitle = i < def.SeriesTitles.Count ? def.SeriesTitles[i] : null;
                        resolvedSeries.Add((serSheet, serRange, serTitle));
                    }
                }

                if (resolvedSeries.Count == 0)
                {
                    continue;
                }

                var resolvedSecondary = new List<(XSSFSheet Sheet, CellRangeAddress Range, string? Title)>();
                for (int i = 0; i < def.SecondarySeriesRanges.Count; i++)
                {
                    var (serSheet, serRange) = ResolveExpandedRange(
                        npoiTransformer, xssfWorkbook, def.SecondarySeriesRanges[i], def.SourceSheetName, def.AnchorSheetName);
                    if (serSheet != null && serRange != null)
                    {
                        string? serTitle = i < def.SecondarySeriesTitles.Count ? def.SecondarySeriesTitles[i] : null;
                        resolvedSecondary.Add((serSheet, serRange, serTitle));
                    }
                }

                PlotChart(chart, def, catSheet, catRange, resolvedSeries, resolvedSecondary);
                ApplyChartDecorations(chart, def);
            }
        }

        private static void ConfigureLegend(XSSFChart chart, string legendPos)
        {
            if (string.Equals(legendPos, "none", StringComparison.OrdinalIgnoreCase))
            {
                return;
            }

            var legend = chart.GetOrAddLegend();
            legend.Position = legendPos switch
            {
                "top" => LegendPosition.Top,
                "left" => LegendPosition.Left,
                "right" => LegendPosition.Right,
                _ => LegendPosition.Bottom
            };
        }

        private static void PlotChart(
            XSSFChart chart,
            ChartDefinition def,
            XSSFSheet? catSheet,
            CellRangeAddress? catRange,
            List<(XSSFSheet Sheet, CellRangeAddress Range, string? Title)> seriesList,
            List<(XSSFSheet Sheet, CellRangeAddress Range, string? Title)> secondarySeriesList)
        {
            string chartType = def.ChartType;
            bool isScatter = string.Equals(chartType, "scatter", StringComparison.OrdinalIgnoreCase);
            bool isNumericCategory = isScatter || IsRangeNumeric(catSheet, catRange);

            if (isNumericCategory)
            {
                PlotTypedChart<double>(
                    chart,
                    def,
                    seriesList,
                    secondarySeriesList,
                    () => (catSheet != null && catRange != null)
                        ? XDDFDataSourcesFactory.FromNumericCellRange(catSheet, catRange)
                        : XDDFDataSourcesFactory.FromArray(
                            Enumerable.Range(1, Math.Max(1, seriesList[0].Range.LastRow - seriesList[0].Range.FirstRow + 1))
                                .Select(v => (double)v).ToArray(),
                            null));
            }
            else
            {
                PlotTypedChart<string>(
                    chart,
                    def,
                    seriesList,
                    secondarySeriesList,
                    () => (catSheet != null && catRange != null)
                        ? XDDFDataSourcesFactory.FromStringCellRange(catSheet, catRange)
                        : XDDFDataSourcesFactory.FromArray(
                            Enumerable.Range(1, Math.Max(1, seriesList[0].Range.LastRow - seriesList[0].Range.FirstRow + 1))
                                .Select(v => v.ToString()).ToArray(),
                            null));
            }
        }

        private static void PlotTypedChart<TCat>(
            XSSFChart chart,
            ChartDefinition def,
            List<(XSSFSheet Sheet, CellRangeAddress Range, string? Title)> seriesList,
            List<(XSSFSheet Sheet, CellRangeAddress Range, string? Title)> secondarySeriesList,
            Func<IXDDFDataSource<TCat>> createCategories)
        {
            string chartType = def.ChartType;
            bool isPie = string.Equals(chartType, "pie", StringComparison.OrdinalIgnoreCase) ||
                         string.Equals(chartType, "pie3d", StringComparison.OrdinalIgnoreCase);
            bool isDoughnut = string.Equals(chartType, "doughnut", StringComparison.OrdinalIgnoreCase);
            bool isRadar = string.Equals(chartType, "radar", StringComparison.OrdinalIgnoreCase);
            bool isScatter = string.Equals(chartType, "scatter", StringComparison.OrdinalIgnoreCase);
            bool isCombo = string.Equals(chartType, "combo", StringComparison.OrdinalIgnoreCase);

            var categories = createCategories();

            if (isCombo)
            {
                var xAxis = chart.CreateCategoryAxis(AxisPosition.Bottom);
                var leftYAxis = chart.CreateValueAxis(AxisPosition.Left);
                leftYAxis.Crosses = AxisCrosses.AutoZero;

                var primaryData = chart.CreateData<TCat, double>(ChartTypes.BAR, xAxis, leftYAxis);
                if (primaryData is XDDFBarChartData<TCat, double> primaryBar)
                {
                    primaryBar.BarDirection = BarDirection.Col;
                    ApplyBarStacking(primaryBar, def.Stacking);
                }

                foreach (var (serSheet, serRange, serTitle) in seriesList)
                {
                    var values = XDDFDataSourcesFactory.FromNumericCellRange(serSheet, serRange);
                    var series = primaryData.AddSeries(categories, values);
                    ApplySeriesTitle(series, serSheet, serRange, serTitle);
                }
                chart.Plot(primaryData);

                if (secondarySeriesList.Count > 0)
                {
                    var rightYAxis = chart.CreateValueAxis(AxisPosition.Right);
                    rightYAxis.Crosses = AxisCrosses.Max;
                    var secType = string.Equals(def.SecondaryChartType, "area", StringComparison.OrdinalIgnoreCase)
                        ? ChartTypes.AREA
                        : ChartTypes.LINE;
                    var secData = chart.CreateData<TCat, double>(secType, xAxis, rightYAxis);
                    foreach (var (serSheet, serRange, serTitle) in secondarySeriesList)
                    {
                        var values = XDDFDataSourcesFactory.FromNumericCellRange(serSheet, serRange);
                        var series = secData.AddSeries(categories, values);
                        ApplySeriesTitle(series, serSheet, serRange, serTitle);
                    }
                    chart.Plot(secData);
                }
                return;
            }

            XDDFChartData<TCat, double> data;
            if (isPie)
            {
                var pieType = string.Equals(chartType, "pie3d", StringComparison.OrdinalIgnoreCase)
                    ? ChartTypes.PIE3D
                    : ChartTypes.PIE;
                data = chart.CreateData<TCat, double>(pieType, null, null);
            }
            else if (isDoughnut)
            {
                // NPOI XDDF ChartTypes lacks DOUGHNUT; plot as PIE then convert CT_PieChart -> CT_DoughnutChart
                data = chart.CreateData<TCat, double>(ChartTypes.PIE, null, null);
            }
            else if (isRadar)
            {
                var xAxis = chart.CreateCategoryAxis(AxisPosition.Bottom);
                var yAxis = chart.CreateValueAxis(AxisPosition.Left);
                data = chart.CreateData<TCat, double>(ChartTypes.RADAR, xAxis, yAxis);
            }
            else if (isScatter)
            {
                var xAxis = chart.CreateValueAxis(AxisPosition.Bottom);
                var yAxis = chart.CreateValueAxis(AxisPosition.Left);
                yAxis.Crosses = AxisCrosses.AutoZero;
                data = chart.CreateData<TCat, double>(ChartTypes.SCATTER, xAxis, yAxis);
            }
            else
            {
                var xAxis = chart.CreateCategoryAxis(AxisPosition.Bottom);
                var yAxis = chart.CreateValueAxis(AxisPosition.Left);
                yAxis.Crosses = AxisCrosses.AutoZero;

                var xddfType = chartType switch
                {
                    "bar" => ChartTypes.BAR,
                    "bar3d" => ChartTypes.BAR3D,
                    "line" => ChartTypes.LINE,
                    "line3d" => ChartTypes.LINE3D,
                    "area" => ChartTypes.AREA,
                    "area3d" => ChartTypes.AREA3D,
                    _ => ChartTypes.BAR
                };

                data = chart.CreateData<TCat, double>(xddfType, xAxis, yAxis);
                if (data is XDDFBarChartData<TCat, double> barData)
                {
                    barData.BarDirection = string.Equals(chartType, "bar", StringComparison.OrdinalIgnoreCase)
                        ? BarDirection.Bar
                        : BarDirection.Col;
                    ApplyBarStacking(barData, def.Stacking);
                }
            }

            foreach (var (serSheet, serRange, serTitle) in seriesList)
            {
                var values = XDDFDataSourcesFactory.FromNumericCellRange(serSheet, serRange);
                var series = data.AddSeries(categories, values);
                ApplySeriesTitle(series, serSheet, serRange, serTitle);
            }

            chart.Plot(data);
        }

        private static void ApplyBarStacking<TCat>(XDDFBarChartData<TCat, double> barData, string stacking)
        {
            if (string.Equals(stacking, "stacked", StringComparison.OrdinalIgnoreCase))
            {
                barData.BarGrouping = BarGrouping.Stacked;
            }
            else if (string.Equals(stacking, "percentstacked", StringComparison.OrdinalIgnoreCase))
            {
                barData.BarGrouping = BarGrouping.PercentStacked;
            }
            else
            {
                barData.BarGrouping = BarGrouping.Clustered;
            }
        }

        private static void ApplyChartDecorations(XSSFChart chart, ChartDefinition def)
        {
            var plot = chart.GetCTChart()?.plotArea;
            if (plot == null) return;

            if (string.Equals(def.ChartType, "doughnut", StringComparison.OrdinalIgnoreCase) &&
                plot.pieChart != null && plot.pieChart.Count > 0)
            {
                var pc = plot.pieChart[0];
                plot.doughnutChart ??= new List<CT_DoughnutChart>();
                plot.doughnutChart.Add(new CT_DoughnutChart
                {
                    varyColors = pc.varyColors,
                    ser = pc.ser,
                    dLbls = pc.dLbls,
                    holeSize = new CT_HoleSize { val = 50 }
                });
                plot.pieChart.Clear();
            }

            bool showVal = string.Equals(def.ShowDataLabels, "value", StringComparison.OrdinalIgnoreCase) ||
                           string.Equals(def.ShowDataLabels, "true", StringComparison.OrdinalIgnoreCase);
            bool showPct = string.Equals(def.ShowDataLabels, "percent", StringComparison.OrdinalIgnoreCase);
            bool wantLabels = showVal || showPct;

            bool wantTrendline = string.Equals(def.Trendline, "linear", StringComparison.OrdinalIgnoreCase) ||
                                 string.Equals(def.Trendline, "movingavg", StringComparison.OrdinalIgnoreCase);
            var trendType = string.Equals(def.Trendline, "movingavg", StringComparison.OrdinalIgnoreCase)
                ? ST_TrendlineType.movingAvg
                : ST_TrendlineType.linear;

            if (!wantLabels && !wantTrendline) return;

            if (plot.barChart != null)
            {
                foreach (var bc in plot.barChart)
                {
                    if (wantLabels) bc.dLbls = BuildDataLabels(showVal, showPct);
                    if (wantTrendline && bc.ser != null && bc.ser.Count > 0)
                    {
                        bc.ser[0].trendline ??= new List<CT_Trendline>();
                        bc.ser[0].trendline.Add(new CT_Trendline { trendlineType = new CT_TrendlineType { val = trendType } });
                    }
                }
            }

            if (plot.lineChart != null)
            {
                foreach (var lc in plot.lineChart)
                {
                    if (wantLabels) lc.dLbls = BuildDataLabels(showVal, showPct);
                    if (wantTrendline && lc.ser != null && lc.ser.Count > 0)
                    {
                        lc.ser[0].trendline ??= new List<CT_Trendline>();
                        lc.ser[0].trendline.Add(new CT_Trendline { trendlineType = new CT_TrendlineType { val = trendType } });
                    }
                }
            }

            if (plot.pieChart != null && wantLabels)
            {
                foreach (var pc in plot.pieChart) pc.dLbls = BuildDataLabels(showVal, showPct);
            }

            if (plot.doughnutChart != null && wantLabels)
            {
                foreach (var dc in plot.doughnutChart) dc.dLbls = BuildDataLabels(showVal, showPct);
            }

            if (plot.areaChart != null && wantLabels)
            {
                foreach (var ac in plot.areaChart) ac.dLbls = BuildDataLabels(showVal, showPct);
            }

            if (plot.radarChart != null && wantLabels)
            {
                foreach (var rc in plot.radarChart) rc.dLbls = BuildDataLabels(showVal, showPct);
            }
        }

        private static CT_DLbls BuildDataLabels(bool showVal, bool showPct)
        {
            return new CT_DLbls
            {
                showVal = new CT_Boolean { val = showVal ? 1 : 0 },
                showPercent = new CT_Boolean { val = showPct ? 1 : 0 },
                showCatName = new CT_Boolean { val = 0 },
                showSerName = new CT_Boolean { val = 0 },
                showLegendKey = new CT_Boolean { val = 0 }
            };
        }

        private static bool IsRangeNumeric(XSSFSheet? sheet, CellRangeAddress? range)
        {
            if (sheet == null || range == null) return false;
            var cell = sheet.GetRow(range.FirstRow)?.GetCell(range.FirstColumn);
            if (cell == null) return false;
            return cell.CellType == CellType.Numeric ||
                   (cell.CellType == CellType.Formula && cell.CachedFormulaResultType == CellType.Numeric);
        }

        private static void ApplySeriesTitle<T, V>(
            XDDFChartData<T, V>.Series series,
            XSSFSheet serSheet,
            CellRangeAddress serRange,
            string? serTitle)
        {
            if (!string.IsNullOrWhiteSpace(serTitle))
            {
                series.SetTitle(serTitle, null);
            }
            else if (serRange.FirstRow > 0)
            {
                var headerCell = serSheet.GetRow(serRange.FirstRow - 1)?.GetCell(serRange.FirstColumn);
                string? headerText = headerCell?.ToString();
                if (!string.IsNullOrWhiteSpace(headerText))
                {
                    series.SetTitle(headerText, new CellReference(serSheet.SheetName, serRange.FirstRow - 1, serRange.FirstColumn, true, true));
                }
            }
        }

        private static (XSSFSheet? Sheet, CellRangeAddress? Range) ResolveExpandedRange(
            NpoiTransformer transformer,
            XSSFWorkbook workbook,
            string? rawRange,
            string sourceSheetName,
            string anchorSheetName)
        {
            if (string.IsNullOrWhiteSpace(rawRange))
            {
                return (null, null);
            }

            string trimmed = rawRange!.Trim();
            string sheetName = sourceSheetName;
            string addrPart = trimmed;

            int bangIdx = trimmed.LastIndexOf('!');
            if (bangIdx > 0)
            {
                sheetName = trimmed.Substring(0, bangIdx).Trim('\'').Replace("''", "'");
                addrPart = trimmed.Substring(bangIdx + 1).Trim();
            }

            CellRangeAddress parsed;
            try
            {
                parsed = CellRangeAddress.ValueOf(addrPart);
            }
            catch
            {
                return (null, null);
            }

            // Expand through transformer target cell mappings (e.g. A2:A2 inside jx:each -> A2:A10)
            var targetCells = new List<CellRef>();
            for (int r = parsed.FirstRow; r <= parsed.LastRow; r++)
            {
                for (int c = parsed.FirstColumn; c <= parsed.LastColumn; c++)
                {
                    var mapped = transformer.GetTargetCellRef(new CellRef(sheetName, r, c));
                    if (mapped != null && mapped.Count > 0)
                    {
                        targetCells.AddRange(mapped);
                    }
                }
            }

            if (targetCells.Count > 0)
            {
                string resolvedSheetName = targetCells[0].SheetName ?? anchorSheetName;
                var sameSheet = targetCells
                    .Where(t => string.Equals(t.SheetName ?? resolvedSheetName, resolvedSheetName, StringComparison.OrdinalIgnoreCase))
                    .ToList();

                int minR = sameSheet.Min(t => t.Row);
                int maxR = sameSheet.Max(t => t.Row);
                int minC = sameSheet.Min(t => t.Col);
                int maxC = sameSheet.Max(t => t.Col);

                var sheet = workbook.GetSheet(resolvedSheetName) as XSSFSheet;
                return (sheet, new CellRangeAddress(minR, maxR, minC, maxC));
            }

            var fallbackSheet = (workbook.GetSheet(sheetName) ?? workbook.GetSheet(anchorSheetName)) as XSSFSheet;
            return (fallbackSheet, parsed);
        }
    }
}
