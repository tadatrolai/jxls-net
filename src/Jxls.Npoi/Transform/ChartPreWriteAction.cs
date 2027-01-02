using System;
using System.Collections.Generic;
using System.Linq;
using Jxls.Command.Npoi;
using Jxls.Common;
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

                PlotChart(chart, def.ChartType, catSheet, catRange, resolvedSeries);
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
            string chartType,
            XSSFSheet? catSheet,
            CellRangeAddress? catRange,
            List<(XSSFSheet Sheet, CellRangeAddress Range, string? Title)> seriesList)
        {
            bool isScatter = string.Equals(chartType, "scatter", StringComparison.OrdinalIgnoreCase);
            bool isNumericCategory = isScatter || IsRangeNumeric(catSheet, catRange);

            if (isNumericCategory)
            {
                PlotTypedChart<double>(
                    chart,
                    chartType,
                    seriesList,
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
                    chartType,
                    seriesList,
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
            string chartType,
            List<(XSSFSheet Sheet, CellRangeAddress Range, string? Title)> seriesList,
            Func<IXDDFDataSource<TCat>> createCategories)
        {
            bool isPie = string.Equals(chartType, "pie", StringComparison.OrdinalIgnoreCase) ||
                         string.Equals(chartType, "pie3d", StringComparison.OrdinalIgnoreCase);
            bool isScatter = string.Equals(chartType, "scatter", StringComparison.OrdinalIgnoreCase);

            XDDFChartData<TCat, double> data;
            if (isPie)
            {
                var pieType = string.Equals(chartType, "pie3d", StringComparison.OrdinalIgnoreCase)
                    ? ChartTypes.PIE3D
                    : ChartTypes.PIE;
                data = chart.CreateData<TCat, double>(pieType, null, null);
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
                }
            }

            var categories = createCategories();
            foreach (var (serSheet, serRange, serTitle) in seriesList)
            {
                var values = XDDFDataSourcesFactory.FromNumericCellRange(serSheet, serRange);
                var series = data.AddSeries(categories, values);
                ApplySeriesTitle(series, serSheet, serRange, serTitle);
            }

            chart.Plot(data);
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
