using System;
using System.Collections.Generic;
using System.Globalization;
using System.Runtime.CompilerServices;
using Jxls.Common;
using Jxls.Transform.Npoi;
using NPOI.SS.UserModel;
using NPOI.XSSF.Streaming;

namespace Jxls.Command.Npoi
{
    /// <summary>
    /// Built-in <c>jx:chart</c> command that creates native OOXML Excel charts
    /// (<c>column</c>, <c>bar</c>, <c>line</c>, <c>pie</c>, <c>doughnut</c>, <c>area</c>, <c>scatter</c>)
    /// anchored at the command cell and automatically bound to expanded <c>jx:each</c> data ranges.
    /// <example>
    /// <c>jx:chart(lastCell="E2" type="column" categories="A2:A2" series="B2:B2,C2:C2" seriesTitles="Revenue,Cost" title="Monthly Sales" width="8" height="14" legend="bottom")</c>
    /// </example>
    /// </summary>
    public class ChartCommand : AbstractCommand
    {
        public const string CommandName = "chart";

        internal static readonly ConditionalWeakTable<IWorkbook, List<ChartDefinition>> WorkbookCharts = new();

        public override string Name => CommandName;

        /// <summary>Chart type: <c>column</c> (default), <c>bar</c>, <c>line</c>, <c>pie</c>, <c>doughnut</c>, <c>area</c>, <c>scatter</c>, <c>radar</c>, or <c>combo</c>.</summary>
        public string Type { get; set; } = "column";

        /// <summary>Category (X-axis) range in A1 notation (e.g. <c>"A2:A2"</c> or <c>"Data!A2:A2"</c>).</summary>
        public string? Categories { get; set; }

        /// <summary>Comma-separated value (Y-axis) series ranges in A1 notation (e.g. <c>"B2:B2,C2:C2"</c>).</summary>
        public string? Series { get; set; }

        /// <summary>Optional comma-separated series titles (e.g. <c>"Revenue,Profit"</c>).</summary>
        public string? SeriesTitles { get; set; }

        /// <summary>Optional comma-separated secondary Y-axis series ranges for <c>type="combo"</c> charts.</summary>
        public string? SecondarySeries { get; set; }

        /// <summary>Optional comma-separated secondary series titles for <c>type="combo"</c> charts.</summary>
        public string? SecondarySeriesTitles { get; set; }

        /// <summary>Secondary plot type for <c>type="combo"</c>: <c>line</c> (default) or <c>area</c>.</summary>
        public string SecondaryType { get; set; } = "line";

        /// <summary>Stacking mode for bar/column/area/line charts: <c>clustered</c> (default), <c>stacked</c>, or <c>percentStacked</c>.</summary>
        public string Stacking { get; set; } = "clustered";

        /// <summary>Data labels mode: <c>none</c> (default), <c>value</c>, or <c>percent</c>.</summary>
        public string ShowDataLabels { get; set; } = "none";

        /// <summary>Optional trendline on primary series: <c>none</c> (default), <c>linear</c>, or <c>movingAvg</c>.</summary>
        public string Trendline { get; set; } = "none";

        /// <summary>Optional comma-separated hex series colors (e.g. <c>"#2563EB,#10B981"</c>).</summary>
        public string? SeriesColors { get; set; }

        /// <summary>Optional chart title (supports <c>${expr}</c>).</summary>
        public string? Title { get; set; }

        /// <summary>Legend position: <c>bottom</c> (default), <c>top</c>, <c>left</c>, <c>right</c>, or <c>none</c>.</summary>
        public string Legend { get; set; } = "bottom";

        /// <summary>Chart width in columns (default <c>8</c>).</summary>
        public string Width { get; set; } = "8";

        /// <summary>Chart height in rows (default <c>14</c>).</summary>
        public string Height { get; set; } = "14";

        public override Size ApplyAt(CellRef cellRef, IContext context)
        {
            if (AreaList.Count == 0)
            {
                return Size.ZeroSize;
            }

            var area = AreaList[0];
            var size = area.ApplyAt(cellRef, context);

            if (string.IsNullOrWhiteSpace(Series) || area.Transformer is not NpoiTransformer npoiTransformer)
            {
                return size;
            }

            var workbook = npoiTransformer.Workbook;
            var targetWb = workbook is SXSSFWorkbook sxssf ? (IWorkbook)sxssf.XssfWorkbook : workbook;

            string sheetName = cellRef.SheetName ?? string.Empty;
            string resolvedType = EvaluateIfExpression(Type, context).ToLowerInvariant();
            if (string.IsNullOrWhiteSpace(resolvedType)) resolvedType = "column";

            string resolvedCategories = EvaluateIfExpression(Categories, context);
            string resolvedSeries = EvaluateIfExpression(Series, context);
            string resolvedSeriesTitles = EvaluateIfExpression(SeriesTitles, context);
            string resolvedSecondarySeries = EvaluateIfExpression(SecondarySeries, context);
            string resolvedSecondaryTitles = EvaluateIfExpression(SecondarySeriesTitles, context);
            string resolvedSecondaryType = EvaluateIfExpression(SecondaryType, context).ToLowerInvariant();
            string resolvedStacking = EvaluateIfExpression(Stacking, context).ToLowerInvariant();
            string resolvedDataLabels = EvaluateIfExpression(ShowDataLabels, context).ToLowerInvariant();
            string resolvedTrendline = EvaluateIfExpression(Trendline, context).ToLowerInvariant();
            string resolvedSeriesColors = EvaluateIfExpression(SeriesColors, context);
            string resolvedTitle = EvaluateIfExpression(Title, context);
            string resolvedLegend = EvaluateIfExpression(Legend, context).ToLowerInvariant();

            int widthCols = ParsePositiveInt(EvaluateIfExpression(Width, context), 8);
            int heightRows = ParsePositiveInt(EvaluateIfExpression(Height, context), 14);

            var seriesRanges = SplitComma(resolvedSeries);
            if (seriesRanges.Count == 0)
            {
                return size;
            }

            var def = new ChartDefinition
            {
                AnchorSheetName = sheetName,
                AnchorRow = cellRef.Row,
                AnchorCol = cellRef.Col,
                WidthCols = widthCols,
                HeightRows = heightRows,
                ChartType = resolvedType,
                CategoriesRange = resolvedCategories,
                SeriesRanges = seriesRanges,
                SeriesTitles = SplitComma(resolvedSeriesTitles),
                SecondarySeriesRanges = SplitComma(resolvedSecondarySeries),
                SecondarySeriesTitles = SplitComma(resolvedSecondaryTitles),
                SecondaryChartType = string.IsNullOrWhiteSpace(resolvedSecondaryType) ? "line" : resolvedSecondaryType,
                Stacking = string.IsNullOrWhiteSpace(resolvedStacking) ? "clustered" : resolvedStacking,
                ShowDataLabels = string.IsNullOrWhiteSpace(resolvedDataLabels) ? "none" : resolvedDataLabels,
                Trendline = string.IsNullOrWhiteSpace(resolvedTrendline) ? "none" : resolvedTrendline,
                SeriesColors = SplitComma(resolvedSeriesColors),
                Title = resolvedTitle,
                LegendPosition = string.IsNullOrWhiteSpace(resolvedLegend) ? "bottom" : resolvedLegend,
                SourceSheetName = area.StartCellRef.SheetName ?? sheetName
            };

            var list = WorkbookCharts.GetOrCreateValue(targetWb);
            lock (list)
            {
                list.Add(def);
            }

            return size;
        }

        private static string EvaluateIfExpression(string? input, IContext context)
        {
            if (string.IsNullOrWhiteSpace(input)) return string.Empty;
            string trimmed = input!.Trim();
            if (trimmed.StartsWith("${", StringComparison.Ordinal) && trimmed.EndsWith("}", StringComparison.Ordinal))
            {
                var expr = trimmed.Substring(2, trimmed.Length - 3).Trim();
                var val = context.Evaluate(expr);
                return val?.ToString() ?? string.Empty;
            }
            return trimmed;
        }

        private static int ParsePositiveInt(string? raw, int fallback)
        {
            if (int.TryParse(raw, NumberStyles.Integer, CultureInfo.InvariantCulture, out int v) && v > 0)
            {
                return v;
            }
            return fallback;
        }

        private static List<string> SplitComma(string? raw)
        {
            var result = new List<string>();
            if (string.IsNullOrWhiteSpace(raw)) return result;
            foreach (var part in raw!.Split(','))
            {
                var p = part.Trim();
                if (p.Length > 0) result.Add(p);
            }
            return result;
        }
    }

    internal sealed class ChartDefinition
    {
        public string AnchorSheetName { get; set; } = string.Empty;
        public string SourceSheetName { get; set; } = string.Empty;
        public int AnchorRow { get; set; }
        public int AnchorCol { get; set; }
        public int WidthCols { get; set; } = 8;
        public int HeightRows { get; set; } = 14;
        public string ChartType { get; set; } = "column";
        public string CategoriesRange { get; set; } = string.Empty;
        public List<string> SeriesRanges { get; set; } = new();
        public List<string> SeriesTitles { get; set; } = new();
        public List<string> SecondarySeriesRanges { get; set; } = new();
        public List<string> SecondarySeriesTitles { get; set; } = new();
        public string SecondaryChartType { get; set; } = "line";
        public string Stacking { get; set; } = "clustered";
        public string ShowDataLabels { get; set; } = "none";
        public string Trendline { get; set; } = "none";
        public List<string> SeriesColors { get; set; } = new();
        public string Title { get; set; } = string.Empty;
        public string LegendPosition { get; set; } = "bottom";
    }
}
