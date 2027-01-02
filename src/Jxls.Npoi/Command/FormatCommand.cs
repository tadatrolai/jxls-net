using System;
using System.Collections.Generic;
using System.Runtime.CompilerServices;
using Jxls.Common;
using Jxls.Transform.Npoi;
using NPOI.SS.UserModel;
using NPOI.XSSF.Streaming;

namespace Jxls.Command.Npoi
{
    /// <summary>
    /// Built-in <c>jx:format</c> command for declarative rich conditional formatting rules:
    /// <c>dataBar</c>, <c>colorScale</c>, <c>iconSet</c>, <c>cellIs</c>, <c>expression</c>, <c>top10</c>, and <c>duplicate</c>.
    /// When placed inside a <c>jx:each</c> loop, all expanded target cells are automatically merged into a single
    /// contiguous conditional formatting rule so Excel evaluates relative scales (DataBars, ColorScales, IconSets, Top10)
    /// across the entire expanded column.
    /// <example>
    /// <c>jx:format(lastCell="C2" type="dataBar" color="#3B82F6")</c><br/>
    /// <c>jx:format(lastCell="D2" type="colorScale" minColor="#F8696B" midColor="#FFEB84" maxColor="#63BE7B")</c><br/>
    /// <c>jx:format(lastCell="E2" type="iconSet" iconSet="3TrafficLights1")</c>
    /// </example>
    /// </summary>
    public class FormatCommand : AbstractCommand
    {
        public const string CommandName = "format";

        internal static readonly ConditionalWeakTable<IWorkbook, List<FormatRuleEntry>> WorkbookFormatRules = new();

        public override string Name => CommandName;

        /// <summary>Rule type: <c>dataBar</c>, <c>colorScale</c>, <c>iconSet</c>, <c>cellIs</c>, <c>expression</c>, <c>top10</c>, or <c>duplicate</c>.</summary>
        public string Type { get; set; } = "dataBar";

        /// <summary>Primary fill/bar hex color (e.g. <c>"#3B82F6"</c>).</summary>
        public string? Color { get; set; }

        /// <summary>Optional font hex color for <c>cellIs</c>/<c>expression</c>/<c>top10</c>/<c>duplicate</c>.</summary>
        public string? FontColor { get; set; }

        /// <summary>ColorScale minimum color (default <c>"#F8696B"</c>).</summary>
        public string? MinColor { get; set; }

        /// <summary>ColorScale midpoint color (optional; if omitted with min/max set, creates a 2-color scale; default <c>"#FFEB84"</c> when all defaults used).</summary>
        public string? MidColor { get; set; }

        /// <summary>ColorScale maximum color (default <c>"#63BE7B"</c>).</summary>
        public string? MaxColor { get; set; }

        /// <summary>IconSet name (e.g. <c>"3TrafficLights1"</c>, <c>"3Arrows"</c>, <c>"3Symbols"</c>, <c>"4Arrows"</c>, <c>"5Ratings"</c>).</summary>
        public string? IconSet { get; set; }

        /// <summary>Comparison operator for <c>cellIs</c>: <c>gt</c>, <c>ge</c>, <c>lt</c>, <c>le</c>, <c>eq</c>, <c>ne</c>, <c>between</c>, <c>notBetween</c>.</summary>
        public string? Operator { get; set; }

        /// <summary>Primary threshold value or Excel formula for <c>cellIs</c> / <c>expression</c>.</summary>
        public string? Formula { get; set; }

        /// <summary>Secondary threshold value for <c>between</c> / <c>notBetween</c>.</summary>
        public string? Formula2 { get; set; }

        /// <summary>Rank N for <c>top10</c> rule (default <c>10</c>).</summary>
        public string? Rank { get; set; }

        /// <summary>When <c>"true"</c>, <c>top10</c> highlights the bottom N values instead of top N.</summary>
        public string? Bottom { get; set; }

        /// <summary>When <c>"true"</c>, <c>top10</c> treats <see cref="Rank"/> as a percentage.</summary>
        public string? Percent { get; set; }

        public override Size ApplyAt(CellRef cellRef, IContext context)
        {
            if (AreaList.Count == 0)
            {
                return Size.ZeroSize;
            }

            var area = AreaList[0];
            var origin = area.StartCellRef;
            var size = area.ApplyAt(cellRef, context);

            if (size.Width <= 0 || size.Height <= 0 || area.Transformer is not NpoiTransformer npoiTransformer)
            {
                return size;
            }

            var workbook = npoiTransformer.Workbook;
            var targetWb = workbook is SXSSFWorkbook sxssf ? (IWorkbook)sxssf.XssfWorkbook : workbook;

            var entry = new FormatRuleEntry
            {
                SheetName = cellRef.SheetName ?? string.Empty,
                OriginKey = $"{origin.SheetName}!{origin.Row}:{origin.Col}|{Type}|{Color}|{FontColor}|{MinColor}|{MidColor}|{MaxColor}|{IconSet}|{Operator}|{Formula}|{Formula2}|{Rank}|{Bottom}|{Percent}",
                FirstRow = cellRef.Row,
                LastRow = cellRef.Row + size.Height - 1,
                FirstCol = cellRef.Col,
                LastCol = cellRef.Col + size.Width - 1,
                RuleType = EvaluateIfExpression(Type, context).ToLowerInvariant(),
                Color = EvaluateIfExpression(Color, context),
                FontColor = EvaluateIfExpression(FontColor, context),
                MinColor = EvaluateIfExpression(MinColor, context),
                MidColor = EvaluateIfExpression(MidColor, context),
                MaxColor = EvaluateIfExpression(MaxColor, context),
                IconSet = EvaluateIfExpression(IconSet, context),
                Operator = EvaluateIfExpression(Operator, context),
                Formula = EvaluateIfExpression(Formula, context),
                Formula2 = EvaluateIfExpression(Formula2, context),
                Rank = EvaluateIfExpression(Rank, context),
                Bottom = EvaluateIfExpression(Bottom, context),
                Percent = EvaluateIfExpression(Percent, context)
            };

            var list = WorkbookFormatRules.GetOrCreateValue(targetWb);
            lock (list)
            {
                list.Add(entry);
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
    }

    internal sealed class FormatRuleEntry
    {
        public string SheetName { get; set; } = string.Empty;
        public string OriginKey { get; set; } = string.Empty;
        public int FirstRow { get; set; }
        public int LastRow { get; set; }
        public int FirstCol { get; set; }
        public int LastCol { get; set; }
        public string RuleType { get; set; } = "databar";
        public string Color { get; set; } = string.Empty;
        public string FontColor { get; set; } = string.Empty;
        public string MinColor { get; set; } = string.Empty;
        public string MidColor { get; set; } = string.Empty;
        public string MaxColor { get; set; } = string.Empty;
        public string IconSet { get; set; } = string.Empty;
        public string Operator { get; set; } = string.Empty;
        public string Formula { get; set; } = string.Empty;
        public string Formula2 { get; set; } = string.Empty;
        public string Rank { get; set; } = string.Empty;
        public string Bottom { get; set; } = string.Empty;
        public string Percent { get; set; } = string.Empty;
    }
}
