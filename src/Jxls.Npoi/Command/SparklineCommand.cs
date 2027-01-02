using System;
using System.Collections.Generic;
using System.Runtime.CompilerServices;
using System.Text.RegularExpressions;
using Jxls.Common;
using Jxls.Transform.Npoi;
using NPOI.SS.UserModel;
using NPOI.SS.Util;
using NPOI.XSSF.Streaming;

namespace Jxls.Command.Npoi
{
    /// <summary>
    /// Built-in <c>jx:sparkline</c> command that injects native Microsoft Excel 2010+ OOXML Sparklines
    /// (<c>line</c>, <c>column</c>, or <c>stacked</c>) into a cell and automatically shifts <c>dataRange</c>
    /// as enclosing <c>jx:each</c> loops expand.
    /// <example>
    /// <c>jx:sparkline(lastCell="H2" dataRange="B2:G2" type="column" color="#1565C0" negativeColor="#C62828" markers="true" highPoint="true" lowPoint="true")</c>
    /// </example>
    /// </summary>
    public class SparklineCommand : AbstractCommand
    {
        public const string CommandName = "sparkline";

        private static readonly Regex CellRefRegex = new(
            @"^(\$?)([A-Za-z]{1,3})(\$?)([0-9]{1,7})$",
            RegexOptions.Compiled);

        internal static readonly ConditionalWeakTable<IWorkbook, List<SparklineDefinition>> WorkbookSparklines = new();

        public override string Name => CommandName;

        /// <summary>Source data range in A1 notation (e.g. <c>"B2:G2"</c> or <c>"Sheet1!B2:G2"</c>).</summary>
        public string? DataRange { get; set; }

        /// <summary>Sparkline type: <c>line</c> (default), <c>column</c>, or <c>stacked</c>.</summary>
        public string Type { get; set; } = "line";

        /// <summary>Series RGB hex color (e.g. <c>"#1565C0"</c>).</summary>
        public string? Color { get; set; }

        /// <summary>Negative bar/point RGB hex color (e.g. <c>"#C62828"</c>).</summary>
        public string? NegativeColor { get; set; }

        /// <summary>High point RGB hex color.</summary>
        public string? HighColor { get; set; }

        /// <summary>Low point RGB hex color.</summary>
        public string? LowColor { get; set; }

        /// <summary>Markers RGB hex color.</summary>
        public string? MarkersColor { get; set; }

        /// <summary>Show markers on line sparklines (<c>"true"</c>/<c>"false"</c>).</summary>
        public string? Markers { get; set; }

        /// <summary>Highlight highest value point (<c>"true"</c>/<c>"false"</c>).</summary>
        public string? HighPoint { get; set; }

        /// <summary>Highlight lowest value point (<c>"true"</c>/<c>"false"</c>).</summary>
        public string? LowPoint { get; set; }

        /// <summary>Highlight first value point (<c>"true"</c>/<c>"false"</c>).</summary>
        public string? FirstPoint { get; set; }

        /// <summary>Highlight last value point (<c>"true"</c>/<c>"false"</c>).</summary>
        public string? LastPoint { get; set; }

        /// <summary>Highlight negative points (<c>"true"</c>/<c>"false"</c>).</summary>
        public string? NegativePoints { get; set; }

        /// <summary>How empty cells are displayed: <c>gap</c> (default), <c>zero</c>, or <c>span</c>.</summary>
        public string DisplayEmptyCellsAs { get; set; } = "gap";

        public override Size ApplyAt(CellRef cellRef, IContext context)
        {
            if (AreaList.Count == 0)
            {
                return Size.ZeroSize;
            }

            var area = AreaList[0];
            var origin = area.StartCellRef;
            var size = area.ApplyAt(cellRef, context);

            if (string.IsNullOrWhiteSpace(DataRange))
            {
                return size;
            }

            if (area.Transformer is not NpoiTransformer npoiTransformer)
            {
                return size;
            }

            var workbook = npoiTransformer.Workbook;
            var targetWb = workbook is SXSSFWorkbook sxssf ? (IWorkbook)sxssf.XssfWorkbook : workbook;

            int rowDelta = cellRef.Row - origin.Row;
            int colDelta = cellRef.Col - origin.Col;

            string rawRange = EvaluateIfExpression(DataRange!, context);
            string sheetName = cellRef.SheetName ?? string.Empty;
            string shiftedRange = ShiftRange(rawRange, sheetName, rowDelta, colDelta);
            string targetCellA1 = $"{CellReference.ConvertNumToColString(cellRef.Col)}{cellRef.Row + 1}";

            var def = new SparklineDefinition
            {
                SheetName = sheetName,
                LocationCellRef = targetCellA1,
                FormulaRange = shiftedRange,
                Type = NormalizeType(EvaluateIfExpression(Type, context)),
                SeriesColor = NormalizeHexColor(EvaluateIfExpression(Color, context), "FF1565C0"),
                NegativeColor = NormalizeHexColor(EvaluateIfExpression(NegativeColor, context), "FFC62828"),
                HighColor = NormalizeHexColor(EvaluateIfExpression(HighColor, context), "FF2E7D32"),
                LowColor = NormalizeHexColor(EvaluateIfExpression(LowColor, context), "FFC62828"),
                MarkersColor = NormalizeHexColor(EvaluateIfExpression(MarkersColor, context), "FF1565C0"),
                Markers = ParseBool(EvaluateIfExpression(Markers, context)),
                HighPoint = ParseBool(EvaluateIfExpression(HighPoint, context)),
                LowPoint = ParseBool(EvaluateIfExpression(LowPoint, context)),
                FirstPoint = ParseBool(EvaluateIfExpression(FirstPoint, context)),
                LastPoint = ParseBool(EvaluateIfExpression(LastPoint, context)),
                NegativePoints = ParseBool(EvaluateIfExpression(NegativePoints, context)) || !string.IsNullOrWhiteSpace(NegativeColor),
                DisplayEmptyCellsAs = NormalizeEmptyMode(DisplayEmptyCellsAs)
            };

            var list = WorkbookSparklines.GetOrCreateValue(targetWb);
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

        internal static string ShiftRange(string range, string defaultSheetName, int rowDelta, int colDelta)
        {
            string sheetPrefix;
            string rangePart;

            int bangIdx = range.IndexOf('!');
            if (bangIdx >= 0)
            {
                sheetPrefix = range.Substring(0, bangIdx + 1);
                rangePart = range.Substring(bangIdx + 1);
            }
            else
            {
                sheetPrefix = FormatSheetPrefix(defaultSheetName);
                rangePart = range;
            }

            var parts = rangePart.Split(':');
            for (int i = 0; i < parts.Length; i++)
            {
                parts[i] = ShiftSingleRef(parts[i].Trim(), rowDelta, colDelta);
            }

            return sheetPrefix + string.Join(":", parts);
        }

        private static string ShiftSingleRef(string cellRef, int rowDelta, int colDelta)
        {
            var m = CellRefRegex.Match(cellRef);
            if (!m.Success) return cellRef;

            string colDollar = m.Groups[1].Value;
            string colLetters = m.Groups[2].Value;
            string rowDollar = m.Groups[3].Value;
            int rowNum = int.Parse(m.Groups[4].Value);

            int colIdx = CellReference.ConvertColStringToIndex(colLetters);
            if (string.IsNullOrEmpty(colDollar))
            {
                colIdx = Math.Max(0, colIdx + colDelta);
            }
            if (string.IsNullOrEmpty(rowDollar))
            {
                rowNum = Math.Max(1, rowNum + rowDelta);
            }

            return $"{colDollar}{CellReference.ConvertNumToColString(colIdx)}{rowDollar}{rowNum}";
        }

        private static string FormatSheetPrefix(string sheetName)
        {
            if (string.IsNullOrEmpty(sheetName)) return string.Empty;
            bool needsQuotes = sheetName.IndexOfAny(new[] { ' ', '-', '+', '!', '\'' }) >= 0;
            return needsQuotes
                ? $"'{sheetName.Replace("'", "''")}'!"
                : $"{sheetName}!";
        }

        private static string NormalizeType(string type)
        {
            return (type ?? "line").Trim().ToLowerInvariant() switch
            {
                "column" => "column",
                "stacked" or "winloss" => "stacked",
                _ => "line"
            };
        }

        private static string NormalizeEmptyMode(string mode)
        {
            return (mode ?? "gap").Trim().ToLowerInvariant() switch
            {
                "zero" => "zero",
                "span" => "span",
                _ => "gap"
            };
        }

        private static bool ParseBool(string? value)
        {
            if (string.IsNullOrWhiteSpace(value)) return false;
            var s = value!.Trim().ToLowerInvariant();
            return s is "true" or "1" or "yes";
        }

        private static string NormalizeHexColor(string? color, string defaultArgb)
        {
            if (string.IsNullOrWhiteSpace(color)) return defaultArgb;
            string hex = color!.Trim().TrimStart('#');
            if (hex.Length == 6) return "FF" + hex.ToUpperInvariant();
            if (hex.Length == 8) return hex.ToUpperInvariant();
            return defaultArgb;
        }
    }

    internal sealed class SparklineDefinition
    {
        public string SheetName { get; set; } = string.Empty;
        public string LocationCellRef { get; set; } = string.Empty;
        public string FormulaRange { get; set; } = string.Empty;
        public string Type { get; set; } = "line";
        public string SeriesColor { get; set; } = "FF1565C0";
        public string NegativeColor { get; set; } = "FFC62828";
        public string HighColor { get; set; } = "FF2E7D32";
        public string LowColor { get; set; } = "FFC62828";
        public string MarkersColor { get; set; } = "FF1565C0";
        public bool Markers { get; set; }
        public bool HighPoint { get; set; }
        public bool LowPoint { get; set; }
        public bool FirstPoint { get; set; }
        public bool LastPoint { get; set; }
        public bool NegativePoints { get; set; }
        public string DisplayEmptyCellsAs { get; set; } = "gap";

        public string GroupKey
            => $"{Type}|{SeriesColor}|{NegativeColor}|{HighColor}|{LowColor}|{MarkersColor}|{Markers}|{HighPoint}|{LowPoint}|{FirstPoint}|{LastPoint}|{NegativePoints}|{DisplayEmptyCellsAs}";
    }
}
