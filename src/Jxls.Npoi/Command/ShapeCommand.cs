using System;
using System.Collections.Generic;
using System.Globalization;
using System.Runtime.CompilerServices;
using System.Text.RegularExpressions;
using Jxls.Common;
using Jxls.Transform.Npoi;
using NPOI.SS.UserModel;
using NPOI.XSSF.Streaming;

namespace Jxls.Command.Npoi
{
    /// <summary>
    /// Built-in <c>jx:shape</c> command that creates native OOXML DrawingML shapes, KPI cards,
    /// callouts, arrows, and text boxes (<c>XSSFSimpleShape</c>) anchored over the command area.
    /// <example>
    /// <c>jx:shape(lastCell="D4" type="roundRect" text="Revenue: ${rev}" fill="#1E3A8A" textColor="#FFFFFF" borderColor="#0F172A" fontSize="14" bold="true")</c>
    /// </example>
    /// </summary>
    public class ShapeCommand : AbstractCommand
    {
        public const string CommandName = "shape";

        internal static readonly ConditionalWeakTable<IWorkbook, List<ShapeDefinition>> WorkbookShapes = new();

        private static readonly Regex ExpressionTokenRegex = new(@"\$\{([^}]+)\}", RegexOptions.Compiled);

        public override string Name => CommandName;

        /// <summary>
        /// Shape preset geometry: <c>roundRect</c> (default), <c>rect</c>, <c>callout</c>,
        /// <c>arrowRight</c>, <c>arrowLeft</c>, <c>ellipse</c>, <c>banner</c>, <c>diamond</c>, <c>star5</c>.
        /// </summary>
        public string Type { get; set; } = "roundRect";

        /// <summary>Shape text content. Supports inline <c>${expr}</c> interpolation.</summary>
        public string? Text { get; set; }

        /// <summary>Background fill hex color (e.g. <c>"#1E3A8A"</c>).</summary>
        public string? Fill { get; set; }

        /// <summary>Text foreground hex color (e.g. <c>"#FFFFFF"</c>).</summary>
        public string? TextColor { get; set; }

        /// <summary>Border/outline hex color (e.g. <c>"#0F172A"</c>).</summary>
        public string? BorderColor { get; set; }

        /// <summary>Font size in points (default <c>11</c>).</summary>
        public string FontSize { get; set; } = "11";

        /// <summary>Whether the shape text is bold (<c>"true"</c> or <c>"false"</c>).</summary>
        public string Bold { get; set; } = "false";

        /// <summary>Optional explicit width in columns (defaults to the command area's column span).</summary>
        public string? Width { get; set; }

        /// <summary>Optional explicit height in rows (defaults to the command area's row span).</summary>
        public string? Height { get; set; }

        public override Size ApplyAt(CellRef cellRef, IContext context)
        {
            if (AreaList.Count == 0)
            {
                return Size.ZeroSize;
            }

            var area = AreaList[0];
            var size = area.ApplyAt(cellRef, context);

            if (area.Transformer is not NpoiTransformer npoiTransformer)
            {
                return size;
            }

            var workbook = npoiTransformer.Workbook;
            var targetWb = workbook is SXSSFWorkbook sxssf ? (IWorkbook)sxssf.XssfWorkbook : workbook;

            string sheetName = cellRef.SheetName ?? string.Empty;
            string resolvedType = Interpolate(Type, context);
            if (string.IsNullOrWhiteSpace(resolvedType)) resolvedType = "roundRect";

            string resolvedText = Interpolate(Text, context);
            string resolvedFill = Interpolate(Fill, context);
            string resolvedTextColor = Interpolate(TextColor, context);
            string resolvedBorderColor = Interpolate(BorderColor, context);

            double fontSize = ParsePositiveDouble(Interpolate(FontSize, context), 11.0);
            bool isBold = string.Equals(Interpolate(Bold, context), "true", StringComparison.OrdinalIgnoreCase);

            int widthCols = ParsePositiveInt(Interpolate(Width, context), Math.Max(1, size.Width));
            int heightRows = ParsePositiveInt(Interpolate(Height, context), Math.Max(1, size.Height));

            var def = new ShapeDefinition
            {
                SheetName = sheetName,
                AnchorRow = cellRef.Row,
                AnchorCol = cellRef.Col,
                WidthCols = widthCols,
                HeightRows = heightRows,
                ShapeType = resolvedType,
                Text = resolvedText,
                FillHex = resolvedFill,
                TextColorHex = resolvedTextColor,
                BorderColorHex = resolvedBorderColor,
                FontSize = fontSize,
                Bold = isBold
            };

            var list = WorkbookShapes.GetOrCreateValue(targetWb);
            lock (list)
            {
                list.Add(def);
            }

            return size;
        }

        internal static string Interpolate(string? input, IContext context)
        {
            if (string.IsNullOrEmpty(input)) return string.Empty;
            return ExpressionTokenRegex.Replace(input!, match =>
            {
                string expr = match.Groups[1].Value.Trim();
                var val = context.Evaluate(expr);
                return val?.ToString() ?? string.Empty;
            }).Trim();
        }

        private static int ParsePositiveInt(string? raw, int fallback)
            => int.TryParse(raw, NumberStyles.Integer, CultureInfo.InvariantCulture, out int v) && v > 0 ? v : fallback;

        private static double ParsePositiveDouble(string? raw, double fallback)
            => double.TryParse(raw, NumberStyles.Any, CultureInfo.InvariantCulture, out double v) && v > 0 ? v : fallback;
    }

    internal sealed class ShapeDefinition
    {
        public string SheetName { get; set; } = string.Empty;
        public int AnchorRow { get; set; }
        public int AnchorCol { get; set; }
        public int WidthCols { get; set; } = 3;
        public int HeightRows { get; set; } = 3;
        public string ShapeType { get; set; } = "roundRect";
        public string Text { get; set; } = string.Empty;
        public string FillHex { get; set; } = string.Empty;
        public string TextColorHex { get; set; } = string.Empty;
        public string BorderColorHex { get; set; } = string.Empty;
        public double FontSize { get; set; } = 11.0;
        public bool Bold { get; set; }
    }
}
