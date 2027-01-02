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
    /// Built-in <c>jx:table</c> command that materializes an expanded template region as a native
    /// OOXML Excel Table (<c>ListObject</c> / <c>XSSFTable</c>) with table styles, banded rows/columns,
    /// AutoFilter, and optional Total Row (<c>SUBTOTAL</c>).
    /// <example>
    /// <c>jx:table(lastCell="D2" name="SalesTable" style="TableStyleMedium9" showTotalRow="true" totals="Amount:SUM,Qty:AVERAGE")</c>
    /// </example>
    /// </summary>
    public class TableCommand : AbstractCommand
    {
        public const string CommandName = "table";

        internal static readonly ConditionalWeakTable<IWorkbook, List<TableDefinition>> WorkbookTables = new();

        public override string Name => CommandName;

        /// <summary>Excel Table name (sanitized to valid OOXML identifier; defaults to <c>TableN</c>).</summary>
        public string? TableName { get; set; }

        /// <summary>Alias for <see cref="TableName"/> (<c>name="SalesTable"</c>).</summary>
        public string? NameAttr
        {
            get => TableName;
            set => TableName = value;
        }

        /// <summary>Built-in Excel Table style name (default <c>TableStyleMedium9</c>).</summary>
        public string Style { get; set; } = "TableStyleMedium9";

        /// <summary>Whether to enable AutoFilter on the table header row (default <c>true</c>).</summary>
        public string ShowAutoFilter { get; set; } = "true";

        /// <summary>Whether to show banded rows (default <c>true</c>).</summary>
        public string ShowRowStripes { get; set; } = "true";

        /// <summary>Whether to show banded columns (default <c>false</c>).</summary>
        public string ShowColumnStripes { get; set; } = "false";

        /// <summary>Whether to append a native Total Row with <c>SUBTOTAL</c> formulas (default <c>false</c>).</summary>
        public string ShowTotalRow { get; set; } = "false";

        /// <summary>
        /// Comma-separated column total definitions: <c>"Amount:SUM,Qty:AVERAGE,Name:COUNT"</c>.
        /// Supported functions: <c>SUM</c>, <c>AVERAGE</c>, <c>COUNT</c>, <c>COUNTA</c>, <c>MAX</c>, <c>MIN</c>, <c>STDDEV</c>, <c>VAR</c>.
        /// </summary>
        public string? Totals { get; set; }

        /// <summary>Optional label in the first column of the Total Row (default <c>"Total"</c>).</summary>
        public string TotalLabel { get; set; } = "Total";

        public override Size ApplyAt(CellRef cellRef, IContext context)
        {
            if (AreaList.Count == 0)
            {
                return Size.ZeroSize;
            }

            var area = AreaList[0];
            var size = area.ApplyAt(cellRef, context);

            if (area.Transformer is not NpoiTransformer npoiTransformer || size.Width <= 0 || size.Height <= 0)
            {
                return size;
            }

            var workbook = npoiTransformer.Workbook;
            var targetWb = workbook is SXSSFWorkbook sxssf ? (IWorkbook)sxssf.XssfWorkbook : workbook;

            string sheetName = cellRef.SheetName ?? area.StartCellRef.SheetName ?? string.Empty;
            string resolvedName = EvaluateIfExpression(TableName, context);
            string resolvedStyle = EvaluateIfExpression(Style, context);
            if (string.IsNullOrWhiteSpace(resolvedStyle)) resolvedStyle = "TableStyleMedium9";

            bool autoFilter = ParseBool(EvaluateIfExpression(ShowAutoFilter, context), defaultValue: true);
            bool rowStripes = ParseBool(EvaluateIfExpression(ShowRowStripes, context), defaultValue: true);
            bool colStripes = ParseBool(EvaluateIfExpression(ShowColumnStripes, context), defaultValue: false);
            bool totalRow = ParseBool(EvaluateIfExpression(ShowTotalRow, context), defaultValue: false);
            string resolvedTotals = EvaluateIfExpression(Totals, context);
            string resolvedTotalLabel = EvaluateIfExpression(TotalLabel, context);
            if (string.IsNullOrWhiteSpace(resolvedTotalLabel)) resolvedTotalLabel = "Total";

            var def = new TableDefinition
            {
                SheetName = sheetName,
                FirstRow = cellRef.Row,
                FirstCol = cellRef.Col,
                LastRow = cellRef.Row + size.Height - 1,
                LastCol = cellRef.Col + size.Width - 1,
                TableName = resolvedName,
                StyleName = resolvedStyle,
                ShowAutoFilter = autoFilter,
                ShowRowStripes = rowStripes,
                ShowColumnStripes = colStripes,
                ShowTotalRow = totalRow,
                TotalsSpec = resolvedTotals,
                TotalLabel = resolvedTotalLabel
            };

            var list = WorkbookTables.GetOrCreateValue(targetWb);
            lock (list)
            {
                list.Add(def);
            }

            return totalRow ? new Size(size.Width, size.Height + 1) : size;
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

        private static bool ParseBool(string? raw, bool defaultValue)
        {
            if (string.IsNullOrWhiteSpace(raw)) return defaultValue;
            if (bool.TryParse(raw!.Trim(), out bool b)) return b;
            return raw.Trim() == "1" ? true : raw.Trim() == "0" ? false : defaultValue;
        }
    }

    internal sealed class TableDefinition
    {
        public string SheetName { get; set; } = string.Empty;
        public int FirstRow { get; set; }
        public int FirstCol { get; set; }
        public int LastRow { get; set; }
        public int LastCol { get; set; }
        public string TableName { get; set; } = string.Empty;
        public string StyleName { get; set; } = "TableStyleMedium9";
        public bool ShowAutoFilter { get; set; } = true;
        public bool ShowRowStripes { get; set; } = true;
        public bool ShowColumnStripes { get; set; }
        public bool ShowTotalRow { get; set; }
        public string TotalsSpec { get; set; } = string.Empty;
        public string TotalLabel { get; set; } = "Total";
    }
}
