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
    /// Built-in <c>jx:slicer</c> command that attaches a native OOXML Excel Table Slicer
    /// (<c>xl/slicers/slicerN.xml</c> + <c>xl/slicerCaches/slicerCacheN.xml</c>) linked to a
    /// table column for interactive filtering in Microsoft Excel.
    /// <example>
    /// <c>jx:slicer(lastCell="F2" table="SalesTable" column="Region" caption="Filter by Region" columns="2" style="SlicerStyleLight1")</c>
    /// </example>
    /// </summary>
    public class SlicerCommand : AbstractCommand
    {
        public const string CommandName = "slicer";

        internal static readonly ConditionalWeakTable<IWorkbook, List<SlicerDefinition>> WorkbookSlicers = new();

        public override string Name => CommandName;

        /// <summary>Target Excel Table name (must match a <c>jx:table</c> or existing <c>XSSFTable</c>).</summary>
        public string? Table { get; set; }

        /// <summary>Column header name inside the target Excel Table to slice on.</summary>
        public string? Column { get; set; }

        /// <summary>Optional display caption shown at the top of the Slicer card (defaults to column name).</summary>
        public string? Caption { get; set; }

        /// <summary>Number of button columns inside the Slicer (default <c>1</c>).</summary>
        public string Columns { get; set; } = "1";

        /// <summary>Built-in Excel Slicer style name (default <c>SlicerStyleLight1</c>).</summary>
        public string Style { get; set; } = "SlicerStyleLight1";

        public override Size ApplyAt(CellRef cellRef, IContext context)
        {
            if (AreaList.Count == 0)
            {
                return Size.ZeroSize;
            }

            var area = AreaList[0];
            var size = area.ApplyAt(cellRef, context);

            if (string.IsNullOrWhiteSpace(Table) || string.IsNullOrWhiteSpace(Column) ||
                area.Transformer is not NpoiTransformer npoiTransformer)
            {
                return size;
            }

            var workbook = npoiTransformer.Workbook;
            var targetWb = workbook is SXSSFWorkbook sxssf ? (IWorkbook)sxssf.XssfWorkbook : workbook;

            string sheetName = cellRef.SheetName ?? area.StartCellRef.SheetName ?? string.Empty;
            string resolvedTable = EvaluateIfExpression(Table, context);
            string resolvedColumn = EvaluateIfExpression(Column, context);
            string resolvedCaption = EvaluateIfExpression(Caption, context);
            if (string.IsNullOrWhiteSpace(resolvedCaption)) resolvedCaption = resolvedColumn;

            string resolvedStyle = EvaluateIfExpression(Style, context);
            if (string.IsNullOrWhiteSpace(resolvedStyle)) resolvedStyle = "SlicerStyleLight1";

            int colCount = 1;
            if (int.TryParse(EvaluateIfExpression(Columns, context), NumberStyles.Integer, CultureInfo.InvariantCulture, out int parsedCols) && parsedCols > 0)
            {
                colCount = parsedCols;
            }

            var def = new SlicerDefinition
            {
                AnchorSheetName = sheetName,
                AnchorRow = cellRef.Row,
                AnchorCol = cellRef.Col,
                TableName = resolvedTable,
                ColumnName = resolvedColumn,
                Caption = resolvedCaption,
                ColumnCount = colCount,
                StyleName = resolvedStyle
            };

            var list = WorkbookSlicers.GetOrCreateValue(targetWb);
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
    }

    internal sealed class SlicerDefinition
    {
        public string AnchorSheetName { get; set; } = string.Empty;
        public int AnchorRow { get; set; }
        public int AnchorCol { get; set; }
        public string TableName { get; set; } = string.Empty;
        public string ColumnName { get; set; } = string.Empty;
        public string Caption { get; set; } = string.Empty;
        public int ColumnCount { get; set; } = 1;
        public string StyleName { get; set; } = "SlicerStyleLight1";
    }
}
