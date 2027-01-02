using System;
using System.Collections.Generic;
using System.Runtime.CompilerServices;
using Jxls.Area;
using Jxls.Command;
using Jxls.Common;
using Jxls.Transform.Npoi;
using NPOI.SS.UserModel;
using NPOI.XSSF.Streaming;

namespace Jxls.Command.Npoi
{
    /// <summary>
    /// Internal definition captured by <see cref="PivotCommand"/> during template filling
    /// and materialized into a native OOXML <c>XSSFPivotTable</c> by <see cref="PivotPreWriteAction"/>.
    /// </summary>
    internal sealed class PivotDefinition
    {
        public string SheetName { get; set; } = string.Empty;
        public int AnchorRow { get; set; }
        public int AnchorCol { get; set; }
        public string SourceRange { get; set; } = string.Empty;
        public string? Rows { get; set; }
        public string? Columns { get; set; }
        public string? Values { get; set; }
        public string? Filters { get; set; }
        public string DefaultAggregation { get; set; } = "sum";
        public string StyleName { get; set; } = "PivotStyleMedium9";
    }

    /// <summary>
    /// Implements the <c>jx:pivot</c> command to create native Excel PivotTables (<c>XSSFPivotTable</c>)
    /// dynamically bound to expanded <c>jx:each</c> data ranges.
    /// <para>
    /// Usage in Excel cell comment:<br/>
    /// <c>jx:pivot(sourceRange="Data!A1:D2" rows="Region" columns="Quarter" values="Amount:sum,Qty:count" filters="Category" lastCell="A1")</c>
    /// </para>
    /// </summary>
    public class PivotCommand : AbstractCommand
    {
        public const string CommandName = "pivot";

        internal static readonly ConditionalWeakTable<IWorkbook, List<PivotDefinition>> WorkbookPivots = new();

        private IArea? _area;

        /// <summary>
        /// Source data range including header row (e.g. <c>"Data!A1:D2"</c> or <c>"A1:D2"</c>).
        /// Automatically expands to cover all rows/columns produced by <c>jx:each</c>.
        /// </summary>
        public string? SourceRange { get; set; }

        /// <summary>Comma-separated row label column names or 0-based indices (e.g. <c>"Region,Product"</c>).</summary>
        public string? Rows { get; set; }

        /// <summary>Comma-separated column label names or 0-based indices (e.g. <c>"Quarter"</c>).</summary>
        public string? Columns { get; set; }

        /// <summary>
        /// Comma-separated value fields with optional aggregation suffix
        /// (e.g. <c>"Amount:sum,Qty:count"</c> or <c>"Sales:avg"</c>).
        /// Supported aggregations: <c>sum</c>, <c>count</c>, <c>avg</c>, <c>min</c>, <c>max</c>.
        /// </summary>
        public string? Values { get; set; }

        /// <summary>Comma-separated report filter column names or 0-based indices.</summary>
        public string? Filters { get; set; }

        /// <summary>Default aggregation function when omitted in <see cref="Values"/>. Defaults to <c>"sum"</c>.</summary>
        public string Agg { get; set; } = "sum";

        /// <summary>Excel PivotTable built-in style name. Defaults to <c>"PivotStyleMedium9"</c>.</summary>
        public string StyleName { get; set; } = "PivotStyleMedium9";

        public override string Name => CommandName;

        public override ICommand AddArea(IArea area)
        {
            if (AreaList.Count >= 1)
            {
                throw new ArgumentException("You can only add 1 area to 'pivot' command!");
            }
            _area = area;
            return base.AddArea(area);
        }

        public override Size ApplyAt(CellRef cellRef, IContext context)
        {
            if (_area == null)
            {
                throw new ArgumentException("No area is defined for pivot command");
            }

            Size resultSize = _area.ApplyAt(cellRef, context);

            if (_area.Transformer is not NpoiTransformer npoiTransformer || string.IsNullOrWhiteSpace(SourceRange))
            {
                return resultSize;
            }

            var workbook = npoiTransformer.Workbook;
            var keyWb = workbook is SXSSFWorkbook sxssf ? (IWorkbook)sxssf.XssfWorkbook : workbook;

            var def = new PivotDefinition
            {
                SheetName = cellRef.SheetName ?? string.Empty,
                AnchorRow = cellRef.Row,
                AnchorCol = cellRef.Col,
                SourceRange = ResolveExpression(SourceRange!, context),
                Rows = string.IsNullOrWhiteSpace(Rows) ? null : ResolveExpression(Rows!, context),
                Columns = string.IsNullOrWhiteSpace(Columns) ? null : ResolveExpression(Columns!, context),
                Values = string.IsNullOrWhiteSpace(Values) ? null : ResolveExpression(Values!, context),
                Filters = string.IsNullOrWhiteSpace(Filters) ? null : ResolveExpression(Filters!, context),
                DefaultAggregation = string.IsNullOrWhiteSpace(Agg) ? "sum" : Agg.Trim().ToLowerInvariant(),
                StyleName = string.IsNullOrWhiteSpace(StyleName) ? "PivotStyleMedium9" : StyleName.Trim()
            };

            var list = WorkbookPivots.GetOrCreateValue(keyWb);
            lock (list)
            {
                list.Add(def);
            }

            return resultSize;
        }

        private static string ResolveExpression(string raw, IContext context)
        {
            if (string.IsNullOrWhiteSpace(raw)) return string.Empty;
            string trimmed = raw.Trim();
            if (trimmed.Contains("${"))
            {
                int start = trimmed.IndexOf("${", StringComparison.Ordinal);
                int end = trimmed.IndexOf('}', start + 2);
                if (end > start + 2)
                {
                    string expr = trimmed.Substring(start + 2, end - start - 2).Trim();
                    object? val = context.Evaluate(expr);
                    if (val != null)
                    {
                        return trimmed.Substring(0, start) + val + trimmed.Substring(end + 1);
                    }
                }
            }
            return trimmed;
        }
    }
}
