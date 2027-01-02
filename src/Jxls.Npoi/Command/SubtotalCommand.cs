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
    /// Built-in <c>jx:subtotal</c> command that automatically generates Excel native
    /// <c>SUBTOTAL(funcNum, range)</c> formulas for dynamically expanded <c>jx:each</c> blocks
    /// (preventing double-counting across nested groups) and optionally applies collapsible Excel row outlines.
    /// <example>
    /// <c>jx:subtotal(lastCell="E3" function="SUM" range="C2:C2,D2:D2" label="Subtotal" groupOutline="true" collapse="false")</c>
    /// </example>
    /// </summary>
    public class SubtotalCommand : AbstractCommand
    {
        public const string CommandName = "subtotal";

        internal static readonly ConditionalWeakTable<IWorkbook, List<SubtotalDefinition>> WorkbookSubtotals = new();

        public override string Name => CommandName;

        /// <summary>
        /// Aggregation function: <c>SUM</c> (default, 9), <c>AVERAGE</c> (1), <c>COUNT</c> (2),
        /// <c>COUNTA</c> (3), <c>MAX</c> (4), or <c>MIN</c> (5).
        /// </summary>
        public string Function { get; set; } = "SUM";

        /// <summary>
        /// Comma-separated template cell/range reference(s) to subtotal (e.g. <c>"C2:C2"</c> or <c>"C2:C2,D2:D2"</c>).
        /// </summary>
        public string? Range { get; set; }

        /// <summary>Optional label written to the first cell of the subtotal row (supports <c>${expr}</c>).</summary>
        public string? Label { get; set; }

        /// <summary>When <c>"true"</c>, uses Excel 101–111 function codes (e.g. <c>109</c> for SUM) to ignore manually hidden rows.</summary>
        public string IgnoreHidden { get; set; } = "false";

        /// <summary>When <c>"true"</c> (default), groups the detail rows into a collapsible Excel row outline.</summary>
        public string GroupOutline { get; set; } = "true";

        /// <summary>When <c>"true"</c>, collapses the created row outline group by default.</summary>
        public string Collapse { get; set; } = "false";

        public override Size ApplyAt(CellRef cellRef, IContext context)
        {
            if (AreaList.Count == 0)
            {
                return Size.ZeroSize;
            }

            var area = AreaList[0];
            var size = area.ApplyAt(cellRef, context);

            if (string.IsNullOrWhiteSpace(Range) || area.Transformer is not NpoiTransformer npoiTransformer)
            {
                return size;
            }

            var workbook = npoiTransformer.Workbook;
            var targetWb = workbook is SXSSFWorkbook sxssf ? (IWorkbook)sxssf.XssfWorkbook : workbook;

            string sheetName = cellRef.SheetName ?? string.Empty;
            string sourceSheetName = area.StartCellRef.SheetName ?? sheetName;

            string resolvedFunc = ShapeCommand.Interpolate(Function, context).ToUpperInvariant();
            if (string.IsNullOrWhiteSpace(resolvedFunc)) resolvedFunc = "SUM";

            string resolvedRange = ShapeCommand.Interpolate(Range, context);
            string resolvedLabel = ShapeCommand.Interpolate(Label, context);
            bool ignoreHidden = string.Equals(ShapeCommand.Interpolate(IgnoreHidden, context), "true", StringComparison.OrdinalIgnoreCase);
            bool groupOutline = !string.Equals(ShapeCommand.Interpolate(GroupOutline, context), "false", StringComparison.OrdinalIgnoreCase);
            bool collapse = string.Equals(ShapeCommand.Interpolate(Collapse, context), "true", StringComparison.OrdinalIgnoreCase);

            var ranges = new List<string>();
            foreach (var part in resolvedRange.Split(','))
            {
                var p = part.Trim();
                if (p.Length > 0) ranges.Add(p);
            }

            if (ranges.Count == 0)
            {
                return size;
            }

            var def = new SubtotalDefinition
            {
                SheetName = sheetName,
                SourceSheetName = sourceSheetName,
                TargetRow = cellRef.Row,
                TargetCol = cellRef.Col,
                AreaWidth = Math.Max(1, size.Width),
                FunctionName = resolvedFunc,
                Ranges = ranges,
                Label = resolvedLabel,
                IgnoreHidden = ignoreHidden,
                GroupOutline = groupOutline,
                Collapse = collapse
            };

            var list = WorkbookSubtotals.GetOrCreateValue(targetWb);
            lock (list)
            {
                list.Add(def);
            }

            return size;
        }
    }

    internal sealed class SubtotalDefinition
    {
        public string SheetName { get; set; } = string.Empty;
        public string SourceSheetName { get; set; } = string.Empty;
        public int TargetRow { get; set; }
        public int TargetCol { get; set; }
        public int AreaWidth { get; set; } = 1;
        public string FunctionName { get; set; } = "SUM";
        public List<string> Ranges { get; set; } = new();
        public string Label { get; set; } = string.Empty;
        public bool IgnoreHidden { get; set; }
        public bool GroupOutline { get; set; } = true;
        public bool Collapse { get; set; }
    }
}
