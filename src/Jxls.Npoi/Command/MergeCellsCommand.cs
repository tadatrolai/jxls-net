using System;
using Jxls.Area;
using Jxls.Common;

namespace Jxls.Command.Npoi
{
    /// <summary>
    /// Merge cells command (jx:mergeCells).
    /// </summary>
    public class MergeCellsCommand : AbstractMergeCellsCommand
    {
        public const string CommandName = "mergeCells";

        public string? Cols { get; set; }
        public string? MinCols { get; set; }
        public string? MinRows { get; set; }
        public string? Condition { get; set; }

        public override string Name => CommandName;

        public override Size ApplyAt(CellRef cellRef, IContext context)
        {
            IArea area = Area ?? throw new InvalidOperationException("No area is defined for mergeCells command");
            if (!string.IsNullOrWhiteSpace(Condition) && !context.IsConditionTrue(Condition!))
            {
                return area.ApplyAt(cellRef, context);
            }
            int rows = Evaluate(Rows, cellRef, context);
            int cols = Evaluate(Cols, cellRef, context);
            rows = Math.Max(Evaluate(MinRows, cellRef, context), rows);
            cols = Math.Max(Evaluate(MinCols, cellRef, context), cols);
            rows = rows > 0 ? rows : area.Size.Height;
            cols = cols > 0 ? cols : area.Size.Width;
            if (rows > 1 || cols > 1)
            {
                MergeCells(cellRef, rows, cols);
            }
            area.ApplyAt(cellRef, context);
            return new Size(cols, rows);
        }
    }
}
