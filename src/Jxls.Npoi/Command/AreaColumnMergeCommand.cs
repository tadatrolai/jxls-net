using System;
using Jxls.Area;
using Jxls.Common;

namespace Jxls.Command.Npoi
{
    public class AreaColumnMergeCommand : AbstractMergeCellsCommand
    {
        public const string CommandName = "areaColumnMerge";

        public override string Name => CommandName;

        public override ICommand AddArea(IArea area)
        {
            if (area == null)
            {
                return this;
            }
            if (area.StartCellRef.Row != area.AreaRef.LastCellRef.Row)
            {
                throw new ArgumentException($"You can add only a single row to '{CommandName}' command");
            }
            return base.AddArea(area);
        }

        public override Size ApplyAt(CellRef cellRef, IContext context)
        {
            IArea area = Area ?? throw new InvalidOperationException("No area is defined for areaColumnMerge command");
            area.ApplyAt(cellRef, context);
            int rowsToMerge = Evaluate(Rows, cellRef, context);
            if (rowsToMerge > 1)
            {
                int startRow = cellRef.Row;
                int startCol = cellRef.Col;
                int width = area.AreaRef.Size.Width;
                for (int i = 0; i < width; i++)
                {
                    var refCell = new CellRef(cellRef.SheetName, startRow, startCol + i);
                    MergeCells(refCell, rowsToMerge, 1);
                }
            }
            return new Size(area.Size.Width, area.Size.Height + rowsToMerge - 1);
        }
    }
}
