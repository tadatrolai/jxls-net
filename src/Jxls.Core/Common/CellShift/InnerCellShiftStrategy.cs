namespace Jxls.Common.CellShift
{
    public class InnerCellShiftStrategy : ICellShiftStrategy
    {
        public bool RequiresColShifting(CellRef? cell, int startRow, int endRow, int startColShift)
            => cell != null && cell.Col > startColShift && cell.Row >= startRow && cell.Row <= endRow;

        public bool RequiresRowShifting(CellRef? cell, int startCol, int endCol, int startRowShift)
            => cell != null && cell.Row > startRowShift && cell.Col >= startCol && cell.Col <= endCol;
    }
}
