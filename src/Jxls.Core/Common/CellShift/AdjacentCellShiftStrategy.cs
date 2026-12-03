namespace Jxls.Common.CellShift
{
    public class AdjacentCellShiftStrategy : ICellShiftStrategy
    {
        public bool RequiresColShifting(CellRef? cell, int startRow, int endRow, int startColShift)
            => cell != null && cell.Col > startColShift;

        public bool RequiresRowShifting(CellRef? cell, int startCol, int endCol, int startRowShift)
            => cell != null && cell.Row > startRowShift;
    }
}
