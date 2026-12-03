namespace Jxls.Common.CellShift
{
    public interface ICellShiftStrategy
    {
        bool RequiresColShifting(CellRef? cell, int startRow, int endRow, int startColShift);
        bool RequiresRowShifting(CellRef? cell, int startCol, int endCol, int startRowShift);
    }
}
