using System;
using Jxls.Common.CellShift;

namespace Jxls.Common
{
    public class CellRange
    {
        private enum CellStatus { Default, Changed, Transformed }

        public ICellShiftStrategy CellShiftStrategy { get; set; } = new InnerCellShiftStrategy();
        private readonly int _width;
        private readonly int _height;
        private readonly CellRef?[][] _cells;
        private readonly CellStatus[][] _statusMatrix;
        private readonly int[] _rowWidths;
        private readonly int[] _colHeights;
        private readonly CellRef _startCellRef;

        public CellRange(CellRef startCell, int width, int height)
        {
            _startCellRef = startCell;
            string? sheetName = startCell.SheetName;
            _width = width;
            _height = height;
            _cells = new CellRef?[height][];
            _statusMatrix = new CellStatus[height][];
            _colHeights = new int[width];
            _rowWidths = new int[height];

            for (int row = 0; row < height; row++)
            {
                _rowWidths[row] = width;
                _cells[row] = new CellRef?[width];
                _statusMatrix[row] = new CellStatus[width];
                for (int col = 0; col < width; col++)
                {
                    _cells[row][col] = new CellRef(sheetName, row, col);
                }
            }
            for (int col = 0; col < width; col++)
            {
                _colHeights[col] = height;
            }
        }

        public CellRef? GetCell(int row, int col) => _cells[row][col];

        internal void SetCell(int row, int col, CellRef? cellRef) => _cells[row][col] = cellRef;

        public void ShiftCellsWithRowBlock(int startRow, int endRow, int col, int colShift, bool updateRowWidths)
        {
            for (int i = 0; i < _height; i++)
            {
                for (int j = 0; j < _width; j++)
                {
                    var cell = _cells[i][j];
                    bool requiresShifting = CellShiftStrategy.RequiresColShifting(cell, startRow, endRow, col);
                    if (requiresShifting && cell != null && IsHorizontalShiftAllowed(col, colShift, i, j))
                    {
                        cell.Col += colShift;
                        _statusMatrix[i][j] = CellStatus.Changed;
                    }
                }
            }
            if (updateRowWidths)
            {
                int maxRow = Math.Min(endRow, _rowWidths.Length - 1);
                for (int row = startRow; row <= maxRow; row++)
                {
                    _rowWidths[row] += colShift;
                }
            }
        }

        private bool IsHorizontalShiftAllowed(int col, int widthChange, int cellRow, int cellCol)
        {
            if (_statusMatrix[cellRow][cellCol] == CellStatus.Changed)
            {
                return false;
            }
            if (widthChange >= 0)
            {
                return true;
            }
            for (int i = cellCol - 1; i > col; i--)
            {
                if (IsEmpty(cellRow, i))
                {
                    return false;
                }
            }
            return true;
        }

        public bool RequiresColShifting(CellRef? cell, int startRow, int endRow, int startColShift)
            => CellShiftStrategy.RequiresColShifting(cell, startRow, endRow, startColShift);

        public void ShiftCellsWithColBlock(int startCol, int endCol, int row, int rowShift, bool updateColHeights)
        {
            for (int i = 0; i < _height; i++)
            {
                for (int j = 0; j < _width; j++)
                {
                    var cell = _cells[i][j];
                    bool requiresShifting = CellShiftStrategy.RequiresRowShifting(cell, startCol, endCol, row);
                    if (requiresShifting && cell != null && IsVerticalShiftAllowed(row, rowShift, i, j))
                    {
                        cell.Row += rowShift;
                        _statusMatrix[i][j] = CellStatus.Changed;
                    }
                }
            }
            if (updateColHeights)
            {
                int maxCol = Math.Min(endCol, _colHeights.Length - 1);
                for (int col = startCol; col <= maxCol; col++)
                {
                    _colHeights[col] += rowShift;
                }
            }
        }

        private bool IsVerticalShiftAllowed(int row, int heightChange, int cellRow, int cellCol)
        {
            if (_statusMatrix[cellRow][cellCol] == CellStatus.Changed)
            {
                return false;
            }
            if (heightChange >= 0)
            {
                return true;
            }
            for (int i = cellRow - 1; i > row; i--)
            {
                if (IsEmpty(i, cellCol))
                {
                    return false;
                }
            }
            return true;
        }

        public void ExcludeCells(int startCol, int endCol, int startRow, int endRow)
        {
            for (int row = startRow; row <= endRow; row++)
            {
                for (int col = startCol; col <= endCol; col++)
                {
                    _cells[row][col] = null;
                }
            }
        }

        public void ClearCells(int startCol, int endCol, int startRow, int endRow)
        {
            for (int row = startRow; row <= endRow; row++)
            {
                for (int col = startCol; col <= endCol; col++)
                {
                    _cells[row][col] = CellRef.None;
                }
            }
        }

        public int CalculateHeight()
        {
            int maxHeight = 0;
            for (int col = 0; col < _width; col++)
            {
                maxHeight = Math.Max(maxHeight, _colHeights[col]);
            }
            return maxHeight;
        }

        public int CalculateWidth()
        {
            int maxWidth = 0;
            for (int row = 0; row < _height; row++)
            {
                maxWidth = Math.Max(maxWidth, _rowWidths[row]);
            }
            return maxWidth;
        }

        public bool IsExcluded(int row, int col)
            => !Contains(row, col) || _cells[row][col] == null || CellRef.None.Equals(_cells[row][col]);

        public void MarkAsTransformed(int row, int col)
            => _statusMatrix[row][col] = CellStatus.Transformed;

        public bool IsTransformed(int row, int col)
            => _statusMatrix[row][col] == CellStatus.Transformed;

        public bool Contains(int row, int col)
            => row >= 0 && row < _cells.Length && _cells.Length > 0 && col >= 0 && col < _cells[0].Length;

        public bool ContainsCommandsInRow(int row)
        {
            for (int col = 0; col < _width; col++)
            {
                if (IsExcluded(row, col))
                {
                    return true;
                }
            }
            return false;
        }

        public bool IsEmpty(int row, int col) => _cells[row][col] == null;

        public bool HasChanged(int row, int col) => _statusMatrix[row][col] == CellStatus.Changed;

        public void ResetChangeMatrix()
        {
            for (int i = 0; i < _height; i++)
            {
                for (int j = 0; j < _width; j++)
                {
                    if (_statusMatrix[i][j] != CellStatus.Transformed)
                    {
                        _statusMatrix[i][j] = CellStatus.Default;
                    }
                }
            }
        }

        public int FindTargetRow(int srcRow)
        {
            int maxRow = -1;
            for (int col = 0; col < _width; col++)
            {
                var cellRef = _cells[srcRow][col];
                if (cellRef != null)
                {
                    maxRow = Math.Max(maxRow, cellRef.Row);
                }
            }
            if (maxRow < 0)
            {
                maxRow = srcRow;
            }
            return maxRow;
        }
    }
}
