using System;
using Jxls.Util;

namespace Jxls.Common
{
    public class AreaRef : IEquatable<AreaRef>
    {
        public CellRef FirstCellRef { get; }
        public CellRef LastCellRef { get; }

        private int _startRow;
        private int _startCol;
        private int _endRow;
        private int _endCol;

        public AreaRef(CellRef firstCellRef, CellRef lastCellRef)
        {
            if (CompareSheetName(firstCellRef.SheetName, lastCellRef.SheetName))
            {
                FirstCellRef = firstCellRef;
                LastCellRef = lastCellRef;
                UpdateStartEndRowCol();
            }
            else
            {
                throw new ArgumentException($"Cannot create area from specified cell references {firstCellRef}, {lastCellRef}");
            }
        }

        public AreaRef(CellRef cellRef, Size size)
        {
            FirstCellRef = cellRef;
            LastCellRef = new CellRef(cellRef.SheetName,
                cellRef.Row + size.Height - 1,
                cellRef.Col + size.Width - 1);
            UpdateStartEndRowCol();
        }

        public AreaRef(string areaRef)
        {
            string[] parts = CellRefUtil.SeparateAreaRefs(areaRef);
            string part0 = parts[0];
            if (parts.Length == 1)
            {
                FirstCellRef = new CellRef(part0);
                LastCellRef = FirstCellRef;
                UpdateStartEndRowCol();
                return;
            }
            if (parts.Length != 2)
            {
                throw new ArgumentException($"Bad area ref '{areaRef}'");
            }

            string part1 = parts[1];
            if (CellRefUtil.IsPlainColumn(part0) || CellRefUtil.IsPlainColumn(part1))
            {
                throw new ArgumentException("Plain column references are currently not supported");
            }
            FirstCellRef = new CellRef(part0);
            LastCellRef = new CellRef(part1);
            UpdateStartEndRowCol();
        }

        private void UpdateStartEndRowCol()
        {
            _startRow = FirstCellRef.Row;
            _startCol = FirstCellRef.Col;
            _endRow = LastCellRef.Row;
            _endCol = LastCellRef.Col;
        }

        public string? SheetName => FirstCellRef.SheetName;

        public Size Size => FirstCellRef == null || LastCellRef == null
            ? Size.ZeroSize
            : new Size(_endCol - _startCol + 1, _endRow - _startRow + 1);

        public bool Contains(CellRef cellRef)
        {
            int row = cellRef.Row;
            return row >= _startRow && row <= _endRow && cellRef.Col >= _startCol && cellRef.Col <= _endCol
                   && CompareSheetName(SheetName, cellRef.SheetName);
        }

        private static bool CompareSheetName(string? sheetName1, string? sheetName2)
            => (sheetName1 == null && sheetName2 == null) ||
               (sheetName1 != null && string.Equals(sheetName1, sheetName2, StringComparison.OrdinalIgnoreCase));

        public bool Contains(int row, int col)
            => row >= _startRow && row <= _endRow && col >= _startCol && col <= _endCol;

        public bool Contains(AreaRef? areaRef)
            => areaRef == null || (Contains(areaRef.FirstCellRef) && Contains(areaRef.LastCellRef));

        public override string ToString() => $"{FirstCellRef}:{LastCellRef.ToString(true)}";

        public bool Equals(AreaRef? other)
        {
            if (other is null) return false;
            if (ReferenceEquals(this, other)) return true;
            return Equals(FirstCellRef, other.FirstCellRef) && Equals(LastCellRef, other.LastCellRef);
        }

        public override bool Equals(object? obj) => obj is AreaRef other && Equals(other);

        public override int GetHashCode()
        {
            unchecked
            {
                int result = FirstCellRef != null ? FirstCellRef.GetHashCode() : 0;
                result = 31 * result + (LastCellRef != null ? LastCellRef.GetHashCode() : 0);
                return result;
            }
        }
    }
}
