using System;
using System.Collections.Generic;

namespace Jxls.Common
{
    public class CellRefRowPrecedenceComparator : IComparer<CellRef>
    {
        public int Compare(CellRef? cellRef1, CellRef? cellRef2)
        {
            if (ReferenceEquals(cellRef1, cellRef2)) return 0;
            if (cellRef1 == null) return 1;
            if (cellRef2 == null) return -1;

            if (cellRef1.SheetName != null && cellRef2.SheetName != null)
            {
                int sheetNameCompared = string.Compare(cellRef1.SheetName, cellRef2.SheetName, StringComparison.Ordinal);
                if (sheetNameCompared != 0) return sheetNameCompared;
            }
            else if (cellRef1.SheetName != null || cellRef2.SheetName != null)
            {
                return cellRef1.SheetName != null ? -1 : 1;
            }

            if (cellRef1.Row < cellRef2.Row) return -1;
            if (cellRef1.Row > cellRef2.Row) return 1;
            if (cellRef1.Col < cellRef2.Col) return -1;
            if (cellRef1.Col > cellRef2.Col) return 1;
            return 0;
        }
    }
}
