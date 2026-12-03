using System.Collections;
using System.Collections.Generic;
using Jxls.Transform;

namespace Jxls.Common
{
    public class SheetData : IEnumerable<RowData?>
    {
        public string? SheetName { get; protected set; }
        protected int[]? ColumnWidth { get; set; }
        protected readonly List<RowData?> RowDataList = new();
        public ITransformer? Transformer { get; set; }

        public int NumberOfRows => RowDataList.Count;

        public int GetColumnWidth(int col)
            => ColumnWidth != null && col >= 0 && col < ColumnWidth.Length ? ColumnWidth[col] : 0;

        public RowData? GetRowData(int row)
            => row >= 0 && row < RowDataList.Count ? RowDataList[row] : null;

        public void AddRowData(RowData? rowData)
            => RowDataList.Add(rowData);

        public IEnumerator<RowData?> GetEnumerator() => RowDataList.GetEnumerator();
        IEnumerator IEnumerable.GetEnumerator() => GetEnumerator();
    }
}
