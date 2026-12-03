using System.Collections;
using System.Collections.Generic;
using Jxls.Transform;

namespace Jxls.Common
{
    public class RowData : IEnumerable<CellData?>
    {
        public int Height { get; protected set; }
        private readonly List<CellData?> _cellDataList = new();
        public ITransformer? Transformer { get; set; }

        public int NumberOfCells => _cellDataList.Count;

        public CellData? GetCellData(int col)
            => col >= 0 && col < _cellDataList.Count ? _cellDataList[col] : null;

        public void AddCellData(CellData? cellData)
            => _cellDataList.Add(cellData);

        public IEnumerator<CellData?> GetEnumerator() => _cellDataList.GetEnumerator();
        IEnumerator IEnumerable.GetEnumerator() => GetEnumerator();
    }
}
