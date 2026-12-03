using Jxls.Common;
using NPOI.SS.UserModel;

namespace Jxls.Transform.Npoi
{
    /// <summary>
    /// Row data wrapper for NPOI row.
    /// </summary>
    public class NpoiRowData : RowData
    {
        public IRow? Row { get; private set; }
        public NpoiSheetData? NpoiSheetData { get; private set; }

        public static RowData? CreateRowData(NpoiSheetData sheetData, IRow? row, NpoiTransformer transformer)
        {
            if (row == null)
            {
                return null;
            }
            var rowData = new NpoiRowData
            {
                NpoiSheetData = sheetData,
                Transformer = transformer,
                Row = row,
                Height = row.Height
            };
            int numberOfCells = row.LastCellNum;
            for (int cellIndex = 0; cellIndex < numberOfCells; cellIndex++)
            {
                ICell? cell = row.GetCell(cellIndex);
                if (cell != null)
                {
                    var cellData = NpoiCellData.CreateCellData(rowData, new CellRef(row.Sheet.SheetName, row.RowNum, cellIndex), cell);
                    cellData.Transformer = transformer;
                    rowData.AddCellData(cellData);
                }
                else
                {
                    rowData.AddCellData(null);
                }
            }
            return rowData;
        }
    }
}
