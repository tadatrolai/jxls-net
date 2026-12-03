using System.Collections.Generic;
using Jxls.Common;
using NPOI.SS.UserModel;
using NPOI.SS.Util;

namespace Jxls.Transform.Npoi
{
    /// <summary>
    /// Sheet data wrapper for NPOI sheet.
    /// </summary>
    public class NpoiSheetData : SheetData
    {
        public List<CellRangeAddress> MergedRegions { get; } = new();
        public ISheet? Sheet { get; private set; }
        private readonly List<NpoiConditionalFormatting> _conditionalFormattings = new();

        public static NpoiSheetData CreateSheetData(ISheet sheet, NpoiTransformer transformer)
        {
            var sheetData = new NpoiSheetData
            {
                Transformer = transformer,
                Sheet = sheet,
                SheetName = sheet.SheetName
            };
            int numberOfRows = sheet.LastRowNum + 1;
            int numberOfColumns = -1;
            for (int i = 0; i < numberOfRows; i++)
            {
                RowData? rowData = NpoiRowData.CreateRowData(sheetData, sheet.GetRow(i), transformer);
                sheetData.RowDataList.Add(rowData);
                if (rowData != null && rowData.NumberOfCells > numberOfColumns)
                {
                    numberOfColumns = rowData.NumberOfCells;
                }
            }
            for (int i = 0; i < sheet.NumMergedRegions; i++)
            {
                CellRangeAddress region = sheet.GetMergedRegion(i);
                sheetData.MergedRegions.Add(region);
            }
            if (numberOfColumns > 0)
            {
                sheetData.ColumnWidth = new int[numberOfColumns];
                for (int i = 0; i < numberOfColumns; i++)
                {
                    sheetData.ColumnWidth[i] = (int)sheet.GetColumnWidth(i);
                }
            }
            ISheetConditionalFormatting sheetConditionalFormatting = sheet.SheetConditionalFormatting;
            for (int i = 0; i < sheetConditionalFormatting.NumConditionalFormattings; i++)
            {
                IConditionalFormatting conditionalFormatting = sheetConditionalFormatting.GetConditionalFormattingAt(i);
                sheetData._conditionalFormattings.Add(new NpoiConditionalFormatting(conditionalFormatting));
            }
            return sheetData;
        }

        public void UpdateConditionalFormatting(NpoiCellData srcCellData, ICell targetCell)
        {
            foreach (var conditionalFormatting in _conditionalFormattings)
            {
                foreach (var range in conditionalFormatting.Ranges)
                {
                    if (range.IsInRange(srcCellData.Row, srcCellData.Col))
                    {
                        var newRange = new CellRangeAddress(
                            targetCell.RowIndex, targetCell.RowIndex,
                            targetCell.ColumnIndex, targetCell.ColumnIndex);
                        ISheet targetSheet = targetCell.Sheet;
                        ISheetConditionalFormatting targetSheetCf = targetSheet.SheetConditionalFormatting;
                        conditionalFormatting.Rules.Sort((o1, o2) => o1.Priority.CompareTo(o2.Priority));
                        foreach (var rule in conditionalFormatting.Rules)
                        {
                            targetSheetCf.AddConditionalFormatting(new[] { newRange }, rule);
                        }
                    }
                }
            }
        }
    }
}
