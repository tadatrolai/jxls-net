using System.Collections.Generic;
using Jxls.Common;
using NPOI.SS.UserModel;
using NPOI.XSSF.Streaming;
using NPOI.XSSF.UserModel;

namespace Jxls.Transform.Npoi
{
    /// <summary>
    /// NpoiTransformer implementation that allows deciding which worksheets use streaming.
    /// </summary>
    public class SelectSheetsForStreamingNpoiTransformer : NpoiTransformer
    {
        protected ISet<string>? DataSheetsToUseStreaming { get; set; }
        protected bool AllSheets { get; set; }

        public SelectSheetsForStreamingNpoiTransformer(IWorkbook workbook)
            : base(workbook, true)
        {
        }

        public SelectSheetsForStreamingNpoiTransformer(
            IWorkbook workbook,
            bool allSheets,
            int rowAccessWindowSize,
            bool compressTmpFiles,
            bool useSharedStringsTable)
            : base(workbook, true, rowAccessWindowSize, compressTmpFiles, useSharedStringsTable)
        {
            AllSheets = allSheets;
        }

        public SelectSheetsForStreamingNpoiTransformer(
            IWorkbook workbook,
            ISet<string>? sheetNames,
            int rowAccessWindowSize,
            bool compressTmpFiles,
            bool useSharedStringsTable)
            : base(workbook, true, rowAccessWindowSize, compressTmpFiles, useSharedStringsTable)
        {
            DataSheetsToUseStreaming = sheetNames;
        }

        public void SetDataSheetsToUseStreaming(ISet<string>? sheetNames)
        {
            DataSheetsToUseStreaming = sheetNames;
        }

        protected override IRow GetRow(CellRef srcCellRef, CellRef targetCellRef, ISheet sheet)
        {
            string? targetSheetName = targetCellRef.SheetName;
            bool useStreamingForThisSheet = targetSheetName != null && UseStreaming(targetSheetName);
            if (!useStreamingForThisSheet && IsStreaming && targetSheetName != null)
            {
                sheet = ((SXSSFWorkbook)Workbook).XssfWorkbook.GetSheet(targetSheetName);
            }
            IRow? row = sheet.GetRow(targetCellRef.Row);
            if (row == null)
            {
                if (useStreamingForThisSheet && IsStreaming && targetSheetName != null)
                {
                    ISheet? innerSheet = ((SXSSFWorkbook)Workbook).XssfWorkbook.GetSheet(targetSheetName);
                    if (innerSheet != null && innerSheet.PhysicalNumberOfRows > 0 && targetCellRef.Row <= innerSheet.LastRowNum)
                    {
                        row = innerSheet.GetRow(targetCellRef.Row);
                    }
                }
                row ??= sheet.CreateRow(targetCellRef.Row);
            }
            return row;
        }

        protected virtual bool UseStreaming(string sheetName)
            => AllSheets || (DataSheetsToUseStreaming != null && DataSheetsToUseStreaming.Contains(sheetName));

        protected override IRow? GetRowForClearCell(ISheet sheet, CellRef cellRef)
        {
            IRow? row = base.GetRowForClearCell(sheet, cellRef);
            if (row == null && IsStreaming && cellRef.SheetName != null)
            {
                ISheet? innerSheet = GetXSSFWorkbook()?.GetSheet(cellRef.SheetName);
                if (innerSheet != null && innerSheet.PhysicalNumberOfRows > 0 && cellRef.Row <= innerSheet.LastRowNum)
                {
                    row = innerSheet.GetRow(cellRef.Row);
                }
            }
            return row;
        }
    }
}
