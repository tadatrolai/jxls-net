using Jxls.Common;
using NPOI.SS.UserModel;
using NPOI.SS.Util;

namespace Jxls.Transform.Npoi
{
    /// <summary>
    /// Pre-write action that automatically sets each sheet's print area to cover all populated rows/columns
    /// and/or configures repeating header rows for multi-page printing.
    /// </summary>
    public class PrintSetupPreWriteAction : IPreWriteAction
    {
        private readonly bool _autoPrintArea;
        private readonly int? _repeatingFirstRow;
        private readonly int? _repeatingLastRow;
        private readonly bool _fitToOnePageWide;

        public PrintSetupPreWriteAction(
            bool autoPrintArea = true,
            int? repeatingFirstRow = null,
            int? repeatingLastRow = null,
            bool fitToOnePageWide = false)
        {
            _autoPrintArea = autoPrintArea;
            _repeatingFirstRow = repeatingFirstRow;
            _repeatingLastRow = repeatingLastRow;
            _fitToOnePageWide = fitToOnePageWide;
        }

        public void PreWrite(ITransformer transformer, IPublicContext context)
        {
            if (transformer is not NpoiTransformer npoiTransformer || npoiTransformer.Workbook == null)
            {
                return;
            }

            IWorkbook workbook = npoiTransformer.Workbook;
            for (int i = 0; i < workbook.NumberOfSheets; i++)
            {
                ISheet sheet = workbook.GetSheetAt(i);
                if (sheet == null)
                {
                    continue;
                }

                if (_repeatingFirstRow.HasValue && _repeatingLastRow.HasValue)
                {
                    sheet.RepeatingRows = new CellRangeAddress(
                        _repeatingFirstRow.Value,
                        _repeatingLastRow.Value,
                        -1,
                        -1);
                }

                if (_fitToOnePageWide && sheet.PrintSetup != null)
                {
                    sheet.FitToPage = true;
                    sheet.PrintSetup.FitWidth = 1;
                    sheet.PrintSetup.FitHeight = 0;
                }

                if (_autoPrintArea && sheet.PhysicalNumberOfRows > 0)
                {
                    int firstRow = sheet.FirstRowNum;
                    int lastRow = sheet.LastRowNum;
                    int minCol = int.MaxValue;
                    int maxCol = -1;

                    for (int r = firstRow; r <= lastRow; r++)
                    {
                        IRow? row = sheet.GetRow(r);
                        if (row == null || row.LastCellNum <= 0)
                        {
                            continue;
                        }
                        if (row.FirstCellNum >= 0 && row.FirstCellNum < minCol)
                        {
                            minCol = row.FirstCellNum;
                        }
                        if (row.LastCellNum - 1 > maxCol)
                        {
                            maxCol = row.LastCellNum - 1;
                        }
                    }

                    if (maxCol >= 0 && minCol <= maxCol)
                    {
                        workbook.SetPrintArea(i, minCol, maxCol, firstRow, lastRow);
                    }
                }
            }
        }
    }
}
