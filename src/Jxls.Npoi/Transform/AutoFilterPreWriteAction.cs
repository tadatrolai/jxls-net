using System;
using Jxls.Common;
using NPOI.SS.UserModel;
using NPOI.SS.Util;

namespace Jxls.Transform.Npoi
{
    /// <summary>
    /// Pre-write action that applies an Excel AutoFilter to output sheets covering the header row
    /// through the last populated row and column (or an explicit range).
    /// </summary>
    public class AutoFilterPreWriteAction : IPreWriteAction
    {
        private readonly int _headerRowIndex;
        private readonly string? _explicitRange;
        private readonly string[]? _sheetNames;

        /// <summary>
        /// Automatically detects the column span from <paramref name="headerRowIndex"/> (0-based)
        /// and extends the AutoFilter down to <c>sheet.LastRowNum</c>.
        /// </summary>
        public AutoFilterPreWriteAction(int headerRowIndex = 0, params string[]? sheetNames)
        {
            if (headerRowIndex < 0)
            {
                throw new ArgumentOutOfRangeException(nameof(headerRowIndex), "Header row index must be non-negative.");
            }
            _headerRowIndex = headerRowIndex;
            _sheetNames = sheetNames;
        }

        /// <summary>
        /// Applies an explicit Excel AutoFilter range (e.g. <c>"A1:F50"</c>).
        /// </summary>
        public AutoFilterPreWriteAction(string explicitRange, params string[]? sheetNames)
        {
            if (string.IsNullOrWhiteSpace(explicitRange))
            {
                throw new ArgumentException("AutoFilter range cannot be null or empty.", nameof(explicitRange));
            }
            _explicitRange = explicitRange;
            _sheetNames = sheetNames;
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
                ISheet? sheet = workbook.GetSheetAt(i);
                if (sheet == null || !MatchesSheetFilter(sheet.SheetName))
                {
                    continue;
                }

                if (!string.IsNullOrWhiteSpace(_explicitRange))
                {
                    sheet.SetAutoFilter(CellRangeAddress.ValueOf(_explicitRange));
                    continue;
                }

                IRow? headerRow = sheet.GetRow(_headerRowIndex);
                if (headerRow == null || headerRow.LastCellNum <= 0)
                {
                    continue;
                }

                int firstCol = headerRow.FirstCellNum;
                int lastCol = headerRow.LastCellNum - 1;
                int lastRow = Math.Max(_headerRowIndex, sheet.LastRowNum);

                if (firstCol >= 0 && lastCol >= firstCol)
                {
                    sheet.SetAutoFilter(new CellRangeAddress(_headerRowIndex, lastRow, firstCol, lastCol));
                }
            }
        }

        private bool MatchesSheetFilter(string sheetName)
        {
            if (_sheetNames == null || _sheetNames.Length == 0)
            {
                return true;
            }
            foreach (string name in _sheetNames)
            {
                if (string.Equals(name, sheetName, StringComparison.OrdinalIgnoreCase))
                {
                    return true;
                }
            }
            return false;
        }
    }
}
