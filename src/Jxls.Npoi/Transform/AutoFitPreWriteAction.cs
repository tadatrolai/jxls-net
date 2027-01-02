using System;
using Jxls.Common;
using Jxls.Npoi.Export;
using NPOI.SS.UserModel;

namespace Jxls.Transform.Npoi
{
    /// <summary>
    /// Pre-write action that runs <see cref="PureManagedAutoFitEngine"/> across output sheets
    /// (zero <c>libgdiplus</c> / SkiaSharp dependency).
    /// </summary>
    public sealed class AutoFitPreWriteAction : IPreWriteAction
    {
        private readonly AutoFitOptions? _options;
        private readonly string[]? _sheetNames;

        public AutoFitPreWriteAction(AutoFitOptions? options = null, params string[]? sheetNames)
        {
            _options = options;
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
                if (sheet == null || !MatchesSheetFilter(sheet.SheetName)) continue;
                PureManagedAutoFitEngine.AutoFitSheet(sheet, _options);
            }
        }

        private bool MatchesSheetFilter(string sheetName)
        {
            if (_sheetNames == null || _sheetNames.Length == 0) return true;
            foreach (string s in _sheetNames)
            {
                if (string.Equals(s, sheetName, StringComparison.OrdinalIgnoreCase)) return true;
            }
            return false;
        }
    }
}
