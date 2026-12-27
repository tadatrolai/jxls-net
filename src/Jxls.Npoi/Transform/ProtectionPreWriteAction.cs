using System;
using Jxls.Common;
using NPOI.SS.UserModel;

namespace Jxls.Transform.Npoi
{
    /// <summary>
    /// Pre-write action that applies password protection to all output sheets (read-only editing protection).
    /// </summary>
    public class ProtectionPreWriteAction : IPreWriteAction
    {
        private readonly string _password;
        private readonly string[]? _sheetNames;

        /// <param name="password">Sheet protection password (non-null).</param>
        /// <param name="sheetNames">Optional subset of sheet names to protect; when null/empty, protects all sheets.</param>
        public ProtectionPreWriteAction(string password, params string[]? sheetNames)
        {
            _password = password ?? throw new ArgumentNullException(nameof(password));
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
                ISheet sheet = workbook.GetSheetAt(i);
                if (sheet == null)
                {
                    continue;
                }

                if (_sheetNames != null && _sheetNames.Length > 0)
                {
                    bool matched = false;
                    foreach (var name in _sheetNames)
                    {
                        if (string.Equals(name, sheet.SheetName, StringComparison.OrdinalIgnoreCase))
                        {
                            matched = true;
                            break;
                        }
                    }
                    if (!matched)
                    {
                        continue;
                    }
                }

                sheet.ProtectSheet(_password);
            }
        }
    }
}
