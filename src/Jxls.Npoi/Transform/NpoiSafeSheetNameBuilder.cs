using System;
using System.Collections.Generic;
using Jxls.Logging;
using NPOI.SS.Util;

namespace Jxls.Transform.Npoi
{
    /// <summary>
    /// Ensures valid and unique Excel sheet names.
    /// </summary>
    public class NpoiSafeSheetNameBuilder : ISafeSheetNameBuilder
    {
        private readonly HashSet<string> _usedSheetNames = new(StringComparer.Ordinal);

        public virtual string CreateSafeSheetName(string? givenSheetName, int index, IJxlsLogger logger)
        {
            string inputName = givenSheetName ?? string.Empty;
            string sheetName = WorkbookUtil.CreateSafeSheetName(inputName);
            int serialNumber = GetFirstSerialNumber();
            string newName = sheetName;
            while (_usedSheetNames.Contains(newName))
            {
                int len = sheetName.Length;
                string nameWithNumber;
                do
                {
                    nameWithNumber = AddSerialNumber(sheetName.Substring(0, len--), serialNumber);
                    newName = WorkbookUtil.CreateSafeSheetName(nameWithNumber);
                } while (!string.Equals(newName, nameWithNumber, StringComparison.Ordinal));
                serialNumber++;
            }
            if (!string.Equals(inputName, newName, StringComparison.Ordinal))
            {
                logger.HandleSheetNameChange(inputName, newName);
            }
            _usedSheetNames.Add(newName);
            return newName;
        }

        protected virtual int GetFirstSerialNumber() => 1;

        protected virtual string AddSerialNumber(string text, int serialNumber)
            => $"{text}({serialNumber})";
    }
}
