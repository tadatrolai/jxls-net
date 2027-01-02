using System;
using System.Collections.Generic;

namespace Jxls.Npoi.Reader
{
    /// <summary>
    /// Detailed cell-level error reported when reading or validating an Excel workbook.
    /// </summary>
    public sealed class ExcelReadError
    {
        public string SheetName { get; }

        /// <summary>1-based Excel row number.</summary>
        public int RowNumber { get; }

        /// <summary>Excel column letter (e.g. <c>"C"</c>).</summary>
        public string ColumnLetter { get; }

        public string PropertyName { get; }

        public string? RawValue { get; }

        public string Message { get; }

        public ExcelReadError(
            string sheetName,
            int rowNumber,
            string columnLetter,
            string propertyName,
            string? rawValue,
            string message)
        {
            SheetName = sheetName ?? string.Empty;
            RowNumber = rowNumber;
            ColumnLetter = columnLetter ?? string.Empty;
            PropertyName = propertyName ?? string.Empty;
            RawValue = rawValue;
            Message = message ?? string.Empty;
        }

        public override string ToString()
            => $"{SheetName}!{ColumnLetter}{RowNumber} ({PropertyName}): {Message}" +
               (RawValue != null ? $" [raw='{RawValue}']" : string.Empty);
    }

    /// <summary>
    /// Result of reading an Excel sheet into strongly-typed objects, including any per-cell validation errors.
    /// </summary>
    public sealed class ExcelReadResult<T>
    {
        public IReadOnlyList<T> Data { get; }
        public IReadOnlyList<ExcelReadError> Errors { get; }
        public int TotalRowsProcessed { get; }
        public bool IsValid => Errors.Count == 0;

        public ExcelReadResult(IReadOnlyList<T> data, IReadOnlyList<ExcelReadError> errors, int totalRowsProcessed)
        {
            Data = data ?? Array.Empty<T>();
            Errors = errors ?? Array.Empty<ExcelReadError>();
            TotalRowsProcessed = totalRowsProcessed;
        }
    }
}
