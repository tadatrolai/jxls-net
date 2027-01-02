using System;

namespace Jxls.Npoi.Reader.Streaming
{
    /// <summary>
    /// Options controlling <see cref="JxlsStreamingReader"/> forward-only SAX XML reading.
    /// </summary>
    public class StreamingReadOptions
    {
        /// <summary>
        /// Zero-based worksheet index to read when <see cref="SheetName"/> is not specified. Defaults to <c>0</c>.
        /// </summary>
        public int SheetIndex { get; set; } = 0;

        /// <summary>
        /// Optional worksheet name to read (case-insensitive). Overrides <see cref="SheetIndex"/> when set.
        /// </summary>
        public string? SheetName { get; set; }

        /// <summary>
        /// Whether the first non-skipped row contains column headers used for name-based lookup and POCO mapping.
        /// Defaults to <c>true</c>.
        /// </summary>
        public bool HasHeaderRow { get; set; } = true;

        /// <summary>
        /// Zero-based row index where the header row (or first data row if <see cref="HasHeaderRow"/> is false) starts.
        /// Defaults to <c>0</c>.
        /// </summary>
        public int HeaderRowIndex { get; set; } = 0;

        /// <summary>
        /// Whether to skip completely empty rows. Defaults to <c>true</c>.
        /// </summary>
        public bool SkipEmptyRows { get; set; } = true;

        /// <summary>
        /// Whether to trim leading/trailing whitespace from string values and header names. Defaults to <c>false</c>.
        /// </summary>
        public bool TrimStrings { get; set; } = false;

        /// <summary>
        /// Whether to convert numeric cells formatted with Excel built-in/custom date formats to <see cref="DateTime"/>.
        /// Defaults to <c>true</c>.
        /// </summary>
        public bool ConvertDates { get; set; } = true;

        /// <summary>
        /// Whether to keep the underlying input stream open when the reader is disposed. Defaults to <c>false</c>.
        /// </summary>
        public bool LeaveOpen { get; set; } = false;
    }
}
