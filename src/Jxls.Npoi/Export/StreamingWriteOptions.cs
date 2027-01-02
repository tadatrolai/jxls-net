using System;

namespace Jxls.Npoi.Export
{
    /// <summary>
    /// Configuration options for <see cref="JxlsStreamingWriter"/>, the zero-DOM <c>O(1)</c>-memory
    /// forward-only <c>.xlsx</c> writer.
    /// </summary>
    public sealed class StreamingWriteOptions
    {
        /// <summary>
        /// Writes a styled header row (bold + subtle fill) as row 1 of each sheet. Defaults to <c>true</c>.
        /// </summary>
        public bool IncludeHeaderRow { get; set; } = true;

        /// <summary>
        /// Freezes the header row (row 1) when <see cref="IncludeHeaderRow"/> is enabled. Defaults to <c>true</c>.
        /// </summary>
        public bool FreezeHeaderRow { get; set; } = true;

        /// <summary>
        /// Enables an Excel AutoFilter over the header row across all populated columns. Defaults to <c>false</c>.
        /// </summary>
        public bool EnableAutoFilter { get; set; } = false;

        /// <summary>
        /// Neutralizes spreadsheet formula injection (CWE-1236) by prefixing string values starting with
        /// <c>=</c>, <c>+</c>, <c>-</c>, <c>@</c>, <c>\t</c>, or <c>\r</c> with a leading apostrophe (<c>'</c>).
        /// Defaults to <c>false</c> to preserve raw strings unless explicitly enabled.
        /// </summary>
        public bool PreventFormulaInjection { get; set; } = false;

        /// <summary>
        /// Default column width in Excel character units (e.g. <c>16</c>). Set to <c>&lt;= 0</c> to omit explicit column widths.
        /// </summary>
        public double DefaultColumnWidth { get; set; } = 16.0;

        /// <summary>
        /// Compression level used for the underlying ZIP entries. Defaults to <see cref="System.IO.Compression.CompressionLevel.Fastest"/>
        /// for maximum throughput on large datasets.
        /// </summary>
        public System.IO.Compression.CompressionLevel CompressionLevel { get; set; } = System.IO.Compression.CompressionLevel.Fastest;
    }

    /// <summary>
    /// Wraps an Excel formula string so <see cref="JxlsStreamingWriter"/> emits a formula cell (<c>&lt;f&gt;</c>)
    /// instead of a literal text string.
    /// </summary>
    public readonly struct StreamingFormula
    {
        /// <summary>
        /// Formula text without a leading <c>=</c> (if supplied, the leading <c>=</c> is trimmed automatically).
        /// </summary>
        public string Expression { get; }

        public StreamingFormula(string expression)
        {
            if (string.IsNullOrWhiteSpace(expression))
                throw new ArgumentException("Formula expression cannot be empty.", nameof(expression));
            string trimmed = expression.Trim();
            Expression = trimmed.StartsWith("=", StringComparison.Ordinal) ? trimmed.Substring(1) : trimmed;
        }
    }
}
