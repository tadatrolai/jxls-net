using System;

namespace Jxls.Npoi.Reader
{
    /// <summary>
    /// Maps a POCO property to an Excel column by header name, column letter (e.g. <c>"C"</c>),
    /// or 0-based column index, with optional validation metadata.
    /// </summary>
    [AttributeUsage(AttributeTargets.Property, AllowMultiple = false, Inherited = true)]
    public sealed class ExcelColumnAttribute : Attribute
    {
        /// <summary>Header text to match (case-insensitive, trimmed) in the header row.</summary>
        public string? HeaderName { get; set; }

        /// <summary>Optional 0-based column index (takes precedence over <see cref="HeaderName"/> when &gt;= 0).</summary>
        public int ColumnIndex { get; set; } = -1;

        /// <summary>Optional Excel column letter (e.g. <c>"A"</c>, <c>"C"</c>, <c>"AA"</c>).</summary>
        public string? ColumnLetter { get; set; }

        /// <summary>When <c>true</c>, blank/empty cells produce an <see cref="ExcelReadError"/>.</summary>
        public bool Required { get; set; }

        /// <summary>Optional exact date format string used when parsing string-typed date cells.</summary>
        public string? DateFormat { get; set; }

        /// <summary>Trims leading/trailing whitespace on string values (default <c>true</c>).</summary>
        public bool Trim { get; set; } = true;

        public ExcelColumnAttribute()
        {
        }

        public ExcelColumnAttribute(string headerName)
        {
            HeaderName = headerName;
        }

        public ExcelColumnAttribute(int columnIndex)
        {
            ColumnIndex = columnIndex;
        }
    }
}
