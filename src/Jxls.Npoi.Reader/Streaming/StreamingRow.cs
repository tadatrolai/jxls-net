using System;
using System.Collections.Generic;
using System.Globalization;

namespace Jxls.Npoi.Reader.Streaming
{
    /// <summary>
    /// Represents a single row yielded by <see cref="JxlsStreamingReader"/> with zero DOM workbook overhead.
    /// </summary>
    public sealed class StreamingRow
    {
        private readonly object?[] _values;
        private readonly IReadOnlyDictionary<string, int>? _headerMap;

        /// <summary>
        /// Zero-based Excel row index (e.g., row 1 in Excel is index 0).
        /// </summary>
        public int RowIndex { get; }

        /// <summary>
        /// Number of columns populated in this row (up to the highest non-empty column index + 1).
        /// </summary>
        public int CellCount => _values.Length;

        /// <summary>
        /// Raw cell values indexed by zero-based column index.
        /// </summary>
        public IReadOnlyList<object?> Values => _values;

        internal StreamingRow(int rowIndex, object?[] values, IReadOnlyDictionary<string, int>? headerMap)
        {
            RowIndex = rowIndex;
            _values = values;
            _headerMap = headerMap;
        }

        /// <summary>
        /// Gets the raw value at the specified zero-based column index, or <c>null</c> if out of bounds.
        /// </summary>
        public object? this[int columnIndex]
            => columnIndex >= 0 && columnIndex < _values.Length ? _values[columnIndex] : null;

        /// <summary>
        /// Gets the raw value for the specified header column name (case-insensitive), or <c>null</c> if not found.
        /// </summary>
        public object? this[string columnName]
        {
            get
            {
                if (_headerMap != null && _headerMap.TryGetValue(columnName, out int idx))
                {
                    return this[idx];
                }
                return null;
            }
        }

        /// <summary>
        /// Gets a typed value at <paramref name="columnIndex"/>, returning <paramref name="defaultValue"/> when null or empty.
        /// </summary>
        public T? GetValue<T>(int columnIndex, T? defaultValue = default)
            => ConvertValue(this[columnIndex], defaultValue);

        /// <summary>
        /// Gets a typed value for <paramref name="columnName"/>, returning <paramref name="defaultValue"/> when null or empty.
        /// </summary>
        public T? GetValue<T>(string columnName, T? defaultValue = default)
            => ConvertValue(this[columnName], defaultValue);

        /// <summary>
        /// Returns <c>true</c> if all cells in this row are null or whitespace strings.
        /// </summary>
        public bool IsEmpty
        {
            get
            {
                for (int i = 0; i < _values.Length; i++)
                {
                    var v = _values[i];
                    if (v != null && !(v is string s && string.IsNullOrWhiteSpace(s)))
                    {
                        return false;
                    }
                }
                return true;
            }
        }

        internal static T? ConvertValue<T>(object? raw, T? defaultValue = default)
        {
            if (raw == null) return defaultValue;
            if (raw is string str && string.IsNullOrWhiteSpace(str))
            {
                if (typeof(T) == typeof(string))
                {
                    return (T)(object)str;
                }
                return defaultValue;
            }

            object? converted = ConvertToType(raw, typeof(T));
            return converted == null ? defaultValue : (T)converted;
        }

        internal static object? ConvertToType(object? raw, Type targetType)
        {
            if (raw == null) return null;

            Type underlying = Nullable.GetUnderlyingType(targetType) ?? targetType;
            if (underlying.IsInstanceOfType(raw))
            {
                return raw;
            }

            if (underlying == typeof(string))
            {
                return Convert.ToString(raw, CultureInfo.InvariantCulture);
            }

            if (raw is string s)
            {
                s = s.Trim();
                if (s.Length == 0)
                {
                    return Nullable.GetUnderlyingType(targetType) != null ? null : Activator.CreateInstance(underlying);
                }
                if (underlying == typeof(bool))
                {
                    if (s == "1" || s.Equals("yes", StringComparison.OrdinalIgnoreCase)) return true;
                    if (s == "0" || s.Equals("no", StringComparison.OrdinalIgnoreCase)) return false;
                    return bool.Parse(s);
                }
                if (underlying == typeof(Guid)) return Guid.Parse(s);
                if (underlying == typeof(DateTime)) return DateTime.Parse(s, CultureInfo.InvariantCulture);
                if (underlying == typeof(DateTimeOffset)) return DateTimeOffset.Parse(s, CultureInfo.InvariantCulture);
                if (underlying.IsEnum) return Enum.Parse(underlying, s, ignoreCase: true);
                return Convert.ChangeType(s, underlying, CultureInfo.InvariantCulture);
            }

            if (underlying == typeof(DateTime) && raw is double oaDate)
            {
                return DateTime.FromOADate(oaDate);
            }
            if (underlying == typeof(DateTimeOffset) && raw is DateTime dt)
            {
                return new DateTimeOffset(dt);
            }
            if (underlying == typeof(decimal))
            {
                return Convert.ToDecimal(raw, CultureInfo.InvariantCulture);
            }
            if (underlying == typeof(int))
            {
                return Convert.ToInt32(raw, CultureInfo.InvariantCulture);
            }
            if (underlying == typeof(long))
            {
                return Convert.ToInt64(raw, CultureInfo.InvariantCulture);
            }
            if (underlying == typeof(double))
            {
                return Convert.ToDouble(raw, CultureInfo.InvariantCulture);
            }
            if (underlying == typeof(float))
            {
                return Convert.ToSingle(raw, CultureInfo.InvariantCulture);
            }
            if (underlying == typeof(bool))
            {
                return Convert.ToBoolean(raw, CultureInfo.InvariantCulture);
            }
            if (underlying.IsEnum)
            {
                return Enum.ToObject(underlying, Convert.ToInt32(raw, CultureInfo.InvariantCulture));
            }

            return Convert.ChangeType(raw, underlying, CultureInfo.InvariantCulture);
        }
    }
}
