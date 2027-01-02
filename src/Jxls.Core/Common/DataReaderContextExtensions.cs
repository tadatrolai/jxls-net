using System;
using System.Collections.Generic;
using System.Data;
using System.Threading;

namespace Jxls.Common
{
    /// <summary>
    /// Zero-buffering streaming adapters for <see cref="IDataReader"/> (e.g. <c>DbDataReader</c> from Dapper,
    /// EF Core, or ADO.NET) and <see cref="IAsyncEnumerable{T}"/> so large result sets can be streamed directly
    /// into <c>SXSSF</c> templates without materializing a <see cref="DataTable"/> or <see cref="List{T}"/> in memory.
    /// </summary>
    public static class DataReaderContextExtensions
    {
        /// <summary>
        /// Wraps an <see cref="IDataReader"/> as a forward-only, zero-buffering <see cref="IEnumerable{T}"/>
        /// of case-insensitive row dictionaries suitable for JXLS <c>jx:each</c> streaming.
        /// </summary>
        public static IEnumerable<IDictionary<string, object?>> AsJxlsEnumerable(
            this IDataReader reader,
            CancellationToken cancellationToken = default)
        {
            if (reader == null) throw new ArgumentNullException(nameof(reader));
            return StreamReaderRows(reader, cancellationToken);
        }

        /// <summary>
        /// Binds an <see cref="IDataReader"/> directly into the JXLS data dictionary under <paramref name="key"/>
        /// as a zero-buffering streaming enumerable.
        /// </summary>
        public static IDictionary<string, object?> PutDataReader(
            this IDictionary<string, object?> data,
            string key,
            IDataReader reader,
            CancellationToken cancellationToken = default)
        {
            if (data == null) throw new ArgumentNullException(nameof(data));
            if (string.IsNullOrWhiteSpace(key)) throw new ArgumentException("Key cannot be null or empty.", nameof(key));
            if (reader == null) throw new ArgumentNullException(nameof(reader));

            data[key] = AsJxlsEnumerable(reader, cancellationToken);
            return data;
        }

        private static IEnumerable<IDictionary<string, object?>> StreamReaderRows(
            IDataReader reader,
            CancellationToken cancellationToken)
        {
            int fieldCount = reader.FieldCount;
            var fieldNames = new string[fieldCount];
            for (int i = 0; i < fieldCount; i++)
            {
                fieldNames[i] = reader.GetName(i);
            }

            while (reader.Read())
            {
                cancellationToken.ThrowIfCancellationRequested();
                var row = new Dictionary<string, object?>(fieldCount, StringComparer.OrdinalIgnoreCase);
                for (int i = 0; i < fieldCount; i++)
                {
                    object? val = reader.IsDBNull(i) ? null : reader.GetValue(i);
                    row[fieldNames[i]] = val;
                }
                yield return row;
            }
        }

#if NET8_0_OR_GREATER
        /// <summary>
        /// Bridges an <see cref="IAsyncEnumerable{T}"/> to a forward-only <see cref="IEnumerable{T}"/>
        /// with cooperative <see cref="CancellationToken"/> checks on every item for streaming <c>jx:each</c> fills.
        /// </summary>
        public static IEnumerable<T> AsJxlsStreamingEnumerable<T>(
            this IAsyncEnumerable<T> source,
            CancellationToken cancellationToken = default)
        {
            if (source == null) throw new ArgumentNullException(nameof(source));
            return StreamAsyncItems(source, cancellationToken);
        }

        /// <summary>
        /// Binds an <see cref="IAsyncEnumerable{T}"/> directly into the JXLS data dictionary under <paramref name="key"/>
        /// for zero-buffering streaming fills.
        /// </summary>
        public static IDictionary<string, object?> PutAsyncEnumerable<T>(
            this IDictionary<string, object?> data,
            string key,
            IAsyncEnumerable<T> source,
            CancellationToken cancellationToken = default)
        {
            if (data == null) throw new ArgumentNullException(nameof(data));
            if (string.IsNullOrWhiteSpace(key)) throw new ArgumentException("Key cannot be null or empty.", nameof(key));
            if (source == null) throw new ArgumentNullException(nameof(source));

            data[key] = AsJxlsStreamingEnumerable(source, cancellationToken);
            return data;
        }

        private static IEnumerable<T> StreamAsyncItems<T>(
            IAsyncEnumerable<T> source,
            CancellationToken cancellationToken)
        {
            var enumerator = source.GetAsyncEnumerator(cancellationToken);
            try
            {
                while (true)
                {
                    cancellationToken.ThrowIfCancellationRequested();
                    if (!enumerator.MoveNextAsync().AsTask().GetAwaiter().GetResult())
                    {
                        break;
                    }
                    yield return enumerator.Current;
                }
            }
            finally
            {
                enumerator.DisposeAsync().AsTask().GetAwaiter().GetResult();
            }
        }
#endif
    }
}
