using System;
using System.Collections.Generic;
using System.Data;

namespace Jxls.Common
{
    /// <summary>
    /// Helpers for binding <see cref="DataTable"/> and <see cref="IDataReader"/> data sources into JXLS template contexts.
    /// </summary>
    public static class DataTableContextExtensions
    {
        /// <summary>
        /// Converts a <see cref="DataTable"/> into a list of row dictionaries suitable for <c>jx:each</c>.
        /// <see cref="DBNull.Value"/> cells are normalized to <see langword="null"/>.
        /// </summary>
        public static IList<IDictionary<string, object?>> ToJxlsRows(this DataTable table)
        {
            if (table == null) throw new ArgumentNullException(nameof(table));

            var rows = new List<IDictionary<string, object?>>(table.Rows.Count);
            var columns = table.Columns;
            foreach (DataRow row in table.Rows)
            {
                var dict = new Dictionary<string, object?>(columns.Count, StringComparer.OrdinalIgnoreCase);
                for (var i = 0; i < columns.Count; i++)
                {
                    var val = row[i];
                    dict[columns[i].ColumnName] = val == DBNull.Value ? null : val;
                }
                rows.Add(dict);
            }
            return rows;
        }

        /// <summary>
        /// Reads all rows from an <see cref="IDataReader"/> into a list of row dictionaries suitable for <c>jx:each</c>.
        /// <see cref="DBNull.Value"/> cells are normalized to <see langword="null"/>.
        /// </summary>
        public static IList<IDictionary<string, object?>> ToJxlsRows(this IDataReader reader)
        {
            if (reader == null) throw new ArgumentNullException(nameof(reader));

            var rows = new List<IDictionary<string, object?>>();
            var fieldCount = reader.FieldCount;
            var names = new string[fieldCount];
            for (var i = 0; i < fieldCount; i++)
            {
                names[i] = reader.GetName(i);
            }

            while (reader.Read())
            {
                var dict = new Dictionary<string, object?>(fieldCount, StringComparer.OrdinalIgnoreCase);
                for (var i = 0; i < fieldCount; i++)
                {
                    var val = reader.GetValue(i);
                    dict[names[i]] = val == DBNull.Value ? null : val;
                }
                rows.Add(dict);
            }
            return rows;
        }

        /// <summary>
        /// Adds a <see cref="DataTable"/> to a template data dictionary under <paramref name="key"/>.
        /// </summary>
        public static IDictionary<string, object?> PutDataTable(
            this IDictionary<string, object?> data,
            string key,
            DataTable table)
        {
            if (data == null) throw new ArgumentNullException(nameof(data));
            if (string.IsNullOrEmpty(key)) throw new ArgumentException("Key cannot be null or empty.", nameof(key));
            data[key] = table.ToJxlsRows();
            return data;
        }

        /// <summary>
        /// Adds an <see cref="IDataReader"/> to a template data dictionary under <paramref name="key"/>.
        /// </summary>
        public static IDictionary<string, object?> PutDataReader(
            this IDictionary<string, object?> data,
            string key,
            IDataReader reader)
        {
            if (data == null) throw new ArgumentNullException(nameof(data));
            if (string.IsNullOrEmpty(key)) throw new ArgumentException("Key cannot be null or empty.", nameof(key));
            data[key] = reader.ToJxlsRows();
            return data;
        }
    }
}
