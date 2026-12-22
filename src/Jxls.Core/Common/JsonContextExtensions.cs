using System;
using System.Collections.Generic;
using System.IO;
using System.Text.Json;

namespace Jxls.Common
{
    /// <summary>
    /// Helpers for binding JSON strings, streams, and <see cref="JsonElement"/> payloads
    /// directly into JXLS template contexts with case-insensitive property lookup.
    /// </summary>
    public static class JsonContextExtensions
    {
        /// <summary>
        /// Converts a <see cref="JsonElement"/> recursively into JXLS-friendly CLR values
        /// (<see cref="Dictionary{TKey, TValue}"/>, <see cref="List{T}"/>, <see cref="decimal"/>, <see cref="double"/>, <see cref="bool"/>, <see cref="string"/>, or <see langword="null"/>).
        /// </summary>
        public static object? ToJxlsValue(this JsonElement element)
        {
            switch (element.ValueKind)
            {
                case JsonValueKind.Object:
                    var dict = new Dictionary<string, object?>(StringComparer.OrdinalIgnoreCase);
                    foreach (var prop in element.EnumerateObject())
                    {
                        dict[prop.Name] = ToJxlsValue(prop.Value);
                    }
                    return dict;

                case JsonValueKind.Array:
                    var list = new List<object?>();
                    foreach (var item in element.EnumerateArray())
                    {
                        list.Add(ToJxlsValue(item));
                    }
                    return list;

                case JsonValueKind.String:
                    return element.GetString();

                case JsonValueKind.Number:
                    if (element.TryGetInt64(out var l)) return l;
                    if (element.TryGetDecimal(out var dec)) return dec;
                    return element.GetDouble();

                case JsonValueKind.True:
                    return true;

                case JsonValueKind.False:
                    return false;

                case JsonValueKind.Null:
                case JsonValueKind.Undefined:
                default:
                    return null;
            }
        }

        /// <summary>
        /// Parses a JSON object string into a case-insensitive dictionary suitable for <c>JxlsTemplateFiller.Fill(...)</c>.
        /// </summary>
        public static IDictionary<string, object?> ParseJsonObject(string json)
        {
            if (json == null) throw new ArgumentNullException(nameof(json));
            using var doc = JsonDocument.Parse(json);
            if (doc.RootElement.ValueKind != JsonValueKind.Object)
            {
                throw new JxlsException($"Expected JSON object at root, got {doc.RootElement.ValueKind}.");
            }
            return (IDictionary<string, object?>)doc.RootElement.ToJxlsValue()!;
        }

        /// <summary>
        /// Parses a JSON array string into a list of values suitable for <c>jx:each</c>.
        /// </summary>
        public static IList<object?> ParseJsonArray(string json)
        {
            if (json == null) throw new ArgumentNullException(nameof(json));
            using var doc = JsonDocument.Parse(json);
            if (doc.RootElement.ValueKind != JsonValueKind.Array)
            {
                throw new JxlsException($"Expected JSON array at root, got {doc.RootElement.ValueKind}.");
            }
            return (IList<object?>)doc.RootElement.ToJxlsValue()!;
        }

        /// <summary>
        /// Parses a JSON string (object or array) and stores it in the template data dictionary under <paramref name="key"/>.
        /// </summary>
        public static IDictionary<string, object?> PutJson(
            this IDictionary<string, object?> data,
            string key,
            string json)
        {
            if (data == null) throw new ArgumentNullException(nameof(data));
            if (string.IsNullOrEmpty(key)) throw new ArgumentException("Key cannot be null or empty.", nameof(key));
            if (json == null) throw new ArgumentNullException(nameof(json));

            using var doc = JsonDocument.Parse(json);
            data[key] = doc.RootElement.ToJxlsValue();
            return data;
        }

        /// <summary>
        /// Parses a JSON stream (object or array) and stores it in the template data dictionary under <paramref name="key"/>.
        /// </summary>
        public static IDictionary<string, object?> PutJson(
            this IDictionary<string, object?> data,
            string key,
            Stream jsonStream)
        {
            if (data == null) throw new ArgumentNullException(nameof(data));
            if (string.IsNullOrEmpty(key)) throw new ArgumentException("Key cannot be null or empty.", nameof(key));
            if (jsonStream == null) throw new ArgumentNullException(nameof(jsonStream));

            using var doc = JsonDocument.Parse(jsonStream);
            data[key] = doc.RootElement.ToJxlsValue();
            return data;
        }
    }
}
