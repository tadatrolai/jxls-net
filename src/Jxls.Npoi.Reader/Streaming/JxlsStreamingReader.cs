using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Reflection;
using System.Runtime.CompilerServices;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using System.Xml;

namespace Jxls.Npoi.Reader.Streaming
{
    /// <summary>
    /// High-throughput, low-memory forward-only SAX/XmlReader <c>.xlsx</c> reader.
    /// Reads 500k+ row workbooks in constant <c>O(1)</c> row memory without constructing an NPOI DOM workbook.
    /// </summary>
    public static class JxlsStreamingReader
    {
        private static readonly XmlReaderSettings SafeXmlSettings = new()
        {
            IgnoreWhitespace = false,
            IgnoreComments = true,
            DtdProcessing = DtdProcessing.Prohibit,
            XmlResolver = null
        };

        /// <summary>
        /// Lists all worksheet names in workbook order without loading sheet data.
        /// </summary>
        public static IReadOnlyList<string> GetSheetNames(Stream xlsxStream)
        {
            if (xlsxStream == null) throw new ArgumentNullException(nameof(xlsxStream));
            using var archive = new ZipArchive(xlsxStream, ZipArchiveMode.Read, leaveOpen: true);
            return ResolveSheets(archive).Select(s => s.Name).ToList();
        }

        /// <summary>
        /// Streams rows from an <c>.xlsx</c> file on disk using forward-only <see cref="XmlReader"/> parsing.
        /// </summary>
        public static IEnumerable<StreamingRow> ReadRows(string filePath, StreamingReadOptions? options = null)
        {
            if (string.IsNullOrWhiteSpace(filePath)) throw new ArgumentException("File path must not be empty.", nameof(filePath));
            using var fs = new FileStream(filePath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
            foreach (var row in ReadRows(fs, options))
            {
                yield return row;
            }
        }

        /// <summary>
        /// Streams rows from an <c>.xlsx</c> stream using forward-only <see cref="XmlReader"/> parsing.
        /// </summary>
        public static IEnumerable<StreamingRow> ReadRows(Stream xlsxStream, StreamingReadOptions? options = null)
        {
            if (xlsxStream == null) throw new ArgumentNullException(nameof(xlsxStream));
            options ??= new StreamingReadOptions();

            using var archive = new ZipArchive(xlsxStream, ZipArchiveMode.Read, leaveOpen: options.LeaveOpen);
            var sheets = ResolveSheets(archive);
            if (sheets.Count == 0)
            {
                yield break;
            }

            SheetTarget target = SelectSheet(sheets, options);
            var entry = FindEntry(archive, target.Path)
                ?? throw new InvalidDataException($"Worksheet XML '{target.Path}' not found in .xlsx archive.");

            var sharedStrings = LoadSharedStrings(archive);
            var dateStyleIndices = options.ConvertDates ? LoadDateStyleIndices(archive) : null;

            Dictionary<string, int>? headerMap = null;
            bool headerCaptured = !options.HasHeaderRow;

            using var sheetStream = entry.Open();
            using var reader = XmlReader.Create(sheetStream, SafeXmlSettings);

            int currentRowIndex = -1;
            var rowBuffer = new Dictionary<int, object?>();
            int maxColInRow = -1;

            while (reader.Read())
            {
                if (reader.NodeType != XmlNodeType.Element) continue;

                if (reader.LocalName == "row")
                {
                    string? rAttr = reader.GetAttribute("r");
                    currentRowIndex = !string.IsNullOrEmpty(rAttr) && int.TryParse(rAttr, NumberStyles.Integer, CultureInfo.InvariantCulture, out int r1)
                        ? r1 - 1
                        : currentRowIndex + 1;

                    if (currentRowIndex < options.HeaderRowIndex)
                    {
                        reader.Skip();
                        continue;
                    }

                    rowBuffer.Clear();
                    maxColInRow = -1;

                    if (!reader.IsEmptyElement)
                    {
                        int nextSequentialCol = 0;
                        while (reader.Read())
                        {
                            if (reader.NodeType == XmlNodeType.EndElement && reader.LocalName == "row")
                            {
                                break;
                            }
                            if (reader.NodeType == XmlNodeType.Element && reader.LocalName == "c")
                            {
                                string? cellRef = reader.GetAttribute("r");
                                int colIdx = !string.IsNullOrEmpty(cellRef)
                                    ? ParseColumnIndex(cellRef!)
                                    : nextSequentialCol;
                                nextSequentialCol = colIdx + 1;

                                string? cellType = reader.GetAttribute("t");
                                string? styleAttr = reader.GetAttribute("s");
                                int styleIdx = !string.IsNullOrEmpty(styleAttr) && int.TryParse(styleAttr, NumberStyles.Integer, CultureInfo.InvariantCulture, out int sVal)
                                    ? sVal
                                    : -1;

                                object? value = ReadCellValue(reader, cellType, styleIdx, sharedStrings, dateStyleIndices, options.TrimStrings);
                                if (value != null)
                                {
                                    rowBuffer[colIdx] = value;
                                    if (colIdx > maxColInRow) maxColInRow = colIdx;
                                }
                            }
                        }
                    }

                    object?[] values = maxColInRow >= 0 ? new object?[maxColInRow + 1] : Array.Empty<object?>();
                    foreach (var kv in rowBuffer)
                    {
                        values[kv.Key] = kv.Value;
                    }

                    if (!headerCaptured)
                    {
                        headerMap = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
                        for (int i = 0; i < values.Length; i++)
                        {
                            string? h = Convert.ToString(values[i], CultureInfo.InvariantCulture);
                            if (options.TrimStrings && h != null) h = h.Trim();
                            if (!string.IsNullOrWhiteSpace(h) && !headerMap.ContainsKey(h!))
                            {
                                headerMap[h!] = i;
                            }
                        }
                        headerCaptured = true;
                        continue;
                    }

                    var streamingRow = new StreamingRow(currentRowIndex, values, headerMap);
                    if (options.SkipEmptyRows && streamingRow.IsEmpty)
                    {
                        continue;
                    }

                    yield return streamingRow;
                }
            }
        }

        /// <summary>
        /// Streams strongly-typed POCOs from an <c>.xlsx</c> stream by matching header names (or <see cref="ExcelColumnAttribute"/>)
        /// to public writable properties of <typeparamref name="T"/>.
        /// </summary>
        public static IEnumerable<T> Read<T>(Stream xlsxStream, StreamingReadOptions? options = null)
            where T : class, new()
        {
            var props = BuildPropertyBindings<T>();
            foreach (var row in ReadRows(xlsxStream, options))
            {
                yield return MapRow<T>(row, props);
            }
        }

        /// <summary>
        /// Streams strongly-typed POCOs from an <c>.xlsx</c> file on disk.
        /// </summary>
        public static IEnumerable<T> Read<T>(string filePath, StreamingReadOptions? options = null)
            where T : class, new()
        {
            using var fs = new FileStream(filePath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
            foreach (var item in Read<T>(fs, options))
            {
                yield return item;
            }
        }

        /// <summary>
        /// Asynchronously streams strongly-typed POCOs from an <c>.xlsx</c> stream with cooperative cancellation support.
        /// </summary>
        public static async IAsyncEnumerable<T> ReadAsync<T>(
            Stream xlsxStream,
            StreamingReadOptions? options = null,
            [EnumeratorCancellation] CancellationToken cancellationToken = default)
            where T : class, new()
        {
            var props = BuildPropertyBindings<T>();
            int counter = 0;
            foreach (var row in ReadRows(xlsxStream, options))
            {
                cancellationToken.ThrowIfCancellationRequested();
                yield return MapRow<T>(row, props);
                if ((++counter & 0x3FF) == 0)
                {
                    await Task.Yield();
                }
            }
        }

        private static T MapRow<T>(StreamingRow row, List<PropertyBinding> bindings)
            where T : class, new()
        {
            var instance = new T();
            for (int i = 0; i < bindings.Count; i++)
            {
                var b = bindings[i];
                object? raw = b.ColumnIndex.HasValue
                    ? row[b.ColumnIndex.Value]
                    : row[b.HeaderName];

                if (raw == null && !b.ColumnIndex.HasValue && !string.Equals(b.HeaderName, b.Property.Name, StringComparison.OrdinalIgnoreCase))
                {
                    raw = row[b.Property.Name];
                }

                if (raw != null)
                {
                    object? converted = StreamingRow.ConvertToType(raw, b.Property.PropertyType);
                    if (converted != null)
                    {
                        b.Property.SetValue(instance, converted);
                    }
                }
            }
            return instance;
        }

        private static List<PropertyBinding> BuildPropertyBindings<T>()
        {
            var list = new List<PropertyBinding>();
            foreach (var prop in typeof(T).GetProperties(BindingFlags.Public | BindingFlags.Instance))
            {
                if (!prop.CanWrite || prop.GetIndexParameters().Length > 0) continue;
                var attr = prop.GetCustomAttribute<ExcelColumnAttribute>();
                string headerName = !string.IsNullOrWhiteSpace(attr?.HeaderName) ? attr!.HeaderName! : prop.Name;
                int? colIdx = null;
                if (attr != null)
                {
                    if (attr.ColumnIndex >= 0)
                    {
                        colIdx = attr.ColumnIndex;
                    }
                    else if (!string.IsNullOrWhiteSpace(attr.ColumnLetter))
                    {
                        colIdx = ParseColumnIndex(attr.ColumnLetter!);
                    }
                }
                list.Add(new PropertyBinding(prop, headerName, colIdx));
            }
            return list;
        }

        private static object? ReadCellValue(
            XmlReader reader,
            string? cellType,
            int styleIdx,
            List<string> sharedStrings,
            HashSet<int>? dateStyleIndices,
            bool trimStrings)
        {
            if (reader.IsEmptyElement) return null;

            string? rawValue = null;
            StringBuilder? inlineBuilder = null;

            using var cellReader = reader.ReadSubtree();
            cellReader.Read(); // move onto <c>
            while (cellReader.Read())
            {
                if (cellReader.NodeType == XmlNodeType.Element)
                {
                    if (cellReader.LocalName == "v")
                    {
                        rawValue = cellReader.ReadElementContentAsString();
                    }
                    else if (cellReader.LocalName == "is")
                    {
                        inlineBuilder ??= new StringBuilder();
                        ReadRichTextInto(cellReader, inlineBuilder);
                    }
                }
            }

            if (cellType == "inlineStr")
            {
                string s = inlineBuilder?.ToString() ?? string.Empty;
                return trimStrings ? s.Trim() : s;
            }

            if (rawValue == null) return null;

            switch (cellType)
            {
                case "s":
                    if (int.TryParse(rawValue, NumberStyles.Integer, CultureInfo.InvariantCulture, out int ssIdx)
                        && ssIdx >= 0 && ssIdx < sharedStrings.Count)
                    {
                        string s = sharedStrings[ssIdx];
                        return trimStrings ? s.Trim() : s;
                    }
                    return rawValue;

                case "b":
                    return rawValue == "1" || rawValue.Equals("true", StringComparison.OrdinalIgnoreCase);

                case "str":
                case "e":
                    return trimStrings ? rawValue.Trim() : rawValue;

                default:
                    if (double.TryParse(rawValue, NumberStyles.Float | NumberStyles.AllowThousands, CultureInfo.InvariantCulture, out double d))
                    {
                        if (dateStyleIndices != null && styleIdx >= 0 && dateStyleIndices.Contains(styleIdx))
                        {
                            try
                            {
                                return DateTime.FromOADate(d);
                            }
                            catch (ArgumentException)
                            {
                                return d;
                            }
                        }
                        return d;
                    }
                    return trimStrings ? rawValue.Trim() : rawValue;
            }
        }

        private static void ReadRichTextInto(XmlReader reader, StringBuilder sb)
        {
            if (reader.IsEmptyElement) return;
            using var sub = reader.ReadSubtree();
            sub.Read();
            while (sub.Read())
            {
                if (sub.NodeType == XmlNodeType.Element && sub.LocalName == "t")
                {
                    sb.Append(sub.ReadElementContentAsString());
                }
            }
        }

        private static List<string> LoadSharedStrings(ZipArchive archive)
        {
            var list = new List<string>();
            var entry = FindEntry(archive, "xl/sharedStrings.xml");
            if (entry == null) return list;

            using var stream = entry.Open();
            using var reader = XmlReader.Create(stream, SafeXmlSettings);
            var sb = new StringBuilder();

            while (reader.Read())
            {
                if (reader.NodeType == XmlNodeType.Element && reader.LocalName == "si")
                {
                    sb.Clear();
                    ReadRichTextInto(reader, sb);
                    list.Add(sb.ToString());
                }
            }

            return list;
        }

        private static HashSet<int> LoadDateStyleIndices(ZipArchive archive)
        {
            var dateStyles = new HashSet<int>();
            var entry = FindEntry(archive, "xl/styles.xml");
            if (entry == null) return dateStyles;

            var customDateFormatIds = new HashSet<int>();
            using var stream = entry.Open();
            using var reader = XmlReader.Create(stream, SafeXmlSettings);

            bool inCellXfs = false;
            int xfIndex = 0;

            while (reader.Read())
            {
                if (reader.NodeType == XmlNodeType.Element)
                {
                    if (reader.LocalName == "numFmt")
                    {
                        string? idAttr = reader.GetAttribute("numFmtId");
                        string? code = reader.GetAttribute("formatCode");
                        if (int.TryParse(idAttr, NumberStyles.Integer, CultureInfo.InvariantCulture, out int id)
                            && !string.IsNullOrEmpty(code)
                            && IsDateFormatCode(code!))
                        {
                            customDateFormatIds.Add(id);
                        }
                    }
                    else if (reader.LocalName == "cellXfs")
                    {
                        inCellXfs = true;
                        xfIndex = 0;
                    }
                    else if (inCellXfs && reader.LocalName == "xf")
                    {
                        string? numFmtAttr = reader.GetAttribute("numFmtId");
                        if (int.TryParse(numFmtAttr, NumberStyles.Integer, CultureInfo.InvariantCulture, out int numFmtId))
                        {
                            if (IsBuiltInDateFormat(numFmtId) || customDateFormatIds.Contains(numFmtId))
                            {
                                dateStyles.Add(xfIndex);
                            }
                        }
                        xfIndex++;
                    }
                }
                else if (reader.NodeType == XmlNodeType.EndElement && reader.LocalName == "cellXfs")
                {
                    inCellXfs = false;
                }
            }

            return dateStyles;
        }

        private static bool IsBuiltInDateFormat(int numFmtId)
            => (numFmtId >= 14 && numFmtId <= 22) || (numFmtId >= 45 && numFmtId <= 47);

        private static bool IsDateFormatCode(string formatCode)
        {
            // Strip quoted literals and bracketed locale/color tokens before checking date tokens.
            var sb = new StringBuilder(formatCode.Length);
            bool inQuotes = false;
            bool inBrackets = false;
            for (int i = 0; i < formatCode.Length; i++)
            {
                char c = formatCode[i];
                if (c == '"') { inQuotes = !inQuotes; continue; }
                if (inQuotes) continue;
                if (c == '[') { inBrackets = true; continue; }
                if (c == ']') { inBrackets = false; continue; }
                if (inBrackets) continue;
                sb.Append(char.ToLowerInvariant(c));
            }
            string cleaned = sb.ToString();
            return cleaned.Contains("yy") || cleaned.Contains("dd") || cleaned.Contains("hh") || cleaned.Contains("mm");
        }

        private static List<SheetTarget> ResolveSheets(ZipArchive archive)
        {
            var rels = new Dictionary<string, string>(StringComparer.Ordinal);
            var relsEntry = FindEntry(archive, "xl/_rels/workbook.xml.rels");
            if (relsEntry != null)
            {
                using var rs = relsEntry.Open();
                using var rr = XmlReader.Create(rs, SafeXmlSettings);
                while (rr.Read())
                {
                    if (rr.NodeType == XmlNodeType.Element && rr.LocalName == "Relationship")
                    {
                        string? id = rr.GetAttribute("Id");
                        string? target = rr.GetAttribute("Target");
                        if (!string.IsNullOrEmpty(id) && !string.IsNullOrEmpty(target))
                        {
                            rels[id!] = NormalizeZipPath(target!);
                        }
                    }
                }
            }

            var sheets = new List<SheetTarget>();
            var wbEntry = FindEntry(archive, "xl/workbook.xml");
            if (wbEntry != null)
            {
                using var ws = wbEntry.Open();
                using var wr = XmlReader.Create(ws, SafeXmlSettings);
                int fallbackIndex = 1;
                while (wr.Read())
                {
                    if (wr.NodeType == XmlNodeType.Element && wr.LocalName == "sheet")
                    {
                        string name = wr.GetAttribute("name") ?? $"Sheet{fallbackIndex}";
                        string? rid = wr.GetAttribute("id", "http://schemas.openxmlformats.org/officeDocument/2006/relationships")
                                      ?? wr.GetAttribute("r:id");
                        string path = !string.IsNullOrEmpty(rid) && rels.TryGetValue(rid!, out string? mapped)
                            ? mapped
                            : $"xl/worksheets/sheet{fallbackIndex}.xml";
                        sheets.Add(new SheetTarget(name, path));
                        fallbackIndex++;
                    }
                }
            }

            return sheets;
        }

        private static SheetTarget SelectSheet(List<SheetTarget> sheets, StreamingReadOptions options)
        {
            if (!string.IsNullOrWhiteSpace(options.SheetName))
            {
                var found = sheets.FirstOrDefault(s => string.Equals(s.Name, options.SheetName, StringComparison.OrdinalIgnoreCase));
                if (found == null)
                {
                    throw new ArgumentException($"Worksheet '{options.SheetName}' was not found in workbook.", nameof(options));
                }
                return found;
            }

            if (options.SheetIndex < 0 || options.SheetIndex >= sheets.Count)
            {
                throw new ArgumentOutOfRangeException(nameof(options), $"SheetIndex {options.SheetIndex} is out of range (workbook has {sheets.Count} sheets).");
            }
            return sheets[options.SheetIndex];
        }

        private static string NormalizeZipPath(string target)
        {
            string trimmed = target.Replace('\\', '/').TrimStart('/');
            if (!trimmed.StartsWith("xl/", StringComparison.OrdinalIgnoreCase))
            {
                trimmed = "xl/" + trimmed;
            }
            return trimmed;
        }

        private static ZipArchiveEntry? FindEntry(ZipArchive archive, string path)
        {
            foreach (var entry in archive.Entries)
            {
                if (string.Equals(entry.FullName.Replace('\\', '/'), path, StringComparison.OrdinalIgnoreCase))
                {
                    return entry;
                }
            }
            return null;
        }

        private static int ParseColumnIndex(string cellRef)
        {
            int col = 0;
            for (int i = 0; i < cellRef.Length; i++)
            {
                char c = cellRef[i];
                if (c >= 'A' && c <= 'Z')
                {
                    col = col * 26 + (c - 'A' + 1);
                }
                else if (c >= 'a' && c <= 'z')
                {
                    col = col * 26 + (c - 'a' + 1);
                }
                else
                {
                    break;
                }
            }
            return Math.Max(0, col - 1);
        }

        private sealed class SheetTarget
        {
            public string Name { get; }
            public string Path { get; }
            public SheetTarget(string name, string path) { Name = name; Path = path; }
        }

        private sealed class PropertyBinding
        {
            public PropertyInfo Property { get; }
            public string HeaderName { get; }
            public int? ColumnIndex { get; }
            public PropertyBinding(PropertyInfo property, string headerName, int? columnIndex)
            {
                Property = property;
                HeaderName = headerName;
                ColumnIndex = columnIndex;
            }
        }
    }
}
