using System;
using System.Collections.Generic;
using System.Data;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Reflection;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using System.Xml;

namespace Jxls.Npoi.Export
{
    /// <summary>
    /// Zero-DOM, forward-only <c>O(1)</c>-memory <c>.xlsx</c> writer (similar to Aspose LightCells / OpenXML SAX).
    /// Streams worksheet XML directly into a <see cref="ZipArchive"/> using <c>inlineStr</c> cells without
    /// building an in-memory DOM or SharedStrings table, capable of writing 1M+ rows with minimal GC pressure.
    /// </summary>
    public sealed class JxlsStreamingWriter : IDisposable
    {
        private const string MainNs = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        private const string RelNs = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        private const string PackageRelNs = "http://schemas.openxmlformats.org/package/2006/relationships";
        private const string ContentTypesNs = "http://schemas.openxmlformats.org/package/2006/content-types";

        private static readonly XmlWriterSettings XmlSettings = new()
        {
            Encoding = new UTF8Encoding(encoderShouldEmitUTF8Identifier: false),
            Indent = false,
            OmitXmlDeclaration = false,
            CloseOutput = false
        };

        private readonly ZipArchive _archive;
        private readonly StreamingWriteOptions _options;
        private readonly List<(int SheetId, string Name, string Target)> _sheets = new();
        private bool _finalized;
        private bool _disposed;

        /// <summary>
        /// Initializes a new streaming <c>.xlsx</c> writer targeting <paramref name="outputStream"/>.
        /// </summary>
        public JxlsStreamingWriter(Stream outputStream, StreamingWriteOptions? options = null, bool leaveOpen = true)
        {
            if (outputStream == null) throw new ArgumentNullException(nameof(outputStream));
            _options = options ?? new StreamingWriteOptions();
            _archive = new ZipArchive(outputStream, ZipArchiveMode.Create, leaveOpen);
        }

        /// <summary>
        /// Streams a strongly-typed sequence of POCOs as a worksheet using public readable properties as columns.
        /// </summary>
        public long WriteSheet<T>(string sheetName, IEnumerable<T> rows)
        {
            if (rows == null) throw new ArgumentNullException(nameof(rows));
            var props = typeof(T).GetProperties(BindingFlags.Public | BindingFlags.Instance)
                .Where(p => p.CanRead && p.GetIndexParameters().Length == 0)
                .ToArray();

            var headers = props.Select(p => p.Name).ToArray();
            var valuesBuffer = new object?[props.Length];

            IEnumerable<object?[]> EnumerateRows()
            {
                foreach (var item in rows)
                {
                    for (int i = 0; i < props.Length; i++)
                    {
                        valuesBuffer[i] = item == null ? null : props[i].GetValue(item);
                    }
                    yield return valuesBuffer;
                }
            }

            return WriteSheet(sheetName, headers, EnumerateRows());
        }

        /// <summary>
        /// Streams an <see cref="IDataReader"/> directly into a worksheet in a single forward-only pass.
        /// </summary>
        public long WriteSheet(string sheetName, IDataReader reader)
        {
            if (reader == null) throw new ArgumentNullException(nameof(reader));
            int fieldCount = reader.FieldCount;
            var headers = new string[fieldCount];
            for (int i = 0; i < fieldCount; i++)
            {
                headers[i] = reader.GetName(i);
            }

            var valuesBuffer = new object?[fieldCount];
            IEnumerable<object?[]> EnumerateRows()
            {
                while (reader.Read())
                {
                    for (int i = 0; i < fieldCount; i++)
                    {
                        valuesBuffer[i] = reader.IsDBNull(i) ? null : reader.GetValue(i);
                    }
                    yield return valuesBuffer;
                }
            }

            return WriteSheet(sheetName, headers, EnumerateRows());
        }

        /// <summary>
        /// Streams arbitrary rows with explicit column headers directly into a worksheet.
        /// Returns the number of data rows written (excluding the optional header row).
        /// </summary>
        public long WriteSheet(string sheetName, IReadOnlyList<string> headers, IEnumerable<object?[]> rows)
        {
            EnsureNotFinalized();
            if (headers == null) throw new ArgumentNullException(nameof(headers));
            if (rows == null) throw new ArgumentNullException(nameof(rows));

            string safeName = SanitizeSheetName(sheetName, _sheets.Count + 1);
            int sheetIndex = _sheets.Count + 1;
            string entryPath = $"xl/worksheets/sheet{sheetIndex}.xml";
            _sheets.Add((sheetIndex, safeName, $"worksheets/sheet{sheetIndex}.xml"));

            var entry = _archive.CreateEntry(entryPath, _options.CompressionLevel);
            long dataRowCount = 0;

            using (var entryStream = entry.Open())
            using (var writer = XmlWriter.Create(entryStream, XmlSettings))
            {
                writer.WriteStartDocument(standalone: true);
                writer.WriteStartElement("worksheet", MainNs);

                if (_options.IncludeHeaderRow && _options.FreezeHeaderRow)
                {
                    writer.WriteStartElement("sheetViews");
                    writer.WriteStartElement("sheetView");
                    writer.WriteAttributeString("workbookViewId", "0");
                    writer.WriteStartElement("pane");
                    writer.WriteAttributeString("ySplit", "1");
                    writer.WriteAttributeString("topLeftCell", "A2");
                    writer.WriteAttributeString("activePane", "bottomLeft");
                    writer.WriteAttributeString("state", "frozen");
                    writer.WriteEndElement(); // pane
                    writer.WriteEndElement(); // sheetView
                    writer.WriteEndElement(); // sheetViews
                }

                if (_options.DefaultColumnWidth > 0 && headers.Count > 0)
                {
                    writer.WriteStartElement("cols");
                    writer.WriteStartElement("col");
                    writer.WriteAttributeString("min", "1");
                    writer.WriteAttributeString("max", headers.Count.ToString(CultureInfo.InvariantCulture));
                    writer.WriteAttributeString("width", _options.DefaultColumnWidth.ToString("0.##", CultureInfo.InvariantCulture));
                    writer.WriteAttributeString("customWidth", "1");
                    writer.WriteEndElement();
                    writer.WriteEndElement();
                }

                writer.WriteStartElement("sheetData");

                long excelRow = 1;
                if (_options.IncludeHeaderRow && headers.Count > 0)
                {
                    WriteHeaderRow(writer, excelRow, headers);
                    excelRow++;
                }

                foreach (var rowValues in rows)
                {
                    WriteDataRow(writer, excelRow, rowValues);
                    excelRow++;
                    dataRowCount++;
                }

                writer.WriteEndElement(); // sheetData

                if (_options.EnableAutoFilter && _options.IncludeHeaderRow && headers.Count > 0)
                {
                    string lastCol = ColumnIndexToLetters(headers.Count - 1);
                    long lastRow = Math.Max(1, excelRow - 1);
                    writer.WriteStartElement("autoFilter");
                    writer.WriteAttributeString("ref", $"A1:{lastCol}{lastRow}");
                    writer.WriteEndElement();
                }

                writer.WriteEndElement(); // worksheet
                writer.WriteEndDocument();
            }

            return dataRowCount;
        }

#if NET8_0_OR_GREATER
        /// <summary>
        /// Asynchronously streams an <see cref="IAsyncEnumerable{T}"/> into a worksheet with <c>O(1)</c> memory.
        /// </summary>
        public async Task<long> WriteSheetAsync<T>(string sheetName, IAsyncEnumerable<T> rows, CancellationToken cancellationToken = default)
        {
            EnsureNotFinalized();
            if (rows == null) throw new ArgumentNullException(nameof(rows));

            var props = typeof(T).GetProperties(BindingFlags.Public | BindingFlags.Instance)
                .Where(p => p.CanRead && p.GetIndexParameters().Length == 0)
                .ToArray();
            var headers = props.Select(p => p.Name).ToArray();

            string safeName = SanitizeSheetName(sheetName, _sheets.Count + 1);
            int sheetIndex = _sheets.Count + 1;
            string entryPath = $"xl/worksheets/sheet{sheetIndex}.xml";
            _sheets.Add((sheetIndex, safeName, $"worksheets/sheet{sheetIndex}.xml"));

            var entry = _archive.CreateEntry(entryPath, _options.CompressionLevel);
            long dataRowCount = 0;

            using (var entryStream = entry.Open())
            using (var writer = XmlWriter.Create(entryStream, XmlSettings))
            {
                writer.WriteStartDocument(standalone: true);
                writer.WriteStartElement("worksheet", MainNs);

                if (_options.IncludeHeaderRow && _options.FreezeHeaderRow)
                {
                    writer.WriteStartElement("sheetViews");
                    writer.WriteStartElement("sheetView");
                    writer.WriteAttributeString("workbookViewId", "0");
                    writer.WriteStartElement("pane");
                    writer.WriteAttributeString("ySplit", "1");
                    writer.WriteAttributeString("topLeftCell", "A2");
                    writer.WriteAttributeString("activePane", "bottomLeft");
                    writer.WriteAttributeString("state", "frozen");
                    writer.WriteEndElement();
                    writer.WriteEndElement();
                    writer.WriteEndElement();
                }

                if (_options.DefaultColumnWidth > 0 && headers.Length > 0)
                {
                    writer.WriteStartElement("cols");
                    writer.WriteStartElement("col");
                    writer.WriteAttributeString("min", "1");
                    writer.WriteAttributeString("max", headers.Length.ToString(CultureInfo.InvariantCulture));
                    writer.WriteAttributeString("width", _options.DefaultColumnWidth.ToString("0.##", CultureInfo.InvariantCulture));
                    writer.WriteAttributeString("customWidth", "1");
                    writer.WriteEndElement();
                    writer.WriteEndElement();
                }

                writer.WriteStartElement("sheetData");

                long excelRow = 1;
                if (_options.IncludeHeaderRow && headers.Length > 0)
                {
                    WriteHeaderRow(writer, excelRow, headers);
                    excelRow++;
                }

                var valuesBuffer = new object?[props.Length];
                await foreach (var item in rows.WithCancellation(cancellationToken).ConfigureAwait(false))
                {
                    for (int i = 0; i < props.Length; i++)
                    {
                        valuesBuffer[i] = item == null ? null : props[i].GetValue(item);
                    }
                    WriteDataRow(writer, excelRow, valuesBuffer);
                    excelRow++;
                    dataRowCount++;
                }

                writer.WriteEndElement(); // sheetData

                if (_options.EnableAutoFilter && _options.IncludeHeaderRow && headers.Length > 0)
                {
                    string lastCol = ColumnIndexToLetters(headers.Length - 1);
                    long lastRow = Math.Max(1, excelRow - 1);
                    writer.WriteStartElement("autoFilter");
                    writer.WriteAttributeString("ref", $"A1:{lastCol}{lastRow}");
                    writer.WriteEndElement();
                }

                writer.WriteEndElement(); // worksheet
                writer.WriteEndDocument();
            }

            return dataRowCount;
        }
#endif

        /// <summary>
        /// Writes the package metadata parts (<c>[Content_Types].xml</c>, <c>_rels/.rels</c>,
        /// <c>xl/workbook.xml</c>, <c>xl/_rels/workbook.xml.rels</c>, <c>xl/styles.xml</c>) and finalizes the archive.
        /// Called automatically by <see cref="Dispose"/> if not invoked explicitly.
        /// </summary>
        public void Complete()
        {
            if (_finalized) return;
            _finalized = true;

            if (_sheets.Count == 0)
            {
                // Ensure a valid workbook has at least one sheet
                _finalized = false;
                WriteSheet("Sheet1", Array.Empty<string>(), Array.Empty<object?[]>());
                _finalized = true;
            }

            WriteContentTypes();
            WriteRootRels();
            WriteWorkbookXml();
            WriteWorkbookRels();
            WriteStylesXml();
        }

        public void Dispose()
        {
            if (_disposed) return;
            try
            {
                Complete();
            }
            finally
            {
                _archive.Dispose();
                _disposed = true;
            }
        }

        private void EnsureNotFinalized()
        {
            if (_disposed) throw new ObjectDisposedException(nameof(JxlsStreamingWriter));
            if (_finalized) throw new InvalidOperationException("Cannot write additional sheets after Complete() has been called.");
        }

        private void WriteHeaderRow(XmlWriter writer, long rowNum, IReadOnlyList<string> headers)
        {
            writer.WriteStartElement("row");
            writer.WriteAttributeString("r", rowNum.ToString(CultureInfo.InvariantCulture));
            for (int c = 0; c < headers.Count; c++)
            {
                string cellRef = ColumnIndexToLetters(c) + rowNum.ToString(CultureInfo.InvariantCulture);
                writer.WriteStartElement("c");
                writer.WriteAttributeString("r", cellRef);
                writer.WriteAttributeString("s", "1"); // Bold header style
                writer.WriteAttributeString("t", "inlineStr");
                writer.WriteStartElement("is");
                writer.WriteElementString("t", SanitizeXmlText(headers[c] ?? string.Empty));
                writer.WriteEndElement(); // is
                writer.WriteEndElement(); // c
            }
            writer.WriteEndElement(); // row
        }

        private void WriteDataRow(XmlWriter writer, long rowNum, object?[]? values)
        {
            writer.WriteStartElement("row");
            writer.WriteAttributeString("r", rowNum.ToString(CultureInfo.InvariantCulture));

            if (values != null)
            {
                string rowSuffix = rowNum.ToString(CultureInfo.InvariantCulture);
                for (int c = 0; c < values.Length; c++)
                {
                    object? val = values[c];
                    if (val == null || val == DBNull.Value) continue;

                    string cellRef = ColumnIndexToLetters(c) + rowSuffix;
                    writer.WriteStartElement("c");
                    writer.WriteAttributeString("r", cellRef);

                    switch (val)
                    {
                        case StreamingFormula formula:
                            writer.WriteElementString("f", SanitizeXmlText(formula.Expression));
                            break;
                        case bool b:
                            writer.WriteAttributeString("t", "b");
                            writer.WriteElementString("v", b ? "1" : "0");
                            break;
                        case byte or sbyte or short or ushort or int or uint or long or ulong:
                            writer.WriteAttributeString("s", "4");
                            writer.WriteElementString("v", Convert.ToString(val, CultureInfo.InvariantCulture));
                            break;
                        case float f when !float.IsNaN(f) && !float.IsInfinity(f):
                            writer.WriteAttributeString("s", "5");
                            writer.WriteElementString("v", f.ToString("G9", CultureInfo.InvariantCulture));
                            break;
                        case double d when !double.IsNaN(d) && !double.IsInfinity(d):
                            writer.WriteAttributeString("s", "5");
                            writer.WriteElementString("v", d.ToString("G17", CultureInfo.InvariantCulture));
                            break;
                        case decimal m:
                            writer.WriteAttributeString("s", "5");
                            writer.WriteElementString("v", m.ToString(CultureInfo.InvariantCulture));
                            break;
                        case DateTime dt:
                            bool hasTime = dt.TimeOfDay != TimeSpan.Zero;
                            writer.WriteAttributeString("s", hasTime ? "3" : "2");
                            writer.WriteElementString("v", dt.ToOADate().ToString("G17", CultureInfo.InvariantCulture));
                            break;
                        case DateTimeOffset dto:
                            bool hasDtoTime = dto.TimeOfDay != TimeSpan.Zero;
                            writer.WriteAttributeString("s", hasDtoTime ? "3" : "2");
                            writer.WriteElementString("v", dto.DateTime.ToOADate().ToString("G17", CultureInfo.InvariantCulture));
                            break;
                        default:
                            string text = Convert.ToString(val, CultureInfo.InvariantCulture) ?? string.Empty;
                            if (_options.PreventFormulaInjection && IsFormulaInjectionTrigger(text))
                            {
                                text = "'" + text;
                            }
                            text = SanitizeXmlText(text);
                            writer.WriteAttributeString("t", "inlineStr");
                            writer.WriteStartElement("is");
                            writer.WriteStartElement("t");
                            if (text.Length > 0 && (char.IsWhiteSpace(text[0]) || char.IsWhiteSpace(text[text.Length - 1])))
                            {
                                writer.WriteAttributeString("xml", "space", null, "preserve");
                            }
                            writer.WriteString(text);
                            writer.WriteEndElement(); // t
                            writer.WriteEndElement(); // is
                            break;
                    }

                    writer.WriteEndElement(); // c
                }
            }

            writer.WriteEndElement(); // row
        }

        private void WriteContentTypes()
        {
            var entry = _archive.CreateEntry("[Content_Types].xml", _options.CompressionLevel);
            using var stream = entry.Open();
            using var writer = XmlWriter.Create(stream, XmlSettings);
            writer.WriteStartDocument(standalone: true);
            writer.WriteStartElement("Types", ContentTypesNs);

            WriteDefault("rels", "application/vnd.openxmlformats-package.relationships+xml");
            WriteDefault("xml", "application/xml");
            WriteOverride("/xl/workbook.xml", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml");
            WriteOverride("/xl/styles.xml", "application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml");
            foreach (var sheet in _sheets)
            {
                WriteOverride($"/xl/{sheet.Target}", "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml");
            }

            writer.WriteEndElement();
            writer.WriteEndDocument();

            void WriteDefault(string ext, string contentType)
            {
                writer.WriteStartElement("Default");
                writer.WriteAttributeString("Extension", ext);
                writer.WriteAttributeString("ContentType", contentType);
                writer.WriteEndElement();
            }

            void WriteOverride(string partName, string contentType)
            {
                writer.WriteStartElement("Override");
                writer.WriteAttributeString("PartName", partName);
                writer.WriteAttributeString("ContentType", contentType);
                writer.WriteEndElement();
            }
        }

        private void WriteRootRels()
        {
            var entry = _archive.CreateEntry("_rels/.rels", _options.CompressionLevel);
            using var stream = entry.Open();
            using var writer = XmlWriter.Create(stream, XmlSettings);
            writer.WriteStartDocument(standalone: true);
            writer.WriteStartElement("Relationships", PackageRelNs);
            writer.WriteStartElement("Relationship");
            writer.WriteAttributeString("Id", "rId1");
            writer.WriteAttributeString("Type", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument");
            writer.WriteAttributeString("Target", "xl/workbook.xml");
            writer.WriteEndElement();
            writer.WriteEndElement();
            writer.WriteEndDocument();
        }

        private void WriteWorkbookXml()
        {
            var entry = _archive.CreateEntry("xl/workbook.xml", _options.CompressionLevel);
            using var stream = entry.Open();
            using var writer = XmlWriter.Create(stream, XmlSettings);
            writer.WriteStartDocument(standalone: true);
            writer.WriteStartElement("workbook", MainNs);
            writer.WriteAttributeString("xmlns", "r", null, RelNs);
            writer.WriteStartElement("sheets");
            for (int i = 0; i < _sheets.Count; i++)
            {
                var s = _sheets[i];
                writer.WriteStartElement("sheet");
                writer.WriteAttributeString("name", s.Name);
                writer.WriteAttributeString("sheetId", s.SheetId.ToString(CultureInfo.InvariantCulture));
                writer.WriteAttributeString("id", RelNs, $"rId{i + 1}");
                writer.WriteEndElement();
            }
            writer.WriteEndElement(); // sheets
            writer.WriteEndElement(); // workbook
            writer.WriteEndDocument();
        }

        private void WriteWorkbookRels()
        {
            var entry = _archive.CreateEntry("xl/_rels/workbook.xml.rels", _options.CompressionLevel);
            using var stream = entry.Open();
            using var writer = XmlWriter.Create(stream, XmlSettings);
            writer.WriteStartDocument(standalone: true);
            writer.WriteStartElement("Relationships", PackageRelNs);
            for (int i = 0; i < _sheets.Count; i++)
            {
                writer.WriteStartElement("Relationship");
                writer.WriteAttributeString("Id", $"rId{i + 1}");
                writer.WriteAttributeString("Type", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet");
                writer.WriteAttributeString("Target", _sheets[i].Target);
                writer.WriteEndElement();
            }
            writer.WriteStartElement("Relationship");
            writer.WriteAttributeString("Id", $"rId{_sheets.Count + 1}");
            writer.WriteAttributeString("Type", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles");
            writer.WriteAttributeString("Target", "styles.xml");
            writer.WriteEndElement();
            writer.WriteEndElement();
            writer.WriteEndDocument();
        }

        private void WriteStylesXml()
        {
            const string stylesXml =
                "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
                "<styleSheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">" +
                "<numFmts count=\"2\">" +
                "<numFmt numFmtId=\"164\" formatCode=\"yyyy-mm-dd\"/>" +
                "<numFmt numFmtId=\"165\" formatCode=\"yyyy-mm-dd hh:mm:ss\"/>" +
                "</numFmts>" +
                "<fonts count=\"2\">" +
                "<font><sz val=\"11\"/><name val=\"Calibri\"/></font>" +
                "<font><b/><sz val=\"11\"/><color rgb=\"FF1F2937\"/><name val=\"Calibri\"/></font>" +
                "</fonts>" +
                "<fills count=\"3\">" +
                "<fill><patternFill patternType=\"none\"/></fill>" +
                "<fill><patternFill patternType=\"gray125\"/></fill>" +
                "<fill><patternFill patternType=\"solid\"><fgColor rgb=\"FFE5E7EB\"/><bgColor indexed=\"64\"/></patternFill></fill>" +
                "</fills>" +
                "<borders count=\"2\">" +
                "<border><left/><right/><top/><bottom/><diagonal/></border>" +
                "<border><left/><right/><top/><bottom style=\"thin\"><color rgb=\"FF9CA3AF\"/></bottom><diagonal/></border>" +
                "</borders>" +
                "<cellStyleXfs count=\"1\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\"/></cellStyleXfs>" +
                "<cellXfs count=\"6\">" +
                "<xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\"/>" + // 0: General
                "<xf numFmtId=\"0\" fontId=\"1\" fillId=\"2\" borderId=\"1\" xfId=\"0\" applyFont=\"1\" applyFill=\"1\" applyBorder=\"1\"/>" + // 1: Header
                "<xf numFmtId=\"164\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\" applyNumberFormat=\"1\"/>" + // 2: Date
                "<xf numFmtId=\"165\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\" applyNumberFormat=\"1\"/>" + // 3: DateTime
                "<xf numFmtId=\"3\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\" applyNumberFormat=\"1\"/>" + // 4: Integer #,##0
                "<xf numFmtId=\"4\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\" applyNumberFormat=\"1\"/>" + // 5: Decimal #,##0.00
                "</cellXfs>" +
                "</styleSheet>";

            var entry = _archive.CreateEntry("xl/styles.xml", _options.CompressionLevel);
            using var stream = entry.Open();
            byte[] bytes = Encoding.UTF8.GetBytes(stylesXml);
            stream.Write(bytes, 0, bytes.Length);
        }

        private static bool IsFormulaInjectionTrigger(string text)
        {
            if (string.IsNullOrEmpty(text)) return false;
            char first = text[0];
            return first == '=' || first == '+' || first == '-' || first == '@' || first == '\t' || first == '\r';
        }

        private static string SanitizeXmlText(string input)
        {
            if (string.IsNullOrEmpty(input)) return string.Empty;
            StringBuilder? sb = null;
            for (int i = 0; i < input.Length; i++)
            {
                char ch = input[i];
                bool invalid = ch < 0x20 && ch != '\t' && ch != '\n' && ch != '\r';
                if (invalid)
                {
                    sb ??= new StringBuilder(input.Length).Append(input, 0, i);
                }
                else if (sb != null)
                {
                    sb.Append(ch);
                }
            }
            return sb?.ToString() ?? input;
        }

        private static string SanitizeSheetName(string? name, int index)
        {
            string candidate = string.IsNullOrWhiteSpace(name) ? $"Sheet{index}" : name!.Trim();
            char[] invalid = { '\\', '/', '?', '*', '[', ']', ':' };
            foreach (char ch in invalid)
            {
                candidate = candidate.Replace(ch, '_');
            }
            candidate = candidate.Trim('\'');
            if (candidate.Length == 0) candidate = $"Sheet{index}";
            if (candidate.Length > 31) candidate = candidate.Substring(0, 31);
            return candidate;
        }

        private static string ColumnIndexToLetters(int colIndex)
        {
            if (colIndex < 26)
            {
                return ((char)('A' + colIndex)).ToString();
            }

            var sb = new StringBuilder(4);
            int n = colIndex + 1;
            while (n > 0)
            {
                int rem = (n - 1) % 26;
                sb.Insert(0, (char)('A' + rem));
                n = (n - 1) / 26;
            }
            return sb.ToString();
        }
    }
}
