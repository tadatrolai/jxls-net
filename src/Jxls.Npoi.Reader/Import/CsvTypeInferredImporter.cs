using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using NPOI.SS.UserModel;
using NPOI.XSSF.UserModel;

namespace Jxls.Npoi.Reader.Import
{
    /// <summary>
    /// Configuration options for <see cref="CsvTypeInferredImporter"/>.
    /// </summary>
    public sealed class CsvImportOptions
    {
        /// <summary>
        /// Explicit column delimiter. If null, auto-detects from <c>,</c>, <c>;</c>, <c>\t</c>, and <c>|</c>.
        /// </summary>
        public char? Delimiter { get; set; }

        /// <summary>
        /// Indicates whether the first non-empty record is a header row. Default: <c>true</c>.
        /// </summary>
        public bool HasHeader { get; set; } = true;

        /// <summary>
        /// Worksheet name used when importing into an <see cref="XSSFWorkbook"/>. Default: <c>"Sheet1"</c>.
        /// </summary>
        public string SheetName { get; set; } = "Sheet1";

        /// <summary>
        /// Culture used for numeric/date parsing. Default: <see cref="CultureInfo.InvariantCulture"/>.
        /// </summary>
        public CultureInfo Culture { get; set; } = CultureInfo.InvariantCulture;

        /// <summary>
        /// Automatically infers strongly-typed values (<c>bool</c>, <c>long</c>, <c>decimal</c>, currency, <c>DateTime</c>).
        /// Default: <c>true</c>.
        /// </summary>
        public bool InferTypes { get; set; } = true;

        /// <summary>
        /// Neutralizes CSV/Excel formula injection (CWE-1236) on string cells starting with <c>=</c>, <c>+</c>, <c>-</c>, <c>@</c>,
        /// <c>\t</c>, or <c>\r</c> by prefixing a single quote (<c>'</c>). Valid signed numbers are unaffected. Default: <c>true</c>.
        /// </summary>
        public bool PreventFormulaInjection { get; set; } = true;
    }

    /// <summary>
    /// Strongly-typed parsed CSV/TSV result returned by <see cref="CsvTypeInferredImporter.ReadRows(string, CsvImportOptions?)"/>.
    /// </summary>
    public sealed class CsvImportResult
    {
        public char DetectedDelimiter { get; }
        public IReadOnlyList<string> Headers { get; }
        public IReadOnlyList<IReadOnlyDictionary<string, object?>> Rows { get; }
        public IReadOnlyDictionary<string, Type> InferredColumnTypes { get; }

        public CsvImportResult(
            char detectedDelimiter,
            IReadOnlyList<string> headers,
            IReadOnlyList<IReadOnlyDictionary<string, object?>> rows,
            IReadOnlyDictionary<string, Type> inferredColumnTypes)
        {
            DetectedDelimiter = detectedDelimiter;
            Headers = headers;
            Rows = rows;
            InferredColumnTypes = inferredColumnTypes;
        }
    }

    /// <summary>
    /// Pure-managed RFC-4180 CSV/TSV importer with automatic delimiter detection, strong type inference
    /// (integers, decimals, currency symbols, booleans, ISO/standard dates), CWE-1236 formula-injection protection,
    /// and direct conversion to a typed <see cref="XSSFWorkbook"/> (<c>.xlsx</c>).
    /// </summary>
    public static class CsvTypeInferredImporter
    {
        private static readonly char[] CandidateDelimiters = { ',', ';', '\t', '|' };
        private static readonly char[] CurrencySymbols = { '$', '€', '£', '¥', '₫' };
        private static readonly string[] DateFormats =
        {
            "yyyy-MM-dd",
            "yyyy-MM-ddTHH:mm:ss",
            "yyyy-MM-ddTHH:mm:ssZ",
            "yyyy-MM-ddTHH:mm:ss.fffZ",
            "yyyy-MM-dd HH:mm:ss",
            "yyyy/MM/dd",
            "MM/dd/yyyy",
            "dd/MM/yyyy",
            "M/d/yyyy",
            "d/M/yyyy"
        };

        public static CsvImportResult ReadRows(string csvContent, CsvImportOptions? options = null)
        {
            if (csvContent == null) throw new ArgumentNullException(nameof(csvContent));
            using var reader = new StringReader(csvContent);
            return ReadRows(reader, options);
        }

        public static CsvImportResult ReadRows(Stream csvStream, CsvImportOptions? options = null)
        {
            if (csvStream == null) throw new ArgumentNullException(nameof(csvStream));
            using var reader = new StreamReader(csvStream, Encoding.UTF8, detectEncodingFromByteOrderMarks: true, bufferSize: 4096, leaveOpen: true);
            return ReadRows(reader, options);
        }

        public static CsvImportResult ReadRows(TextReader reader, CsvImportOptions? options = null)
        {
            if (reader == null) throw new ArgumentNullException(nameof(reader));
            options ??= new CsvImportOptions();

            string content = reader.ReadToEnd();
            if (string.IsNullOrWhiteSpace(content))
            {
                return new CsvImportResult(
                    options.Delimiter ?? ',',
                    Array.Empty<string>(),
                    Array.Empty<IReadOnlyDictionary<string, object?>>(),
                    new Dictionary<string, Type>());
            }

            char delimiter = options.Delimiter ?? DetectDelimiter(content);
            var rawRecords = ParseRfc4180(content, delimiter);
            if (rawRecords.Count == 0)
            {
                return new CsvImportResult(
                    delimiter,
                    Array.Empty<string>(),
                    Array.Empty<IReadOnlyDictionary<string, object?>>(),
                    new Dictionary<string, Type>());
            }

            int colCount = rawRecords.Max(r => r.Count);
            string[] headers = new string[colCount];
            int dataStartIndex = 0;

            if (options.HasHeader)
            {
                var used = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                var hdrRecord = rawRecords[0];
                for (int c = 0; c < colCount; c++)
                {
                    string h = c < hdrRecord.Count ? hdrRecord[c].Trim() : string.Empty;
                    if (string.IsNullOrEmpty(h)) h = $"Column{c + 1}";
                    string unique = h;
                    int suffix = 2;
                    while (!used.Add(unique)) unique = $"{h}_{suffix++}";
                    headers[c] = unique;
                }
                dataStartIndex = 1;
            }
            else
            {
                for (int c = 0; c < colCount; c++) headers[c] = $"Column{c + 1}";
            }

            var typedRows = new List<IReadOnlyDictionary<string, object?>>(Math.Max(0, rawRecords.Count - dataStartIndex));
            var colTypes = new Dictionary<string, HashSet<Type>>(StringComparer.Ordinal);
            foreach (var h in headers) colTypes[h] = new HashSet<Type>();

            for (int r = dataStartIndex; r < rawRecords.Count; r++)
            {
                var rec = rawRecords[r];
                var dict = new Dictionary<string, object?>(colCount, StringComparer.Ordinal);
                for (int c = 0; c < colCount; c++)
                {
                    string rawVal = c < rec.Count ? rec[c] : string.Empty;
                    object? parsed = options.InferTypes
                        ? InferValue(rawVal, options.Culture, options.PreventFormulaInjection, out _)
                        : SanitizeString(rawVal, options.PreventFormulaInjection);

                    dict[headers[c]] = parsed;
                    if (parsed != null) colTypes[headers[c]].Add(parsed.GetType());
                }
                typedRows.Add(dict);
            }

            var inferredSummary = new Dictionary<string, Type>(StringComparer.Ordinal);
            foreach (var h in headers)
            {
                var set = colTypes[h];
                if (set.Count == 0) inferredSummary[h] = typeof(string);
                else if (set.Count == 1) inferredSummary[h] = set.First();
                else if (set.All(t => t == typeof(long) || t == typeof(decimal))) inferredSummary[h] = typeof(decimal);
                else inferredSummary[h] = typeof(string);
            }

            return new CsvImportResult(delimiter, headers, typedRows, inferredSummary);
        }

        public static XSSFWorkbook ImportToWorkbook(string csvContent, CsvImportOptions? options = null)
        {
            if (csvContent == null) throw new ArgumentNullException(nameof(csvContent));
            using var reader = new StringReader(csvContent);
            return ImportToWorkbook(reader, options);
        }

        public static XSSFWorkbook ImportToWorkbook(Stream csvStream, CsvImportOptions? options = null)
        {
            if (csvStream == null) throw new ArgumentNullException(nameof(csvStream));
            using var reader = new StreamReader(csvStream, Encoding.UTF8, detectEncodingFromByteOrderMarks: true, bufferSize: 4096, leaveOpen: true);
            return ImportToWorkbook(reader, options);
        }

        public static XSSFWorkbook ImportToWorkbook(TextReader reader, CsvImportOptions? options = null)
        {
            options ??= new CsvImportOptions();
            string content = reader.ReadToEnd();
            var parsed = ReadRows(content, options);

            var wb = new XSSFWorkbook();
            var sheet = wb.CreateSheet(string.IsNullOrWhiteSpace(options.SheetName) ? "Sheet1" : options.SheetName);

            var dataFormat = wb.CreateDataFormat();
            var dateStyle = wb.CreateCellStyle();
            dateStyle.DataFormat = dataFormat.GetFormat("yyyy-mm-dd");

            var headerStyle = wb.CreateCellStyle();
            var headerFont = wb.CreateFont();
            headerFont.IsBold = true;
            headerStyle.SetFont(headerFont);

            int rowOffset = 0;
            if (options.HasHeader && parsed.Headers.Count > 0)
            {
                var hRow = sheet.CreateRow(0);
                for (int c = 0; c < parsed.Headers.Count; c++)
                {
                    var cell = hRow.CreateCell(c);
                    cell.SetCellValue(parsed.Headers[c]);
                    cell.CellStyle = headerStyle;
                }
                rowOffset = 1;
            }

            for (int r = 0; r < parsed.Rows.Count; r++)
            {
                var row = sheet.CreateRow(r + rowOffset);
                var data = parsed.Rows[r];
                for (int c = 0; c < parsed.Headers.Count; c++)
                {
                    var val = data[parsed.Headers[c]];
                    if (val == null) continue;
                    var cell = row.CreateCell(c);

                    switch (val)
                    {
                        case bool b:
                            cell.SetCellValue(b);
                            break;
                        case long l:
                            cell.SetCellValue((double)l);
                            break;
                        case decimal dec:
                            cell.SetCellValue((double)dec);
                            break;
                        case double d:
                            cell.SetCellValue(d);
                            break;
                        case DateTime dt:
                            cell.SetCellValue(dt);
                            cell.CellStyle = dateStyle;
                            break;
                        default:
                            cell.SetCellValue(val.ToString());
                            break;
                    }
                }
            }

            return wb;
        }

        public static byte[] ImportToXlsxBytes(string csvContent, CsvImportOptions? options = null)
        {
            using var wb = ImportToWorkbook(csvContent, options);
            using var ms = new MemoryStream();
            wb.Write(ms, leaveOpen: true);
            return ms.ToArray();
        }

        private static char DetectDelimiter(string content)
        {
            // Sample first up to 5 non-empty lines outside quotes
            var lines = new List<string>();
            using (var sr = new StringReader(content))
            {
                string? line;
                while ((line = sr.ReadLine()) != null && lines.Count < 5)
                {
                    if (!string.IsNullOrWhiteSpace(line)) lines.Add(line);
                }
            }
            if (lines.Count == 0) return ',';

            char best = ',';
            int bestScore = -1;
            foreach (char candidate in CandidateDelimiters)
            {
                var counts = lines.Select(l => CountDelimiterOutsideQuotes(l, candidate)).ToList();
                int first = counts[0];
                if (first <= 0) continue;
                int consistent = counts.Count(c => c == first);
                int score = consistent * 100 + first;
                if (score > bestScore)
                {
                    bestScore = score;
                    best = candidate;
                }
            }

            return best;
        }

        private static int CountDelimiterOutsideQuotes(string line, char delimiter)
        {
            bool inQuotes = false;
            int count = 0;
            for (int i = 0; i < line.Length; i++)
            {
                char ch = line[i];
                if (ch == '"') inQuotes = !inQuotes;
                else if (ch == delimiter && !inQuotes) count++;
            }
            return count;
        }

        private static List<List<string>> ParseRfc4180(string content, char delimiter)
        {
            var records = new List<List<string>>();
            var currentRecord = new List<string>();
            var field = new StringBuilder();
            bool inQuotes = false;

            for (int i = 0; i < content.Length; i++)
            {
                char ch = content[i];
                if (inQuotes)
                {
                    if (ch == '"')
                    {
                        if (i + 1 < content.Length && content[i + 1] == '"')
                        {
                            field.Append('"');
                            i++;
                        }
                        else
                        {
                            inQuotes = false;
                        }
                    }
                    else
                    {
                        field.Append(ch);
                    }
                }
                else
                {
                    if (ch == '"' && field.Length == 0)
                    {
                        inQuotes = true;
                    }
                    else if (ch == delimiter)
                    {
                        currentRecord.Add(field.ToString());
                        field.Clear();
                    }
                    else if (ch == '\r' || ch == '\n')
                    {
                        if (ch == '\r' && i + 1 < content.Length && content[i + 1] == '\n') i++;
                        currentRecord.Add(field.ToString());
                        field.Clear();
                        if (currentRecord.Count > 1 || (currentRecord.Count == 1 && !string.IsNullOrEmpty(currentRecord[0])))
                        {
                            records.Add(currentRecord);
                        }
                        currentRecord = new List<string>();
                    }
                    else
                    {
                        field.Append(ch);
                    }
                }
            }

            if (field.Length > 0 || currentRecord.Count > 0)
            {
                currentRecord.Add(field.ToString());
                if (currentRecord.Count > 1 || (currentRecord.Count == 1 && !string.IsNullOrEmpty(currentRecord[0])))
                {
                    records.Add(currentRecord);
                }
            }

            return records;
        }

        private static object? InferValue(string raw, CultureInfo culture, bool preventFormulaInjection, out bool isCurrency)
        {
            isCurrency = false;
            string trimmed = raw.Trim();
            if (trimmed.Length == 0) return null;

            if (bool.TryParse(trimmed, out bool b)) return b;

            // Integer
            if (long.TryParse(trimmed, NumberStyles.Integer, culture, out long l)) return l;

            // Decimal / numeric (including thousands separators)
            if (decimal.TryParse(trimmed, NumberStyles.Number, culture, out decimal dec)) return dec;

            // Currency-prefixed or suffixed (e.g. "$1,250.50", "€99.95", "100,000₫")
            string strippedCurrency = StripCurrency(trimmed, out bool hadCurrency);
            if (hadCurrency && decimal.TryParse(strippedCurrency, NumberStyles.Number, culture, out decimal curDec))
            {
                isCurrency = true;
                return curDec;
            }

            // ISO / common DateTime formats
            if (DateTime.TryParseExact(trimmed, DateFormats, culture, DateTimeStyles.AssumeUniversal | DateTimeStyles.AdjustToUniversal, out DateTime exactDt))
            {
                return exactDt;
            }

            return SanitizeString(raw, preventFormulaInjection);
        }

        private static string StripCurrency(string s, out bool hadCurrency)
        {
            hadCurrency = false;
            if (s.Length < 2) return s;

            string work = s;
            bool negative = false;
            if (work.StartsWith("(", StringComparison.Ordinal) && work.EndsWith(")", StringComparison.Ordinal))
            {
                negative = true;
                work = work.Substring(1, work.Length - 2).Trim();
            }
            else if (work[0] == '-')
            {
                negative = true;
                work = work.Substring(1).Trim();
            }

            foreach (char sym in CurrencySymbols)
            {
                if (work.Length > 0 && work[0] == sym)
                {
                    hadCurrency = true;
                    work = work.Substring(1).Trim();
                    break;
                }
                if (work.Length > 0 && work[work.Length - 1] == sym)
                {
                    hadCurrency = true;
                    work = work.Substring(0, work.Length - 1).Trim();
                    break;
                }
            }

            if (!hadCurrency) return s;
            return negative ? "-" + work : work;
        }

        private static string SanitizeString(string value, bool preventFormulaInjection)
        {
            if (!preventFormulaInjection || string.IsNullOrEmpty(value)) return value;
            char first = value[0];
            if (first == '=' || first == '+' || first == '-' || first == '@' || first == '\t' || first == '\r')
            {
                return "'" + value;
            }
            return value;
        }
    }
}
