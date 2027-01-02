using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Linq.Expressions;
using System.Reflection;
using System.Text.RegularExpressions;
using Jxls.Transform.Npoi;
using NPOI.SS.UserModel;
using NPOI.SS.Util;

namespace Jxls.Npoi.Reader
{
    /// <summary>
    /// Entry point for reading strongly-typed objects from <c>.xlsx</c>/<c>.xls</c> workbooks
    /// using attribute mapping, fluent column mapping, or automatic schema inference from a JXLS template.
    /// </summary>
    public static class ExcelReader
    {
        /// <summary>
        /// Creates a reader builder for <typeparamref name="T"/> using <see cref="ExcelColumnAttribute"/>,
        /// matching property names in the header row, or fluent <c>.Map(...)</c> overrides.
        /// </summary>
        public static ExcelReaderBuilder<T> For<T>() where T : new()
            => new ExcelReaderBuilder<T>();

        /// <summary>
        /// Inspects a JXLS template workbook, locates the <c>jx:each</c> command and its
        /// <c>${var.Property}</c> placeholders, and automatically configures an <see cref="ExcelReaderBuilder{T}"/>
        /// to reverse-extract filled workbooks back into <typeparamref name="T"/>.
        /// </summary>
        public static ExcelReaderBuilder<T> FromTemplate<T>(
            Stream templateStream,
            string? eachVarName = null,
            string? sheetName = null) where T : new()
        {
            if (templateStream == null) throw new ArgumentNullException(nameof(templateStream));

            var builder = new ExcelReaderBuilder<T>();
            builder.ConfigureFromTemplate(templateStream, eachVarName, sheetName);
            return builder;
        }

        /// <summary>
        /// Inspects a JXLS template file on disk and configures an <see cref="ExcelReaderBuilder{T}"/>
        /// to reverse-extract filled workbooks back into <typeparamref name="T"/>.
        /// </summary>
        public static ExcelReaderBuilder<T> FromTemplateFile<T>(
            string templatePath,
            string? eachVarName = null,
            string? sheetName = null) where T : new()
        {
            if (string.IsNullOrWhiteSpace(templatePath))
                throw new ArgumentException("Template path must not be null or empty.", nameof(templatePath));

            using var fs = File.OpenRead(templatePath);
            return FromTemplate<T>(fs, eachVarName, sheetName);
        }
    }

    /// <summary>
    /// Fluent builder that extracts strongly-typed records and detailed per-cell validation errors from Excel.
    /// </summary>
    public sealed class ExcelReaderBuilder<T> where T : new()
    {
        private static readonly Regex EachCommandRegex = new(
            @"jx:each\s*\(([^)]*)\)",
            RegexOptions.Compiled | RegexOptions.Singleline);

        private static readonly Regex AttrRegex = new(
            @"(\w+)\s*=\s*([""'])(.*?)\2",
            RegexOptions.Compiled | RegexOptions.Singleline);

        private static readonly Regex ExprRegex = new(
            @"\$\{\s*([A-Za-z_][A-Za-z0-9_\.]*)\s*\}",
            RegexOptions.Compiled);

        private static readonly Regex ColLettersRegex = new(@"^[A-Za-z]{1,3}$", RegexOptions.Compiled);

        private sealed class ColumnMapping
        {
            public PropertyInfo Property { get; }
            public int? ColumnIndex { get; set; }
            public string? HeaderName { get; set; }
            public bool Required { get; set; }
            public string? DateFormat { get; set; }
            public bool Trim { get; set; } = true;
            public Func<object?, bool>? Validator { get; set; }
            public string? ValidationMessage { get; set; }

            public ColumnMapping(PropertyInfo property)
            {
                Property = property;
            }
        }

        private readonly List<ColumnMapping> _explicitMappings = new();
        private string? _sheetName;
        private int _sheetIndex;
        private int _headerRowIndex = 0; // 0-based
        private int? _dataStartRowIndex; // 0-based
        private bool _hasHeaderRow = true;
        private bool _stopOnEmptyRow = true;
        private bool _templateInferred;
        private string? _password;
        private string? _footerStopMarker;
        private int? _footerStopColIndex;
        private Func<IRow, bool>? _ignoreRowPredicate;

        /// <summary>Selects the worksheet to read by name.</summary>
        public ExcelReaderBuilder<T> Sheet(string sheetName)
        {
            _sheetName = sheetName ?? throw new ArgumentNullException(nameof(sheetName));
            return this;
        }

        /// <summary>Selects the worksheet to read by 0-based index.</summary>
        public ExcelReaderBuilder<T> Sheet(int sheetIndex)
        {
            if (sheetIndex < 0) throw new ArgumentOutOfRangeException(nameof(sheetIndex));
            _sheetIndex = sheetIndex;
            _sheetName = null;
            return this;
        }

        /// <summary>Sets the 1-based Excel row number containing column headers (default: 1).</summary>
        public ExcelReaderBuilder<T> HeaderRow(int oneBasedRowNumber)
        {
            if (oneBasedRowNumber < 1) throw new ArgumentOutOfRangeException(nameof(oneBasedRowNumber));
            _headerRowIndex = oneBasedRowNumber - 1;
            _hasHeaderRow = true;
            return this;
        }

        /// <summary>Sets the 1-based Excel row number where data rows begin.</summary>
        public ExcelReaderBuilder<T> StartRow(int oneBasedRowNumber)
        {
            if (oneBasedRowNumber < 1) throw new ArgumentOutOfRangeException(nameof(oneBasedRowNumber));
            _dataStartRowIndex = oneBasedRowNumber - 1;
            return this;
        }

        /// <summary>Controls whether reading stops at the first completely empty row (default: <c>true</c>).</summary>
        public ExcelReaderBuilder<T> StopOnEmptyRow(bool stop = true)
        {
            _stopOnEmptyRow = stop;
            return this;
        }

        /// <summary>Provides a password for decrypting password-protected <c>.xlsx</c> input workbooks.</summary>
        public ExcelReaderBuilder<T> WithPassword(string password)
        {
            _password = password;
            return this;
        }

        /// <summary>Skips rows matching the supplied predicate (e.g., sub-header or footer rows).</summary>
        public ExcelReaderBuilder<T> IgnoreRowWhen(Func<IRow, bool> predicate)
        {
            _ignoreRowPredicate = predicate;
            return this;
        }

        /// <summary>
        /// Explicitly maps a property to either a header name or an Excel column letter (e.g. <c>"B"</c>),
        /// with optional required check and custom validator.
        /// </summary>
        public ExcelReaderBuilder<T> Map<TProp>(
            Expression<Func<T, TProp>> propertyExpression,
            string columnLetterOrHeader,
            bool required = false,
            Func<TProp, bool>? validator = null,
            string? validationMessage = null,
            string? dateFormat = null)
        {
            var prop = ExtractProperty(propertyExpression);
            var mapping = new ColumnMapping(prop)
            {
                Required = required,
                DateFormat = dateFormat,
                ValidationMessage = validationMessage
            };

            if (validator != null)
            {
                mapping.Validator = v => v is TProp typed && validator(typed);
            }

            if (ColLettersRegex.IsMatch(columnLetterOrHeader.Trim()) && !_hasHeaderRow)
            {
                mapping.ColumnIndex = CellReference.ConvertColStringToIndex(columnLetterOrHeader.Trim());
            }
            else
            {
                mapping.HeaderName = columnLetterOrHeader.Trim();
            }

            _explicitMappings.Add(mapping);
            return this;
        }

        /// <summary>
        /// Explicitly maps a property to a 0-based column index (e.g. <c>0</c> = column A).
        /// </summary>
        public ExcelReaderBuilder<T> MapColumn<TProp>(
            Expression<Func<T, TProp>> propertyExpression,
            int zeroBasedColumnIndex,
            bool required = false,
            Func<TProp, bool>? validator = null,
            string? validationMessage = null,
            string? dateFormat = null)
        {
            if (zeroBasedColumnIndex < 0) throw new ArgumentOutOfRangeException(nameof(zeroBasedColumnIndex));
            var prop = ExtractProperty(propertyExpression);
            var mapping = new ColumnMapping(prop)
            {
                ColumnIndex = zeroBasedColumnIndex,
                Required = required,
                DateFormat = dateFormat,
                ValidationMessage = validationMessage
            };

            if (validator != null)
            {
                mapping.Validator = v => v is TProp typed && validator(typed);
            }

            _explicitMappings.Add(mapping);
            return this;
        }

        /// <summary>Reads and validates records from a file path.</summary>
        public ExcelReadResult<T> ReadFile(string filePath)
        {
            if (string.IsNullOrWhiteSpace(filePath))
                throw new ArgumentException("File path must not be null or empty.", nameof(filePath));

            using var fs = File.OpenRead(filePath);
            return Read(fs);
        }

        /// <summary>Reads and validates records from an Excel stream (<c>.xlsx</c> or <c>.xls</c>).</summary>
        public ExcelReadResult<T> Read(Stream excelStream)
        {
            if (excelStream == null) throw new ArgumentNullException(nameof(excelStream));

            using var wb = OpenWorkbook(excelStream, _password);
            var sheet = !string.IsNullOrEmpty(_sheetName)
                ? wb.GetSheet(_sheetName)
                : wb.GetSheetAt(_sheetIndex);

            if (sheet == null)
            {
                var missing = !string.IsNullOrEmpty(_sheetName) ? _sheetName! : $"index {_sheetIndex}";
                return new ExcelReadResult<T>(
                    Array.Empty<T>(),
                    new[] { new ExcelReadError(missing, 0, string.Empty, string.Empty, null, $"Worksheet '{missing}' was not found.") },
                    0);
            }

            var mappings = ResolveMappings(sheet);
            int startRow = _dataStartRowIndex ?? (_hasHeaderRow ? _headerRowIndex + 1 : 0);

            var data = new List<T>();
            var errors = new List<ExcelReadError>();
            int rowsProcessed = 0;

            for (int r = startRow; r <= sheet.LastRowNum; r++)
            {
                var row = sheet.GetRow(r);
                if (row == null || IsRowEmpty(row, mappings))
                {
                    if (_stopOnEmptyRow) break;
                    continue;
                }

                if (_ignoreRowPredicate != null && _ignoreRowPredicate(row))
                {
                    continue;
                }

                // If template-inferred and a footer marker was detected below jx:each (e.g., "Total"), stop before footer.
                if (_templateInferred && IsFooterRow(row))
                {
                    break;
                }

                rowsProcessed++;
                var item = new T();
                bool rowHasError = false;

                foreach (var map in mappings)
                {
                    if (!map.ColumnIndex.HasValue) continue;

                    int colIdx = map.ColumnIndex.Value;
                    string colLetter = CellReference.ConvertNumToColString(colIdx);
                    var cell = row.GetCell(colIdx);

                    if (!TryReadCellValue(cell, map, out object? converted, out string? rawValue, out string? errorMsg))
                    {
                        rowHasError = true;
                        errors.Add(new ExcelReadError(
                            sheet.SheetName,
                            r + 1,
                            colLetter,
                            map.Property.Name,
                            rawValue,
                            errorMsg ?? "Invalid cell value."));
                        continue;
                    }

                    if (map.Validator != null && !map.Validator(converted))
                    {
                        rowHasError = true;
                        errors.Add(new ExcelReadError(
                            sheet.SheetName,
                            r + 1,
                            colLetter,
                            map.Property.Name,
                            rawValue,
                            map.ValidationMessage ?? $"Validation failed for '{map.Property.Name}'."));
                        continue;
                    }

                    if (converted != null || IsNullableOrReference(map.Property.PropertyType))
                    {
                        map.Property.SetValue(item, converted);
                    }
                }

                if (!rowHasError)
                {
                    data.Add(item);
                }
            }

            return new ExcelReadResult<T>(data, errors, rowsProcessed);
        }

        internal void ConfigureFromTemplate(Stream templateStream, string? eachVarName, string? targetSheetName)
        {
            using var wb = OpenWorkbook(templateStream, _password);
            var propsByName = typeof(T)
                .GetProperties(BindingFlags.Public | BindingFlags.Instance)
                .Where(p => p.CanWrite)
                .ToDictionary(p => p.Name, StringComparer.OrdinalIgnoreCase);

            for (int s = 0; s < wb.NumberOfSheets; s++)
            {
                var sheet = wb.GetSheetAt(s);
                if (!string.IsNullOrEmpty(targetSheetName) &&
                    !string.Equals(sheet.SheetName, targetSheetName, StringComparison.OrdinalIgnoreCase))
                {
                    continue;
                }

                for (int r = sheet.FirstRowNum; r <= sheet.LastRowNum; r++)
                {
                    var row = sheet.GetRow(r);
                    if (row == null) continue;

                    for (int c = row.FirstCellNum; c >= 0 && c < row.LastCellNum; c++)
                    {
                        var cell = row.GetCell(c);
                        var commentText = cell?.CellComment?.String?.String;
                        if (string.IsNullOrEmpty(commentText)) continue;

                        var eachMatch = EachCommandRegex.Match(commentText!);
                        if (!eachMatch.Success) continue;

                        var attrs = ParseAttributes(eachMatch.Groups[1].Value);
                        attrs.TryGetValue("var", out string? varName);
                        if (!string.IsNullOrEmpty(eachVarName) &&
                            !string.Equals(varName, eachVarName, StringComparison.Ordinal))
                        {
                            continue;
                        }

                        int endCol = row.LastCellNum - 1;
                        int endRow = r;
                        if (attrs.TryGetValue("lastCell", out string? lastCellRef) && !string.IsNullOrWhiteSpace(lastCellRef))
                        {
                            var cr = new CellReference(lastCellRef);
                            endCol = Math.Max(endCol, cr.Col);
                            endRow = Math.Max(endRow, cr.Row);
                        }

                        _sheetName = sheet.SheetName;
                        _dataStartRowIndex = r;
                        _hasHeaderRow = false;
                        _templateInferred = true;

                        // Scan template row(s) inside jx:each for ${var.Property} or ${Property}
                        var mappedProps = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                        for (int rr = r; rr <= endRow; rr++)
                        {
                            var tRow = sheet.GetRow(rr);
                            if (tRow == null) continue;

                            for (int cc = c; cc <= endCol; cc++)
                            {
                                var tCell = tRow.GetCell(cc);
                                if (tCell == null || tCell.CellType != CellType.String) continue;

                                var text = tCell.StringCellValue?.Trim();
                                if (string.IsNullOrEmpty(text)) continue;

                                var exprMatch = ExprRegex.Match(text!);
                                if (!exprMatch.Success) continue;

                                string expr = exprMatch.Groups[1].Value;
                                string propName = expr;
                                if (!string.IsNullOrEmpty(varName) &&
                                    expr.StartsWith(varName + ".", StringComparison.Ordinal))
                                {
                                    propName = expr.Substring(varName!.Length + 1);
                                }
                                else if (expr.Contains("."))
                                {
                                    propName = expr.Substring(expr.LastIndexOf('.') + 1);
                                }

                                if (propsByName.TryGetValue(propName, out var prop) && mappedProps.Add(prop.Name))
                                {
                                    var attr = prop.GetCustomAttribute<ExcelColumnAttribute>();
                                    _explicitMappings.Add(new ColumnMapping(prop)
                                    {
                                        ColumnIndex = cc,
                                        Required = attr?.Required ?? false,
                                        DateFormat = attr?.DateFormat,
                                        Trim = attr?.Trim ?? true
                                    });
                                }
                            }
                        }

                        // Detect static footer label immediately below jx:each (e.g. "Total" row)
                        var belowRow = sheet.GetRow(endRow + 1);
                        if (belowRow != null)
                        {
                            for (int cc = c; cc <= endCol; cc++)
                            {
                                var fCell = belowRow.GetCell(cc);
                                if (fCell == null) continue;
                                if (fCell.CellType == CellType.String)
                                {
                                    var txt = fCell.StringCellValue?.Trim();
                                    if (!string.IsNullOrEmpty(txt) && !txt!.Contains("${"))
                                    {
                                        _footerStopColIndex = cc;
                                        _footerStopMarker = txt;
                                        break;
                                    }
                                }
                            }
                        }

                        return;
                    }
                }
            }

            throw new InvalidOperationException(
                "Could not find a jx:each command in the supplied template workbook" +
                (string.IsNullOrEmpty(eachVarName) ? "." : $" matching var='{eachVarName}'."));
        }

        private bool IsFooterRow(IRow row)
        {
            if (!_footerStopColIndex.HasValue || string.IsNullOrEmpty(_footerStopMarker))
                return false;

            var cell = row.GetCell(_footerStopColIndex.Value);
            if (cell == null || cell.CellType != CellType.String) return false;
            return string.Equals(cell.StringCellValue?.Trim(), _footerStopMarker, StringComparison.OrdinalIgnoreCase);
        }

        private List<ColumnMapping> ResolveMappings(ISheet sheet)
        {
            var headerMap = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
            if (_hasHeaderRow)
            {
                var headerRow = sheet.GetRow(_headerRowIndex);
                if (headerRow != null)
                {
                    for (int c = headerRow.FirstCellNum; c >= 0 && c < headerRow.LastCellNum; c++)
                    {
                        var cell = headerRow.GetCell(c);
                        var text = GetRawString(cell)?.Trim();
                        if (!string.IsNullOrEmpty(text) && !headerMap.ContainsKey(text!))
                        {
                            headerMap[text!] = c;
                        }
                    }
                }
            }

            var resolved = new List<ColumnMapping>();
            var explicitByProp = _explicitMappings.ToDictionary(m => m.Property.Name, StringComparer.OrdinalIgnoreCase);

            foreach (var map in _explicitMappings)
            {
                if (!map.ColumnIndex.HasValue && !string.IsNullOrEmpty(map.HeaderName))
                {
                    if (headerMap.TryGetValue(map.HeaderName!, out int idx))
                    {
                        map.ColumnIndex = idx;
                    }
                    else if (ColLettersRegex.IsMatch(map.HeaderName!))
                    {
                        map.ColumnIndex = CellReference.ConvertColStringToIndex(map.HeaderName!);
                    }
                }
                resolved.Add(map);
            }

            if (_templateInferred)
            {
                return resolved;
            }

            // Auto-discover remaining writable properties via [ExcelColumn] or matching header name
            foreach (var prop in typeof(T).GetProperties(BindingFlags.Public | BindingFlags.Instance))
            {
                if (!prop.CanWrite || explicitByProp.ContainsKey(prop.Name)) continue;

                var attr = prop.GetCustomAttribute<ExcelColumnAttribute>();
                int? colIndex = null;

                if (attr != null)
                {
                    if (attr.ColumnIndex >= 0)
                    {
                        colIndex = attr.ColumnIndex;
                    }
                    else if (!string.IsNullOrWhiteSpace(attr.ColumnLetter))
                    {
                        colIndex = CellReference.ConvertColStringToIndex(attr.ColumnLetter!.Trim());
                    }
                    else if (!string.IsNullOrWhiteSpace(attr.HeaderName) &&
                             headerMap.TryGetValue(attr.HeaderName!.Trim(), out int idx))
                    {
                        colIndex = idx;
                    }
                }
                else if (headerMap.TryGetValue(prop.Name, out int idx))
                {
                    colIndex = idx;
                }

                if (colIndex.HasValue)
                {
                    resolved.Add(new ColumnMapping(prop)
                    {
                        ColumnIndex = colIndex,
                        HeaderName = attr?.HeaderName ?? prop.Name,
                        Required = attr?.Required ?? false,
                        DateFormat = attr?.DateFormat,
                        Trim = attr?.Trim ?? true
                    });
                }
            }

            return resolved;
        }

        private static bool TryReadCellValue(
            ICell? cell,
            ColumnMapping map,
            out object? value,
            out string? rawValue,
            out string? errorMessage)
        {
            value = null;
            rawValue = GetRawString(cell);
            errorMessage = null;

            bool isBlank = cell == null ||
                           cell.CellType == CellType.Blank ||
                           (cell.CellType == CellType.String && string.IsNullOrWhiteSpace(cell.StringCellValue));

            if (isBlank)
            {
                if (map.Required)
                {
                    errorMessage = $"Required column '{map.Property.Name}' is empty.";
                    return false;
                }

                value = GetDefaultValue(map.Property.PropertyType);
                return true;
            }

            var targetType = Nullable.GetUnderlyingType(map.Property.PropertyType) ?? map.Property.PropertyType;
            var effectiveType = cell!.CellType == CellType.Formula ? cell.CachedFormulaResultType : cell.CellType;

            try
            {
                if (targetType == typeof(string))
                {
                    string s = rawValue ?? string.Empty;
                    value = map.Trim ? s.Trim() : s;
                    return true;
                }

                if (targetType == typeof(DateTime) || targetType == typeof(DateTimeOffset))
                {
                    DateTime dt;
                    if (effectiveType == CellType.Numeric && DateUtil.IsCellDateFormatted(cell))
                    {
                        dt = cell.DateCellValue ?? throw new FormatException("Empty date cell.");
                    }
                    else if (effectiveType == CellType.Numeric)
                    {
                        dt = DateUtil.GetJavaDate(cell.NumericCellValue);
                    }
                    else
                    {
                        string s = (rawValue ?? string.Empty).Trim();
                        if (!string.IsNullOrEmpty(map.DateFormat))
                        {
                            dt = DateTime.ParseExact(s, map.DateFormat!, CultureInfo.InvariantCulture);
                        }
                        else if (!DateTime.TryParse(s, CultureInfo.InvariantCulture, DateTimeStyles.None, out dt) &&
                                 !DateTime.TryParse(s, CultureInfo.CurrentCulture, DateTimeStyles.None, out dt))
                        {
                            errorMessage = $"Cannot convert '{rawValue}' to DateTime.";
                            return false;
                        }
                    }

                    value = targetType == typeof(DateTimeOffset) ? (object)new DateTimeOffset(dt) : dt;
                    return true;
                }

                if (targetType == typeof(bool))
                {
                    if (effectiveType == CellType.Boolean)
                    {
                        value = cell.BooleanCellValue;
                        return true;
                    }
                    if (effectiveType == CellType.Numeric)
                    {
                        value = Math.Abs(cell.NumericCellValue) > double.Epsilon;
                        return true;
                    }
                    string s = (rawValue ?? string.Empty).Trim().ToLowerInvariant();
                    if (s is "true" or "1" or "yes" or "y") { value = true; return true; }
                    if (s is "false" or "0" or "no" or "n") { value = false; return true; }
                    errorMessage = $"Cannot convert '{rawValue}' to Boolean.";
                    return false;
                }

                if (targetType == typeof(Guid))
                {
                    if (Guid.TryParse((rawValue ?? string.Empty).Trim(), out var guid))
                    {
                        value = guid;
                        return true;
                    }
                    errorMessage = $"Cannot convert '{rawValue}' to Guid.";
                    return false;
                }

                if (targetType.IsEnum)
                {
                    string s = (rawValue ?? string.Empty).Trim();
                    try
                    {
                        value = Enum.Parse(targetType, s, ignoreCase: true);
                        return true;
                    }
                    catch
                    {
                        errorMessage = $"Cannot convert '{rawValue}' to enum {targetType.Name}.";
                        return false;
                    }
                }

                // Numeric types
                if (effectiveType == CellType.Numeric)
                {
                    double num = cell.NumericCellValue;
                    value = ConvertNumber(num, targetType);
                    return true;
                }

                string numStr = (rawValue ?? string.Empty).Trim();
                if (targetType == typeof(decimal) &&
                    decimal.TryParse(numStr, NumberStyles.Any, CultureInfo.InvariantCulture, out var decVal))
                {
                    value = decVal;
                    return true;
                }
                if (targetType == typeof(double) &&
                    double.TryParse(numStr, NumberStyles.Any, CultureInfo.InvariantCulture, out var dblVal))
                {
                    value = dblVal;
                    return true;
                }
                if (targetType == typeof(float) &&
                    float.TryParse(numStr, NumberStyles.Any, CultureInfo.InvariantCulture, out var fltVal))
                {
                    value = fltVal;
                    return true;
                }
                if (targetType == typeof(int) &&
                    int.TryParse(numStr, NumberStyles.Integer, CultureInfo.InvariantCulture, out var intVal))
                {
                    value = intVal;
                    return true;
                }
                if (targetType == typeof(long) &&
                    long.TryParse(numStr, NumberStyles.Integer, CultureInfo.InvariantCulture, out var lngVal))
                {
                    value = lngVal;
                    return true;
                }
                if (targetType == typeof(short) &&
                    short.TryParse(numStr, NumberStyles.Integer, CultureInfo.InvariantCulture, out var shtVal))
                {
                    value = shtVal;
                    return true;
                }
                if (targetType == typeof(byte) &&
                    byte.TryParse(numStr, NumberStyles.Integer, CultureInfo.InvariantCulture, out var bytVal))
                {
                    value = bytVal;
                    return true;
                }

                errorMessage = $"Cannot convert '{rawValue}' to {targetType.Name}.";
                return false;
            }
            catch (Exception ex)
            {
                errorMessage = $"Cannot convert '{rawValue}' to {targetType.Name}: {ex.Message}";
                return false;
            }
        }

        private static object ConvertNumber(double num, Type targetType)
        {
            if (targetType == typeof(int)) return Convert.ToInt32(Math.Round(num));
            if (targetType == typeof(long)) return Convert.ToInt64(Math.Round(num));
            if (targetType == typeof(short)) return Convert.ToInt16(Math.Round(num));
            if (targetType == typeof(byte)) return Convert.ToByte(Math.Round(num));
            if (targetType == typeof(decimal)) return Convert.ToDecimal(num);
            if (targetType == typeof(double)) return num;
            if (targetType == typeof(float)) return Convert.ToSingle(num);
            return Convert.ChangeType(num, targetType, CultureInfo.InvariantCulture);
        }

        private static string? GetRawString(ICell? cell)
        {
            if (cell == null) return null;
            var effective = cell.CellType == CellType.Formula ? cell.CachedFormulaResultType : cell.CellType;
            return effective switch
            {
                CellType.String => cell.StringCellValue,
                CellType.Numeric => DateUtil.IsCellDateFormatted(cell)
                    ? cell.DateCellValue?.ToString("O", CultureInfo.InvariantCulture)
                    : cell.NumericCellValue.ToString(CultureInfo.InvariantCulture),
                CellType.Boolean => cell.BooleanCellValue ? "true" : "false",
                CellType.Blank => null,
                _ => cell.ToString()
            };
        }

        private static bool IsRowEmpty(IRow row, List<ColumnMapping> mappings)
        {
            if (mappings.Count > 0)
            {
                foreach (var m in mappings)
                {
                    if (!m.ColumnIndex.HasValue) continue;
                    var cell = row.GetCell(m.ColumnIndex.Value);
                    if (cell != null && cell.CellType != CellType.Blank)
                    {
                        if (cell.CellType != CellType.String || !string.IsNullOrWhiteSpace(cell.StringCellValue))
                            return false;
                    }
                }
                return true;
            }

            for (int c = row.FirstCellNum; c >= 0 && c < row.LastCellNum; c++)
            {
                var cell = row.GetCell(c);
                if (cell != null && cell.CellType != CellType.Blank)
                {
                    if (cell.CellType != CellType.String || !string.IsNullOrWhiteSpace(cell.StringCellValue))
                        return false;
                }
            }
            return true;
        }

        private static IWorkbook OpenWorkbook(Stream stream, string? password)
        {
            if (stream.CanSeek) stream.Position = 0;

            // Copy to non-closing buffer so caller's stream is not disposed by NPOI
            using var copy = new MemoryStream();
            stream.CopyTo(copy);
            copy.Position = 0;
            return WorkbookEncryptionHelper.OpenWorkbook(copy, password);
        }

        private static Dictionary<string, string> ParseAttributes(string attrText)
        {
            var dict = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            foreach (Match m in AttrRegex.Matches(attrText))
            {
                dict[m.Groups[1].Value] = m.Groups[3].Value;
            }
            return dict;
        }

        private static PropertyInfo ExtractProperty<TProp>(Expression<Func<T, TProp>> expr)
        {
            if (expr.Body is MemberExpression me && me.Member is PropertyInfo pi)
                return pi;
            if (expr.Body is UnaryExpression ue && ue.Operand is MemberExpression ume && ume.Member is PropertyInfo upi)
                return upi;
            throw new ArgumentException("Expression must select a writable property.", nameof(expr));
        }

        private static bool IsNullableOrReference(Type type)
            => !type.IsValueType || Nullable.GetUnderlyingType(type) != null;

        private static object? GetDefaultValue(Type type)
            => type.IsValueType ? Activator.CreateInstance(type) : null;
    }
}
