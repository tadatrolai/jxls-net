using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Text;
using NPOI.SS.UserModel;

namespace Jxls.Npoi.Export
{
    public sealed class JsonExportOptions
    {
        public int HeaderRowIndex { get; set; } = 0;
        public bool EvaluateFormulas { get; set; } = true;
        public string? SheetName { get; set; }
    }

    /// <summary>
    /// Pure-managed Excel-to-JSON exporter that converts worksheet rows into typed JSON objects
    /// preserving numbers, booleans, ISO-8601 dates, and strings.
    /// </summary>
    public static class NpoiJsonExporter
    {
        public static string ExportToString(Stream excelStream, JsonExportOptions? options = null)
        {
            if (excelStream == null) throw new ArgumentNullException(nameof(excelStream));
            using var wb = WorkbookFactory.Create(excelStream);
            return ExportToString(wb, options);
        }

        public static string ExportToString(IWorkbook workbook, JsonExportOptions? options = null)
        {
            if (workbook == null) throw new ArgumentNullException(nameof(workbook));
            options ??= new JsonExportOptions();

            if (options.EvaluateFormulas)
            {
                NpoiHtmlExporter.TryEvaluateAll(workbook);
            }

            ISheet? sheet = !string.IsNullOrEmpty(options.SheetName)
                ? workbook.GetSheet(options.SheetName)
                : (workbook.NumberOfSheets > 0 ? workbook.GetSheetAt(0) : null);

            if (sheet == null || sheet.LastRowNum < options.HeaderRowIndex)
            {
                return "[]";
            }

            var formatter = new DataFormatter(CultureInfo.InvariantCulture);
            IRow? headerRow = sheet.GetRow(options.HeaderRowIndex);
            if (headerRow == null || headerRow.LastCellNum <= 0)
            {
                return "[]";
            }

            int colCount = headerRow.LastCellNum;
            var headers = new string[colCount];
            var usedNames = new HashSet<string>(StringComparer.Ordinal);
            for (int c = 0; c < colCount; c++)
            {
                var cell = headerRow.GetCell(c);
                string name = cell != null ? NpoiHtmlExporter.FormatCellText(cell, formatter).Trim() : string.Empty;
                if (string.IsNullOrEmpty(name)) name = $"Column{c + 1}";
                string unique = name;
                int suffix = 2;
                while (!usedNames.Add(unique))
                {
                    unique = $"{name}_{suffix++}";
                }
                headers[c] = unique;
            }

            var sb = new StringBuilder(2048);
            sb.Append('[');
            bool firstObj = true;
            for (int r = options.HeaderRowIndex + 1; r <= sheet.LastRowNum; r++)
            {
                IRow? row = sheet.GetRow(r);
                if (row == null) continue;

                if (!firstObj) sb.Append(',');
                firstObj = false;
                sb.Append('{');

                for (int c = 0; c < colCount; c++)
                {
                    if (c > 0) sb.Append(',');
                    AppendJsonString(sb, headers[c]);
                    sb.Append(':');
                    AppendJsonCellValue(sb, row.GetCell(c), formatter);
                }
                sb.Append('}');
            }
            sb.Append(']');
            return sb.ToString();
        }

        private static void AppendJsonCellValue(StringBuilder sb, ICell? cell, DataFormatter formatter)
        {
            if (cell == null || cell.CellType == CellType.Blank)
            {
                sb.Append("null");
                return;
            }

            CellType effectiveType = cell.CellType == CellType.Formula ? cell.CachedFormulaResultType : cell.CellType;
            switch (effectiveType)
            {
                case CellType.Boolean:
                    sb.Append(cell.BooleanCellValue ? "true" : "false");
                    break;
                case CellType.Numeric:
                    if (DateUtil.IsCellDateFormatted(cell) && cell.DateCellValue.HasValue)
                    {
                        AppendJsonString(sb, cell.DateCellValue.Value.ToString("O", CultureInfo.InvariantCulture));
                    }
                    else
                    {
                        double num = cell.NumericCellValue;
                        if (double.IsNaN(num) || double.IsInfinity(num)) sb.Append("null");
                        else sb.Append(num.ToString("G17", CultureInfo.InvariantCulture));
                    }
                    break;
                case CellType.String:
                    AppendJsonString(sb, cell.StringCellValue ?? string.Empty);
                    break;
                default:
                    AppendJsonString(sb, formatter.FormatCellValue(cell) ?? string.Empty);
                    break;
            }
        }

        private static void AppendJsonString(StringBuilder sb, string value)
        {
            sb.Append('"');
            for (int i = 0; i < value.Length; i++)
            {
                char ch = value[i];
                switch (ch)
                {
                    case '"': sb.Append("\\\""); break;
                    case '\\': sb.Append("\\\\"); break;
                    case '\b': sb.Append("\\b"); break;
                    case '\f': sb.Append("\\f"); break;
                    case '\n': sb.Append("\\n"); break;
                    case '\r': sb.Append("\\r"); break;
                    case '\t': sb.Append("\\t"); break;
                    default:
                        if (ch < 32) sb.Append("\\u").Append(((int)ch).ToString("x4", CultureInfo.InvariantCulture));
                        else sb.Append(ch);
                        break;
                }
            }
            sb.Append('"');
        }
    }
}
