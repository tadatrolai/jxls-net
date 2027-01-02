using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Text;
using NPOI.SS.UserModel;

namespace Jxls.Npoi.Export
{
    /// <summary>
    /// Configuration options for <see cref="NpoiNdjsonExporter"/>.
    /// </summary>
    public sealed class NdjsonExportOptions
    {
        public int HeaderRowIndex { get; set; } = 0;
        public bool EvaluateFormulas { get; set; } = true;
        public string? SheetName { get; set; }
        public bool IncludeSheetNameProperty { get; set; } = false;
    }

    /// <summary>
    /// Pure-managed Excel-to-NDJSON (<c>.jsonl</c>) exporter that streams one typed JSON object per line
    /// for BigQuery, DuckDB, Snowflake, Spark, and LLM fine-tuning/RAG pipelines.
    /// </summary>
    public static class NpoiNdjsonExporter
    {
        public static string ExportToString(Stream excelStream, NdjsonExportOptions? options = null)
        {
            if (excelStream == null) throw new ArgumentNullException(nameof(excelStream));
            using var wb = WorkbookFactory.Create(excelStream);
            return ExportToString(wb, options);
        }

        public static string ExportToString(IWorkbook workbook, NdjsonExportOptions? options = null)
        {
            using var sw = new StringWriter(CultureInfo.InvariantCulture);
            Export(workbook, sw, options);
            return sw.ToString();
        }

        public static void Export(Stream excelStream, TextWriter writer, NdjsonExportOptions? options = null)
        {
            if (excelStream == null) throw new ArgumentNullException(nameof(excelStream));
            using var wb = WorkbookFactory.Create(excelStream);
            Export(wb, writer, options);
        }

        public static void Export(IWorkbook workbook, TextWriter writer, NdjsonExportOptions? options = null)
        {
            if (workbook == null) throw new ArgumentNullException(nameof(workbook));
            if (writer == null) throw new ArgumentNullException(nameof(writer));
            options ??= new NdjsonExportOptions();

            if (options.EvaluateFormulas)
            {
                NpoiHtmlExporter.TryEvaluateAll(workbook);
            }

            ISheet? sheet = !string.IsNullOrEmpty(options.SheetName)
                ? workbook.GetSheet(options.SheetName)
                : (workbook.NumberOfSheets > 0 ? workbook.GetSheetAt(0) : null);

            if (sheet == null || sheet.LastRowNum < options.HeaderRowIndex) return;

            var headerRow = sheet.GetRow(options.HeaderRowIndex);
            if (headerRow == null || headerRow.LastCellNum <= 0) return;

            var formatter = new DataFormatter(CultureInfo.InvariantCulture);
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

            var lineSb = new StringBuilder(512);
            for (int r = options.HeaderRowIndex + 1; r <= sheet.LastRowNum; r++)
            {
                var row = sheet.GetRow(r);
                if (row == null) continue;

                bool hasAnyValue = false;
                for (int c = 0; c < colCount; c++)
                {
                    var cell = row.GetCell(c);
                    if (cell != null && cell.CellType != CellType.Blank)
                    {
                        hasAnyValue = true;
                        break;
                    }
                }
                if (!hasAnyValue) continue;

                lineSb.Clear();
                lineSb.Append('{');
                bool firstProp = true;

                if (options.IncludeSheetNameProperty)
                {
                    AppendJsonString(lineSb, "_sheet");
                    lineSb.Append(':');
                    AppendJsonString(lineSb, sheet.SheetName);
                    firstProp = false;
                }

                for (int c = 0; c < colCount; c++)
                {
                    if (!firstProp) lineSb.Append(',');
                    firstProp = false;
                    AppendJsonString(lineSb, headers[c]);
                    lineSb.Append(':');
                    AppendJsonCellValue(lineSb, row.GetCell(c), formatter);
                }
                lineSb.Append('}');
                writer.WriteLine(lineSb.ToString());
            }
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
                default:
                    string text = NpoiHtmlExporter.FormatCellText(cell, formatter);
                    AppendJsonString(sb, text);
                    break;
            }
        }

        private static void AppendJsonString(StringBuilder sb, string value)
        {
            sb.Append('"');
            foreach (char ch in value)
            {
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
                        if (ch < 0x20) sb.Append("\\u").Append(((int)ch).ToString("x4", CultureInfo.InvariantCulture));
                        else sb.Append(ch);
                        break;
                }
            }
            sb.Append('"');
        }
    }
}
