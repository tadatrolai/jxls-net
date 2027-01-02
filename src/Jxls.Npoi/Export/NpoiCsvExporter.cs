using System;
using System.Globalization;
using System.IO;
using System.Text;
using Jxls.Npoi.Security;
using NPOI.SS.UserModel;

namespace Jxls.Npoi.Export
{
    public sealed class CsvExportOptions
    {
        public char Delimiter { get; set; } = ',';
        public bool IncludeUtf8Bom { get; set; } = true;
        public bool EvaluateFormulas { get; set; } = true;
        public string? SheetName { get; set; }
        public string LineEnding { get; set; } = "\r\n";
        public FormulaInjectionMode FormulaInjectionMode { get; set; } = FormulaInjectionMode.None;
    }

    /// <summary>
    /// Pure-managed RFC 4180 CSV exporter for NPOI workbooks.
    /// </summary>
    public static class NpoiCsvExporter
    {
        public static string ExportToString(Stream excelStream, CsvExportOptions? options = null)
        {
            if (excelStream == null) throw new ArgumentNullException(nameof(excelStream));
            using var wb = WorkbookFactory.Create(excelStream);
            return ExportToString(wb, options);
        }

        public static string ExportToString(IWorkbook workbook, CsvExportOptions? options = null)
        {
            if (workbook == null) throw new ArgumentNullException(nameof(workbook));
            options ??= new CsvExportOptions();

            if (options.EvaluateFormulas)
            {
                NpoiHtmlExporter.TryEvaluateAll(workbook);
            }

            ISheet? sheet = !string.IsNullOrEmpty(options.SheetName)
                ? workbook.GetSheet(options.SheetName)
                : (workbook.NumberOfSheets > 0 ? workbook.GetSheetAt(0) : null);

            if (sheet == null || sheet.LastRowNum < sheet.FirstRowNum)
            {
                return string.Empty;
            }

            var formatter = new DataFormatter(CultureInfo.InvariantCulture);
            var sb = new StringBuilder(2048);

            int firstRow = Math.Max(0, sheet.FirstRowNum);
            int lastRow = sheet.LastRowNum;
            int maxCol = 0;
            for (int r = firstRow; r <= lastRow; r++)
            {
                var row = sheet.GetRow(r);
                if (row != null && row.LastCellNum > maxCol) maxCol = row.LastCellNum;
            }

            FormulaInjectionOptions? injectionOpts = options.FormulaInjectionMode != FormulaInjectionMode.None
                ? new FormulaInjectionOptions { Mode = options.FormulaInjectionMode }
                : null;

            for (int r = firstRow; r <= lastRow; r++)
            {
                if (r > firstRow) sb.Append(options.LineEnding);
                var row = sheet.GetRow(r);
                for (int c = 0; c < maxCol; c++)
                {
                    if (c > 0) sb.Append(options.Delimiter);
                    var cell = row?.GetCell(c);
                    string text = cell != null ? NpoiHtmlExporter.FormatCellText(cell, formatter) : string.Empty;
                    if (injectionOpts != null)
                    {
                        text = SecuritySanitizationPreWriteAction.SanitizeFormulaInjection(text, injectionOpts, sheet.SheetName, $"R{r + 1}C{c + 1}");
                    }
                    AppendCsvField(sb, text, options.Delimiter);
                }
            }

            return sb.ToString();
        }

        public static void Export(IWorkbook workbook, Stream outputStream, CsvExportOptions? options = null)
        {
            if (outputStream == null) throw new ArgumentNullException(nameof(outputStream));
            options ??= new CsvExportOptions();
            string csv = ExportToString(workbook, options);
            var encoding = new UTF8Encoding(encoderShouldEmitUTF8Identifier: options.IncludeUtf8Bom);
            byte[] bytes = encoding.GetBytes(csv);
            outputStream.Write(bytes, 0, bytes.Length);
        }

        private static void AppendCsvField(StringBuilder sb, string value, char delimiter)
        {
            bool needsQuotes = value.IndexOf(delimiter) >= 0 ||
                               value.IndexOf('"') >= 0 ||
                               value.IndexOf('\n') >= 0 ||
                               value.IndexOf('\r') >= 0;
            if (!needsQuotes)
            {
                sb.Append(value);
                return;
            }

            sb.Append('"');
            for (int i = 0; i < value.Length; i++)
            {
                if (value[i] == '"') sb.Append("\"\"");
                else sb.Append(value[i]);
            }
            sb.Append('"');
        }
    }
}
