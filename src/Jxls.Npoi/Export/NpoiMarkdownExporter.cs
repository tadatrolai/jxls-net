using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Text;
using NPOI.SS.UserModel;

namespace Jxls.Npoi.Export
{
    public sealed class MarkdownExportOptions
    {
        public bool EvaluateFormulas { get; set; } = true;
        public IReadOnlyList<string>? SheetNames { get; set; }
    }

    /// <summary>
    /// Pure-managed Excel-to-GFM Markdown exporter (ideal for documentation, GitHub PRs, and AI/LLM pipelines).
    /// </summary>
    public static class NpoiMarkdownExporter
    {
        public static string ExportToString(Stream excelStream, MarkdownExportOptions? options = null)
        {
            if (excelStream == null) throw new ArgumentNullException(nameof(excelStream));
            using var wb = WorkbookFactory.Create(excelStream);
            return ExportToString(wb, options);
        }

        public static string ExportToString(IWorkbook workbook, MarkdownExportOptions? options = null)
        {
            if (workbook == null) throw new ArgumentNullException(nameof(workbook));
            options ??= new MarkdownExportOptions();

            if (options.EvaluateFormulas)
            {
                NpoiHtmlExporter.TryEvaluateAll(workbook);
            }

            var formatter = new DataFormatter(CultureInfo.InvariantCulture);
            var sheets = NpoiHtmlExporter.ResolveSheets(workbook, options.SheetNames);
            var sb = new StringBuilder(2048);

            for (int s = 0; s < sheets.Count; s++)
            {
                var sheet = sheets[s];
                if (s > 0) sb.AppendLine();
                if (sheets.Count > 1)
                {
                    sb.Append("## ").AppendLine(sheet.SheetName);
                    sb.AppendLine();
                }

                int firstRow = Math.Max(0, sheet.FirstRowNum);
                int lastRow = sheet.LastRowNum;
                int maxCol = 0;
                for (int r = firstRow; r <= lastRow; r++)
                {
                    var row = sheet.GetRow(r);
                    if (row != null && row.LastCellNum > maxCol) maxCol = row.LastCellNum;
                }
                if (maxCol == 0 || lastRow < firstRow) continue;

                // Header row
                var headerRow = sheet.GetRow(firstRow);
                sb.Append('|');
                for (int c = 0; c < maxCol; c++)
                {
                    string text = headerRow?.GetCell(c) is { } cell ? EscapeMd(NpoiHtmlExporter.FormatCellText(cell, formatter)) : string.Empty;
                    sb.Append(' ').Append(text).Append(" |");
                }
                sb.AppendLine();

                // Separator row with alignment hints from first data row
                var sampleDataRow = firstRow + 1 <= lastRow ? sheet.GetRow(firstRow + 1) : null;
                sb.Append('|');
                for (int c = 0; c < maxCol; c++)
                {
                    var sampleCell = sampleDataRow?.GetCell(c);
                    var align = sampleCell?.CellStyle?.Alignment ?? HorizontalAlignment.General;
                    string sep = align switch
                    {
                        HorizontalAlignment.Center => " :---: |",
                        HorizontalAlignment.Right => " ---: |",
                        HorizontalAlignment.General when sampleCell?.CellType == CellType.Numeric => " ---: |",
                        _ => " --- |"
                    };
                    sb.Append(sep);
                }
                sb.AppendLine();

                // Data rows
                for (int r = firstRow + 1; r <= lastRow; r++)
                {
                    var row = sheet.GetRow(r);
                    sb.Append('|');
                    for (int c = 0; c < maxCol; c++)
                    {
                        string text = row?.GetCell(c) is { } cell ? EscapeMd(NpoiHtmlExporter.FormatCellText(cell, formatter)) : string.Empty;
                        sb.Append(' ').Append(text).Append(" |");
                    }
                    sb.AppendLine();
                }
            }

            return sb.ToString().TrimEnd();
        }

        private static string EscapeMd(string text)
        {
            if (string.IsNullOrEmpty(text)) return string.Empty;
            return text.Replace("\\", "\\\\").Replace("|", "\\|").Replace("\r\n", "<br>").Replace("\n", "<br>").Replace("\r", "");
        }
    }
}
