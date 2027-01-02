using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Net;
using System.Text;
using NPOI.HSSF.UserModel;
using NPOI.SS.UserModel;
using NPOI.SS.Util;
using NPOI.XSSF.UserModel;

namespace Jxls.Npoi.Export
{
    public sealed class HtmlExportOptions
    {
        /// <summary>When <c>true</c>, emits a full HTML5 document with <c>&lt;html&gt;</c> wrapper; when <c>false</c>, emits only the table fragment (ideal for email bodies).</summary>
        public bool StandaloneDocument { get; set; } = true;

        /// <summary>Optional document title (used when <see cref="StandaloneDocument"/> is <c>true</c>).</summary>
        public string Title { get; set; } = "Excel Report";

        /// <summary>Evaluates formulas before exporting. Defaults to <c>true</c>.</summary>
        public bool EvaluateFormulas { get; set; } = true;

        /// <summary>Optional subset of sheet names to export. When null/empty, exports all visible sheets.</summary>
        public IReadOnlyList<string>? SheetNames { get; set; }
    }

    /// <summary>
    /// Pure-managed Excel-to-HTML5 exporter preserving merged cells (<c>colspan</c>/<c>rowspan</c>),
    /// fill colors, font styles, alignment, and borders with full XSS HTML encoding.
    /// </summary>
    public static class NpoiHtmlExporter
    {
        public static string ExportToString(Stream excelStream, HtmlExportOptions? options = null)
        {
            if (excelStream == null) throw new ArgumentNullException(nameof(excelStream));
            using var wb = WorkbookFactory.Create(excelStream);
            return ExportToString(wb, options);
        }

        public static string ExportToString(IWorkbook workbook, HtmlExportOptions? options = null)
        {
            if (workbook == null) throw new ArgumentNullException(nameof(workbook));
            options ??= new HtmlExportOptions();

            if (options.EvaluateFormulas)
            {
                TryEvaluateAll(workbook);
            }

            var formatter = new DataFormatter(CultureInfo.InvariantCulture);
            var sb = new StringBuilder(4096);

            if (options.StandaloneDocument)
            {
                sb.Append("<!DOCTYPE html><html><head><meta charset=\"utf-8\"><title>")
                  .Append(WebUtility.HtmlEncode(options.Title))
                  .Append("</title><style>body{font-family:Segoe UI,Arial,sans-serif;font-size:13px;}table.jxls-table{border-collapse:collapse;margin-bottom:24px;}table.jxls-table td{padding:4px 8px;border:1px solid #d9d9d9;white-space:pre-wrap;}</style></head><body>");
            }

            var sheets = ResolveSheets(workbook, options.SheetNames);
            foreach (var sheet in sheets)
            {
                if (sheets.Count > 1)
                {
                    sb.Append("<h3>").Append(WebUtility.HtmlEncode(sheet.SheetName)).Append("</h3>");
                }
                RenderSheetTable(workbook, sheet, formatter, sb);
            }

            if (options.StandaloneDocument)
            {
                sb.Append("</body></html>");
            }

            return sb.ToString();
        }

        private static void RenderSheetTable(IWorkbook workbook, ISheet sheet, DataFormatter formatter, StringBuilder sb)
        {
            int firstRow = Math.Max(0, sheet.FirstRowNum);
            int lastRow = sheet.LastRowNum;
            int maxCol = 0;
            for (int r = firstRow; r <= lastRow; r++)
            {
                var row = sheet.GetRow(r);
                if (row != null && row.LastCellNum > maxCol) maxCol = row.LastCellNum;
            }

            sb.Append("<table class=\"jxls-table\">");
            if (maxCol == 0 || lastRow < firstRow)
            {
                sb.Append("</table>");
                return;
            }

            var mergedOrigins = new Dictionary<(int Row, int Col), CellRangeAddress>();
            var mergedCovered = new HashSet<(int Row, int Col)>();
            for (int m = 0; m < sheet.NumMergedRegions; m++)
            {
                var region = sheet.GetMergedRegion(m);
                if (region == null) continue;
                mergedOrigins[(region.FirstRow, region.FirstColumn)] = region;
                for (int mr = region.FirstRow; mr <= region.LastRow; mr++)
                {
                    for (int mc = region.FirstColumn; mc <= region.LastColumn; mc++)
                    {
                        if (mr != region.FirstRow || mc != region.FirstColumn)
                        {
                            mergedCovered.Add((mr, mc));
                        }
                    }
                }
            }

            for (int r = firstRow; r <= lastRow; r++)
            {
                sb.Append("<tr>");
                var row = sheet.GetRow(r);
                for (int c = 0; c < maxCol; c++)
                {
                    if (mergedCovered.Contains((r, c))) continue;

                    var cell = row?.GetCell(c);
                    sb.Append("<td");

                    if (mergedOrigins.TryGetValue((r, c), out var region))
                    {
                        int colSpan = region.LastColumn - region.FirstColumn + 1;
                        int rowSpan = region.LastRow - region.FirstRow + 1;
                        if (colSpan > 1) sb.Append(" colspan=\"").Append(colSpan).Append('"');
                        if (rowSpan > 1) sb.Append(" rowspan=\"").Append(rowSpan).Append('"');
                    }

                    string inlineCss = BuildInlineStyle(workbook, cell);
                    if (inlineCss.Length > 0)
                    {
                        sb.Append(" style=\"").Append(inlineCss).Append('"');
                    }

                    sb.Append('>');
                    string text = cell != null ? FormatCellText(cell, formatter) : string.Empty;
                    sb.Append(WebUtility.HtmlEncode(text));
                    sb.Append("</td>");
                }
                sb.Append("</tr>");
            }
            sb.Append("</table>");
        }

        private static string BuildInlineStyle(IWorkbook workbook, ICell? cell)
        {
            if (cell?.CellStyle == null) return string.Empty;
            var style = cell.CellStyle;
            var css = new StringBuilder();

            if (style.FillPattern == FillPattern.SolidForeground && TryGetHexColor(workbook, style, out string bgHex))
            {
                css.Append("background-color:").Append(bgHex).Append(';');
            }

            var font = workbook.GetFontAt(style.FontIndex);
            if (font != null)
            {
                if (font.IsBold) css.Append("font-weight:bold;");
                if (font.IsItalic) css.Append("font-style:italic;");
                if (font.Underline != FontUnderlineType.None) css.Append("text-decoration:underline;");
                if (TryGetFontHexColor(workbook, font, out string fHex))
                {
                    css.Append("color:").Append(fHex).Append(';');
                }
            }

            if (style.Alignment == HorizontalAlignment.Center) css.Append("text-align:center;");
            else if (style.Alignment == HorizontalAlignment.Right ||
                     (style.Alignment == HorizontalAlignment.General && cell.CellType == CellType.Numeric))
            {
                css.Append("text-align:right;");
            }

            return css.ToString();
        }

        private static bool TryGetHexColor(IWorkbook workbook, ICellStyle style, out string hex)
        {
            hex = string.Empty;
            if (style is XSSFCellStyle xssf && xssf.FillForegroundXSSFColor?.RGB is { Length: >= 3 } rgb)
            {
                int off = rgb.Length == 4 ? 1 : 0;
                hex = $"#{rgb[off]:X2}{rgb[off + 1]:X2}{rgb[off + 2]:X2}";
                return true;
            }
            if (workbook is HSSFWorkbook hwb && style.FillForegroundColor != IndexedColors.Automatic.Index)
            {
                var c = hwb.GetCustomPalette().GetColor(style.FillForegroundColor);
                if (c?.RGB is { Length: >= 3 } hrgb)
                {
                    hex = $"#{hrgb[0]:X2}{hrgb[1]:X2}{hrgb[2]:X2}";
                    return true;
                }
            }
            return false;
        }

        private static bool TryGetFontHexColor(IWorkbook workbook, IFont font, out string hex)
        {
            hex = string.Empty;
            if (font is XSSFFont xssfFont && xssfFont.GetXSSFColor()?.RGB is { Length: >= 3 } rgb)
            {
                int off = rgb.Length == 4 ? 1 : 0;
                hex = $"#{rgb[off]:X2}{rgb[off + 1]:X2}{rgb[off + 2]:X2}";
                return true;
            }
            if (workbook is HSSFWorkbook hwb && font.Color != IndexedColors.Automatic.Index && font.Color != IndexedColors.Black.Index)
            {
                var c = hwb.GetCustomPalette().GetColor(font.Color);
                if (c?.RGB is { Length: >= 3 } hrgb)
                {
                    hex = $"#{hrgb[0]:X2}{hrgb[1]:X2}{hrgb[2]:X2}";
                    return true;
                }
            }
            return false;
        }

        internal static List<ISheet> ResolveSheets(IWorkbook workbook, IReadOnlyList<string>? sheetNames)
        {
            var result = new List<ISheet>();
            if (sheetNames != null && sheetNames.Count > 0)
            {
                foreach (var name in sheetNames)
                {
                    var s = workbook.GetSheet(name);
                    if (s != null) result.Add(s);
                }
                return result;
            }
            for (int i = 0; i < workbook.NumberOfSheets; i++)
            {
                if (!workbook.IsSheetHidden(i) && !workbook.IsSheetVeryHidden(i))
                {
                    var s = workbook.GetSheetAt(i);
                    if (s != null) result.Add(s);
                }
            }
            return result;
        }

        internal static void TryEvaluateAll(IWorkbook workbook)
        {
            try
            {
                workbook.GetCreationHelper().CreateFormulaEvaluator().EvaluateAll();
            }
            catch
            {
                // Best-effort formula evaluation
            }
        }

        internal static string FormatCellText(ICell cell, DataFormatter formatter)
        {
            if (cell.CellType == CellType.Formula)
            {
                return cell.CachedFormulaResultType switch
                {
                    CellType.Numeric => DateUtil.IsCellDateFormatted(cell)
                        ? (cell.DateCellValue?.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture) ?? string.Empty)
                        : cell.NumericCellValue.ToString("G", CultureInfo.InvariantCulture),
                    CellType.String => cell.StringCellValue ?? string.Empty,
                    CellType.Boolean => cell.BooleanCellValue ? "TRUE" : "FALSE",
                    _ => string.Empty
                };
            }
            return formatter.FormatCellValue(cell) ?? string.Empty;
        }
    }
}
