using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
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

        /// <summary>
        /// When <c>true</c>, emits a zero-CDN, self-contained interactive HTML5 spreadsheet viewer with sheet tabs,
        /// sticky headers, live search filter, click-to-sort columns, Print, and client-side CSV export.
        /// Defaults to <c>false</c>.
        /// </summary>
        public bool Interactive { get; set; } = false;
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
            var sheets = ResolveSheets(workbook, options.SheetNames);

            if (options.Interactive)
            {
                return RenderInteractiveDocument(workbook, sheets, formatter, options);
            }

            var sb = new StringBuilder(4096);

            if (options.StandaloneDocument)
            {
                sb.Append("<!DOCTYPE html><html><head><meta charset=\"utf-8\"><title>")
                  .Append(WebUtility.HtmlEncode(options.Title))
                  .Append("</title><style>body{font-family:Segoe UI,Arial,sans-serif;font-size:13px;}table.jxls-table{border-collapse:collapse;margin-bottom:24px;}table.jxls-table td{padding:4px 8px;border:1px solid #d9d9d9;white-space:pre-wrap;}</style></head><body>");
            }

            foreach (var sheet in sheets)
            {
                if (sheets.Count > 1)
                {
                    sb.Append("<h3>").Append(WebUtility.HtmlEncode(sheet.SheetName)).Append("</h3>");
                }
                RenderSheetTable(workbook, sheet, formatter, sb, interactive: false);
            }

            if (options.StandaloneDocument)
            {
                sb.Append("</body></html>");
            }

            return sb.ToString();
        }

        private static string RenderInteractiveDocument(
            IWorkbook workbook,
            List<ISheet> sheets,
            DataFormatter formatter,
            HtmlExportOptions options)
        {
            var sb = new StringBuilder(8192);
            string encodedTitle = WebUtility.HtmlEncode(options.Title);
            sb.Append("<!DOCTYPE html><html lang=\"en\"><head><meta charset=\"utf-8\"><meta name=\"viewport\" content=\"width=device-width,initial-scale=1\"><title>")
              .Append(encodedTitle)
              .Append("</title><style>")
              .Append("*{box-sizing:border-box}body{margin:0;font-family:Segoe UI,system-ui,-apple-system,sans-serif;font-size:13px;background:#f8fafc;color:#0f172a}")
              .Append(".jxls-bar{position:sticky;top:0;z-index:20;display:flex;flex-wrap:wrap;align-items:center;gap:10px;padding:10px 16px;background:#0f172a;color:#fff}")
              .Append(".jxls-title{font-weight:600;font-size:15px;margin-right:auto}")
              .Append("#jxls-search{padding:6px 10px;border-radius:6px;border:1px solid #475569;background:#1e293b;color:#fff;min-width:220px}")
              .Append(".jxls-btn{padding:6px 12px;border-radius:6px;border:1px solid #475569;background:#1e293b;color:#f8fafc;cursor:pointer;font-size:12px}")
              .Append(".jxls-btn:hover{background:#334155}")
              .Append(".jxls-tabs{display:flex;gap:4px;padding:8px 16px 0;background:#e2e8f0;border-bottom:1px solid #cbd5e1;overflow-x:auto}")
              .Append(".jxls-tab{padding:7px 14px;border:1px solid transparent;border-bottom:none;border-radius:6px 6px 0 0;background:transparent;cursor:pointer;font-size:12px;font-weight:500;color:#475569}")
              .Append(".jxls-tab.active{background:#fff;border-color:#cbd5e1;color:#0f172a;font-weight:600}")
              .Append(".jxls-sheet{display:none;padding:16px;overflow:auto;max-height:calc(100vh - 104px)}")
              .Append(".jxls-sheet.active{display:block}")
              .Append("table.jxls-table{border-collapse:collapse;background:#fff;box-shadow:0 1px 3px rgba(0,0,0,.08)}")
              .Append("table.jxls-table th,table.jxls-table td{padding:6px 10px;border:1px solid #e2e8f0;white-space:pre-wrap}")
              .Append("table.jxls-table thead th{position:sticky;top:0;z-index:5;background:#f1f5f9;cursor:pointer;user-select:none;font-weight:600}")
              .Append("table.jxls-table thead th:hover{background:#e2e8f0}")
              .Append("@media print{.jxls-bar,.jxls-tabs{display:none}.jxls-sheet{display:block!important;max-height:none;overflow:visible}}")
              .Append("</style></head><body>")
              .Append("<div class=\"jxls-bar\"><span class=\"jxls-title\">").Append(encodedTitle).Append("</span>")
              .Append("<input id=\"jxls-search\" type=\"search\" placeholder=\"Filter rows...\" oninput=\"jxlsFilter(this.value)\">")
              .Append("<button class=\"jxls-btn\" type=\"button\" onclick=\"jxlsExportCsv()\">Export CSV</button>")
              .Append("<button class=\"jxls-btn\" type=\"button\" onclick=\"window.print()\">Print</button></div>");

            sb.Append("<div class=\"jxls-tabs\" role=\"tablist\">");
            for (int i = 0; i < sheets.Count; i++)
            {
                string active = i == 0 ? " active" : string.Empty;
                sb.Append("<button class=\"jxls-tab").Append(active).Append("\" type=\"button\" role=\"tab\" onclick=\"jxlsTab(")
                  .Append(i).Append(")\">").Append(WebUtility.HtmlEncode(sheets[i].SheetName)).Append("</button>");
            }
            sb.Append("</div>");

            for (int i = 0; i < sheets.Count; i++)
            {
                string active = i == 0 ? " active" : string.Empty;
                sb.Append("<div class=\"jxls-sheet").Append(active).Append("\" data-sheet=\"")
                  .Append(WebUtility.HtmlEncode(sheets[i].SheetName)).Append("\">");
                RenderSheetTable(workbook, sheets[i], formatter, sb, interactive: true);
                sb.Append("</div>");
            }

            sb.Append("<script>")
              .Append("var jxlsActive=0;")
              .Append("function jxlsTab(i){jxlsActive=i;document.querySelectorAll('.jxls-tab').forEach(function(b,idx){b.classList.toggle('active',idx===i)});")
              .Append("document.querySelectorAll('.jxls-sheet').forEach(function(s,idx){s.classList.toggle('active',idx===i)});")
              .Append("jxlsFilter(document.getElementById('jxls-search').value);}")
              .Append("function jxlsFilter(q){q=(q||'').toLowerCase();var panel=document.querySelectorAll('.jxls-sheet')[jxlsActive];if(!panel)return;")
              .Append("panel.querySelectorAll('tbody tr').forEach(function(tr){tr.style.display=!q||tr.textContent.toLowerCase().indexOf(q)>=0?'':'none';});}")
              .Append("function jxlsSort(th,col){var tbl=th.closest('table'),tb=tbl.querySelector('tbody');if(!tb)return;")
              .Append("var asc=th.getAttribute('data-dir')!=='asc';th.setAttribute('data-dir',asc?'asc':'desc');")
              .Append("var rows=Array.prototype.slice.call(tb.querySelectorAll('tr'));")
              .Append("rows.sort(function(a,b){var av=(a.cells[col]?a.cells[col].textContent:'').trim(),bv=(b.cells[col]?b.cells[col].textContent:'').trim();")
              .Append("var an=parseFloat(av.replace(/,/g,'')),bn=parseFloat(bv.replace(/,/g,''));")
              .Append("if(!isNaN(an)&&!isNaN(bn))return asc?an-bn:bn-an;return asc?av.localeCompare(bv):bv.localeCompare(av);});")
              .Append("rows.forEach(function(r){tb.appendChild(r);});}")
              .Append("function jxlsExportCsv(){var panel=document.querySelectorAll('.jxls-sheet')[jxlsActive];if(!panel)return;")
              .Append("var lines=[];panel.querySelectorAll('tr').forEach(function(tr){if(tr.style.display==='none')return;var cols=[];")
              .Append("tr.querySelectorAll('th,td').forEach(function(c){var t=c.textContent.replace(/\"/g,'\"\"');cols.push('\"'+t+'\"');});lines.push(cols.join(','));});")
              .Append("var blob=new Blob([lines.join('\\r\\n')],{type:'text/csv;charset=utf-8;'});var a=document.createElement('a');")
              .Append("a.href=URL.createObjectURL(blob);a.download=(panel.getAttribute('data-sheet')||'sheet')+'.csv';a.click();}")
              .Append("</script></body></html>");

            return sb.ToString();
        }

        private static void RenderSheetTable(IWorkbook workbook, ISheet sheet, DataFormatter formatter, StringBuilder sb, bool interactive)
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

            bool useThead = interactive && lastRow > firstRow &&
                            !mergedOrigins.Values.Any(rg => rg.FirstRow == firstRow && rg.LastRow > firstRow);

            for (int r = firstRow; r <= lastRow; r++)
            {
                if (useThead && r == firstRow) sb.Append("<thead>");
                else if (useThead && r == firstRow + 1) sb.Append("<tbody>");

                sb.Append("<tr>");
                var row = sheet.GetRow(r);
                int colIdx = 0;
                for (int c = 0; c < maxCol; c++)
                {
                    if (mergedCovered.Contains((r, c))) continue;

                    var cell = row?.GetCell(c);
                    bool isHeaderCell = useThead && r == firstRow;
                    sb.Append(isHeaderCell ? "<th" : "<td");
                    if (isHeaderCell)
                    {
                        sb.Append(" onclick=\"jxlsSort(this,").Append(colIdx).Append(")\"");
                    }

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
                    sb.Append(isHeaderCell ? "</th>" : "</td>");
                    colIdx++;
                }
                sb.Append("</tr>");

                if (useThead && r == firstRow) sb.Append("</thead>");
                else if (useThead && r == lastRow) sb.Append("</tbody>");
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
