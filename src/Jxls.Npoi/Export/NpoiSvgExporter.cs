using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Security;
using System.Text;
using NPOI.HSSF.UserModel;
using NPOI.SS.UserModel;
using NPOI.SS.Util;
using NPOI.XSSF.UserModel;

namespace Jxls.Npoi.Export
{
    public sealed class SvgExportOptions
    {
        /// <summary>Optional sheet name to export. When null/empty, exports the first visible sheet.</summary>
        public string? SheetName { get; set; }

        /// <summary>Optional A1 cell range to crop (e.g. <c>"A1:F20"</c>). When null, exports the entire populated area.</summary>
        public string? Range { get; set; }

        /// <summary>Draws light gridlines between cells when no explicit border is set. Defaults to <c>true</c>.</summary>
        public bool ShowGridLines { get; set; } = true;

        /// <summary>Fallback CSS font-family used in SVG text elements.</summary>
        public string DefaultFontFamily { get; set; } = "Segoe UI, Arial, sans-serif";

        /// <summary>Outer canvas padding in pixels. Defaults to <c>8</c>.</summary>
        public double PaddingPx { get; set; } = 8.0;

        /// <summary>Evaluates formulas before rendering text. Defaults to <c>true</c>.</summary>
        public bool EvaluateFormulas { get; set; } = true;

        /// <summary>Embeds worksheet PNG/JPEG pictures as base64 <c>&lt;image&gt;</c> tags. Defaults to <c>true</c>.</summary>
        public bool EmbedImages { get; set; } = true;

        /// <summary>Renders native Excel charts (<c>jx:chart</c> / <c>XSSFChart</c>) as crisp vector SVG charts. Defaults to <c>true</c>.</summary>
        public bool IncludeCharts { get; set; } = true;
    }

    /// <summary>
    /// Pure-managed Excel worksheet/range to crisp vector SVG 1.1 exporter (zero native binaries, zero SkiaSharp/GDI+).
    /// Preserves column widths, row heights, merged regions, background fills, borders, font styles, alignment, and embedded images.
    /// </summary>
    public static class NpoiSvgExporter
    {
        public static string ExportToString(Stream excelStream, SvgExportOptions? options = null)
        {
            if (excelStream == null) throw new ArgumentNullException(nameof(excelStream));
            using var wb = WorkbookFactory.Create(excelStream);
            return ExportToString(wb, options);
        }

        public static string ExportToString(IWorkbook workbook, SvgExportOptions? options = null)
        {
            if (workbook == null) throw new ArgumentNullException(nameof(workbook));
            options ??= new SvgExportOptions();

            if (options.EvaluateFormulas)
            {
                TryEvaluateAll(workbook);
            }

            ISheet? sheet = ResolveTargetSheet(workbook, options.SheetName);
            if (sheet == null)
            {
                return "<svg xmlns=\"http://www.w3.org/2000/svg\" width=\"1\" height=\"1\" viewBox=\"0 0 1 1\"></svg>";
            }

            return RenderSheet(workbook, sheet, options);
        }

        public static Dictionary<string, string> ExportAllSheets(IWorkbook workbook, SvgExportOptions? options = null)
        {
            if (workbook == null) throw new ArgumentNullException(nameof(workbook));
            options ??= new SvgExportOptions();

            if (options.EvaluateFormulas)
            {
                TryEvaluateAll(workbook);
            }

            var result = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            for (int i = 0; i < workbook.NumberOfSheets; i++)
            {
                if (workbook.IsSheetHidden(i) || workbook.IsSheetVeryHidden(i)) continue;
                var sheet = workbook.GetSheetAt(i);
                result[sheet.SheetName] = RenderSheet(workbook, sheet, options);
            }
            return result;
        }

        private static ISheet? ResolveTargetSheet(IWorkbook workbook, string? sheetName)
        {
            if (!string.IsNullOrWhiteSpace(sheetName))
            {
                return workbook.GetSheet(sheetName);
            }
            for (int i = 0; i < workbook.NumberOfSheets; i++)
            {
                if (!workbook.IsSheetHidden(i) && !workbook.IsSheetVeryHidden(i))
                {
                    return workbook.GetSheetAt(i);
                }
            }
            return workbook.NumberOfSheets > 0 ? workbook.GetSheetAt(0) : null;
        }

        private static string RenderSheet(IWorkbook workbook, ISheet sheet, SvgExportOptions options)
        {
            var charts = options.IncludeCharts ? ChartDataExtractor.ExtractCharts(workbook, sheet) : new List<ExtractedChart>();

            int firstRow, lastRow, firstCol, lastCol;
            if (!string.IsNullOrWhiteSpace(options.Range))
            {
                var range = CellRangeAddress.ValueOf(options.Range!.Trim());
                firstRow = Math.Max(0, range.FirstRow);
                lastRow = Math.Max(firstRow, range.LastRow);
                firstCol = Math.Max(0, range.FirstColumn);
                lastCol = Math.Max(firstCol, range.LastColumn);
            }
            else
            {
                firstRow = Math.Max(0, sheet.FirstRowNum);
                lastRow = Math.Max(firstRow, sheet.LastRowNum);
                firstCol = 0;
                lastCol = -1;
                for (int r = firstRow; r <= lastRow; r++)
                {
                    var row = sheet.GetRow(r);
                    if (row != null && row.LastCellNum - 1 > lastCol)
                    {
                        lastCol = row.LastCellNum - 1;
                    }
                }
                foreach (var ch in charts)
                {
                    if (ch.Row2 - 1 > lastRow) lastRow = ch.Row2 - 1;
                    if (ch.Col2 - 1 > lastCol) lastCol = ch.Col2 - 1;
                }
                if (lastCol < firstCol)
                {
                    return "<svg xmlns=\"http://www.w3.org/2000/svg\" width=\"1\" height=\"1\" viewBox=\"0 0 1 1\"></svg>";
                }
            }

            int colCount = lastCol - firstCol + 1;
            int rowCount = lastRow - firstRow + 1;

            var colX = new double[colCount + 1];
            colX[0] = options.PaddingPx;
            for (int c = 0; c < colCount; c++)
            {
                double w = sheet.IsColumnHidden(firstCol + c) ? 0.0 : GetColumnWidthPx(sheet, firstCol + c);
                colX[c + 1] = colX[c] + w;
            }

            var rowY = new double[rowCount + 1];
            rowY[0] = options.PaddingPx;
            for (int r = 0; r < rowCount; r++)
            {
                var row = sheet.GetRow(firstRow + r);
                double h = (row != null && row.ZeroHeight)
                    ? 0.0
                    : GetRowHeightPx(sheet, row);
                rowY[r + 1] = rowY[r] + h;
            }

            double totalW = colX[colCount] + options.PaddingPx;
            double totalH = rowY[rowCount] + options.PaddingPx;

            // Merged region maps
            var mergedOrigins = new Dictionary<(int Row, int Col), CellRangeAddress>();
            var mergedCovered = new HashSet<(int Row, int Col)>();
            for (int m = 0; m < sheet.NumMergedRegions; m++)
            {
                var region = sheet.GetMergedRegion(m);
                if (region == null) continue;
                if (region.LastRow < firstRow || region.FirstRow > lastRow || region.LastColumn < firstCol || region.FirstColumn > lastCol)
                {
                    continue;
                }
                int clampedR1 = Math.Max(region.FirstRow, firstRow);
                int clampedR2 = Math.Min(region.LastRow, lastRow);
                int clampedC1 = Math.Max(region.FirstColumn, firstCol);
                int clampedC2 = Math.Min(region.LastColumn, lastCol);
                var clamped = new CellRangeAddress(clampedR1, clampedR2, clampedC1, clampedC2);
                mergedOrigins[(clampedR1, clampedC1)] = clamped;
                for (int mr = clampedR1; mr <= clampedR2; mr++)
                {
                    for (int mc = clampedC1; mc <= clampedC2; mc++)
                    {
                        if (mr != clampedR1 || mc != clampedC1)
                        {
                            mergedCovered.Add((mr, mc));
                        }
                    }
                }
            }

            var formatter = new DataFormatter(CultureInfo.InvariantCulture);
            var sb = new StringBuilder(8192);
            sb.AppendFormat(
                CultureInfo.InvariantCulture,
                "<svg xmlns=\"http://www.w3.org/2000/svg\" width=\"{0:0.##}\" height=\"{1:0.##}\" viewBox=\"0 0 {0:0.##} {1:0.##}\">",
                totalW, totalH);

            // Background canvas
            sb.AppendFormat(
                CultureInfo.InvariantCulture,
                "<rect x=\"0\" y=\"0\" width=\"{0:0.##}\" height=\"{1:0.##}\" fill=\"#FFFFFF\"/>",
                totalW, totalH);

            var defs = new StringBuilder();
            var cellsLayer = new StringBuilder();
            var textLayer = new StringBuilder();
            int clipCounter = 0;

            for (int r = firstRow; r <= lastRow; r++)
            {
                var row = sheet.GetRow(r);
                for (int c = firstCol; c <= lastCol; c++)
                {
                    if (mergedCovered.Contains((r, c))) continue;

                    int rEnd = r;
                    int cEnd = c;
                    if (mergedOrigins.TryGetValue((r, c), out var region))
                    {
                        rEnd = region.LastRow;
                        cEnd = region.LastColumn;
                    }

                    double x = colX[c - firstCol];
                    double y = rowY[r - firstRow];
                    double w = colX[cEnd - firstCol + 1] - x;
                    double h = rowY[rEnd - firstRow + 1] - y;
                    if (w <= 0 || h <= 0) continue;

                    var cell = row?.GetCell(c);
                    var style = cell?.CellStyle;

                    // Fill
                    if (style != null && style.FillPattern == FillPattern.SolidForeground && TryGetFillHex(workbook, style, out string fillHex))
                    {
                        cellsLayer.AppendFormat(
                            CultureInfo.InvariantCulture,
                            "<rect x=\"{0:0.##}\" y=\"{1:0.##}\" width=\"{2:0.##}\" height=\"{3:0.##}\" fill=\"{4}\"/>",
                            x, y, w, h, fillHex);
                    }

                    // Gridline or explicit borders
                    bool hasTop = style != null && style.BorderTop != BorderStyle.None;
                    bool hasBottom = style != null && style.BorderBottom != BorderStyle.None;
                    bool hasLeft = style != null && style.BorderLeft != BorderStyle.None;
                    bool hasRight = style != null && style.BorderRight != BorderStyle.None;

                    if (options.ShowGridLines)
                    {
                        cellsLayer.AppendFormat(
                            CultureInfo.InvariantCulture,
                            "<rect x=\"{0:0.##}\" y=\"{1:0.##}\" width=\"{2:0.##}\" height=\"{3:0.##}\" fill=\"none\" stroke=\"#E2E8F0\" stroke-width=\"0.75\"/>",
                            x, y, w, h);
                    }

                    if (hasTop) AppendBorderLine(cellsLayer, x, y, x + w, y, style!.BorderTop);
                    if (hasBottom) AppendBorderLine(cellsLayer, x, y + h, x + w, y + h, style!.BorderBottom);
                    if (hasLeft) AppendBorderLine(cellsLayer, x, y, x, y + h, style!.BorderLeft);
                    if (hasRight) AppendBorderLine(cellsLayer, x + w, y, x + w, y + h, style!.BorderRight);

                    // Text
                    string text = cell != null ? FormatCellText(cell, formatter) : string.Empty;
                    if (!string.IsNullOrEmpty(text))
                    {
                        var font = style != null ? workbook.GetFontAt(style.FontIndex) : null;
                        double fontSizePx = font != null && font.FontHeightInPoints > 0
                            ? font.FontHeightInPoints * 96.0 / 72.0
                            : 13.33;
                        string fontFamily = !string.IsNullOrWhiteSpace(font?.FontName)
                            ? $"{font!.FontName}, {options.DefaultFontFamily}"
                            : options.DefaultFontFamily;
                        string fontColor = font != null && TryGetFontHex(workbook, font, out string fc) ? fc : "#111827";
                        bool isBold = font?.IsBold ?? false;
                        bool isItalic = font?.IsItalic ?? false;

                        string anchor = "start";
                        double textX = x + 4.0;
                        var hAlign = style?.Alignment ?? HorizontalAlignment.General;
                        if (hAlign == HorizontalAlignment.Center || hAlign == HorizontalAlignment.CenterSelection)
                        {
                            anchor = "middle";
                            textX = x + w / 2.0;
                        }
                        else if (hAlign == HorizontalAlignment.Right ||
                                 (hAlign == HorizontalAlignment.General && cell!.CellType == CellType.Numeric))
                        {
                            anchor = "end";
                            textX = x + w - 4.0;
                        }

                        double textY = y + h / 2.0 + fontSizePx * 0.35;

                        string clipId = $"c{++clipCounter}";
                        defs.AppendFormat(
                            CultureInfo.InvariantCulture,
                            "<clipPath id=\"{0}\"><rect x=\"{1:0.##}\" y=\"{2:0.##}\" width=\"{3:0.##}\" height=\"{4:0.##}\"/></clipPath>",
                            clipId, x + 1, y + 1, Math.Max(0, w - 2), Math.Max(0, h - 2));

                        textLayer.AppendFormat(
                            CultureInfo.InvariantCulture,
                            "<text x=\"{0:0.##}\" y=\"{1:0.##}\" clip-path=\"url(#{2})\" font-family=\"{3}\" font-size=\"{4:0.##}\" fill=\"{5}\" text-anchor=\"{6}\"",
                            textX, textY, clipId, SecurityElement.Escape(fontFamily), fontSizePx, fontColor, anchor);
                        if (isBold) textLayer.Append(" font-weight=\"bold\"");
                        if (isItalic) textLayer.Append(" font-style=\"italic\"");
                        textLayer.Append('>')
                                 .Append(SecurityElement.Escape(text))
                                 .Append("</text>");
                    }
                }
            }

            if (defs.Length > 0)
            {
                sb.Append("<defs>").Append(defs).Append("</defs>");
            }

            sb.Append("<g class=\"cells\">").Append(cellsLayer).Append("</g>");
            sb.Append("<g class=\"text\">").Append(textLayer).Append("</g>");

            if (options.EmbedImages && sheet is XSSFSheet xssfSheet)
            {
                AppendEmbeddedImages(sb, xssfSheet, firstRow, lastRow, firstCol, lastCol, colX, rowY);
            }

            if (options.IncludeCharts && charts.Count > 0)
            {
                sb.Append("<g class=\"charts\">");
                foreach (var ch in charts)
                {
                    AppendVectorChart(sb, ch, firstRow, lastRow, firstCol, lastCol, colX, rowY, options.DefaultFontFamily);
                }
                sb.Append("</g>");
            }

            sb.Append("</svg>");
            return sb.ToString();
        }

        private static readonly string[] ChartPalette =
        {
            "#2563EB", "#10B981", "#F59E0B", "#EF4444", "#8B5CF6", "#06B6D4", "#EC4899", "#64748B"
        };

        private static void AppendVectorChart(
            StringBuilder sb,
            ExtractedChart chart,
            int firstRow, int lastRow, int firstCol, int lastCol,
            double[] colX, double[] rowY,
            string fontFamily)
        {
            if (chart.Series.Count == 0) return;

            int c1 = Math.Max(firstCol, Math.Min(lastCol, chart.Col1));
            int c2 = Math.Max(c1 + 1, Math.Min(lastCol + 1, chart.Col2));
            int r1 = Math.Max(firstRow, Math.Min(lastRow, chart.Row1));
            int r2 = Math.Max(r1 + 1, Math.Min(lastRow + 1, chart.Row2));

            double x = colX[c1 - firstCol];
            double y = rowY[r1 - firstRow];
            double w = Math.Max(180.0, colX[c2 - firstCol] - x);
            double h = Math.Max(120.0, rowY[r2 - firstRow] - y);

            string safeFont = SecurityElement.Escape(fontFamily) ?? "sans-serif";
            sb.AppendFormat(
                CultureInfo.InvariantCulture,
                "<g class=\"jxls-chart\" data-chart-type=\"{0}\"><rect x=\"{1:0.##}\" y=\"{2:0.##}\" width=\"{3:0.##}\" height=\"{4:0.##}\" rx=\"4\" fill=\"#FFFFFF\" stroke=\"#CBD5E1\" stroke-width=\"1\"/>",
                chart.Kind.ToString().ToLowerInvariant(), x, y, w, h);

            double topPad = 14.0;
            if (!string.IsNullOrWhiteSpace(chart.Title))
            {
                sb.AppendFormat(
                    CultureInfo.InvariantCulture,
                    "<text x=\"{0:0.##}\" y=\"{1:0.##}\" font-family=\"{2}\" font-size=\"13\" font-weight=\"bold\" fill=\"#0F172A\" text-anchor=\"middle\">{3}</text>",
                    x + (w / 2.0), y + 20.0, safeFont, SecurityElement.Escape(chart.Title));
                topPad = 32.0;
            }

            double bottomPad = chart.HasLegend ? 38.0 : 24.0;
            double leftPad = (chart.Kind == ChartKind.Pie || chart.Kind == ChartKind.Doughnut || chart.Kind == ChartKind.Radar) ? 16.0 : 42.0;
            double rightPad = chart.Kind == ChartKind.Combo ? 42.0 : 16.0;
            double plotX = x + leftPad;
            double plotY = y + topPad;
            double plotW = Math.Max(40.0, w - leftPad - rightPad);
            double plotH = Math.Max(40.0, h - topPad - bottomPad);

            if (chart.Kind == ChartKind.Pie || chart.Kind == ChartKind.Doughnut)
            {
                AppendSvgPieChart(sb, chart.Series[0], plotX, plotY, plotW, plotH, safeFont, isDoughnut: chart.Kind == ChartKind.Doughnut);
            }
            else if (chart.Kind == ChartKind.Radar)
            {
                AppendSvgRadarChart(sb, chart, plotX, plotY, plotW, plotH);
            }
            else if (chart.Kind == ChartKind.Bar)
            {
                AppendSvgHorizontalBarChart(sb, chart, plotX, plotY, plotW, plotH, safeFont);
            }
            else
            {
                AppendSvgCartesianChart(sb, chart, plotX, plotY, plotW, plotH, safeFont);
            }

            if (chart.HasLegend)
            {
                double legendY = y + h - 10.0;
                double legendX = x + 16.0;
                var labels = (chart.Kind == ChartKind.Pie || chart.Kind == ChartKind.Doughnut)
                    ? chart.Series[0].Categories
                    : chart.Series.Select(s => s.Name).ToList();

                for (int i = 0; i < labels.Count; i++)
                {
                    string color = ChartPalette[i % ChartPalette.Length];
                    string lbl = string.IsNullOrWhiteSpace(labels[i]) ? $"Item {i + 1}" : labels[i];
                    if (legendX + 60.0 > x + w - 8.0) break;

                    sb.AppendFormat(
                        CultureInfo.InvariantCulture,
                        "<rect x=\"{0:0.##}\" y=\"{1:0.##}\" width=\"8\" height=\"8\" fill=\"{2}\"/><text x=\"{3:0.##}\" y=\"{4:0.##}\" font-family=\"{5}\" font-size=\"9\" fill=\"#475569\">{6}</text>",
                        legendX, legendY - 7.0, color, legendX + 11.0, legendY, safeFont, SecurityElement.Escape(lbl));
                    legendX += Math.Max(48.0, (lbl.Length * 5.5) + 22.0);
                }
            }

            sb.Append("</g>");
        }

        private static void AppendSvgPieChart(StringBuilder sb, ExtractedChartSeries series, double px, double py, double pw, double ph, string safeFont, bool isDoughnut = false)
        {
            double total = series.Values.Where(v => v > 0).Sum();
            if (total <= 0) return;

            double cx = px + (pw / 2.0);
            double cy = py + (ph / 2.0);
            double radius = Math.Max(12.0, (Math.Min(pw, ph) / 2.0) - 6.0);
            double angle = -Math.PI / 2.0;

            for (int i = 0; i < series.Values.Count; i++)
            {
                double val = series.Values[i];
                if (val <= 0) continue;
                double sweep = (val / total) * Math.PI * 2.0;
                double endAngle = angle + sweep;
                string color = ChartPalette[i % ChartPalette.Length];

                if (sweep >= (Math.PI * 2.0) - 1e-4)
                {
                    sb.AppendFormat(CultureInfo.InvariantCulture, "<circle cx=\"{0:0.##}\" cy=\"{1:0.##}\" r=\"{2:0.##}\" fill=\"{3}\"/>", cx, cy, radius, color);
                }
                else
                {
                    double x1 = cx + (radius * Math.Cos(angle));
                    double y1 = cy + (radius * Math.Sin(angle));
                    double x2 = cx + (radius * Math.Cos(endAngle));
                    double y2 = cy + (radius * Math.Sin(endAngle));
                    int largeArc = sweep > Math.PI ? 1 : 0;
                    sb.AppendFormat(
                        CultureInfo.InvariantCulture,
                        "<path d=\"M {0:0.##} {1:0.##} L {2:0.##} {3:0.##} A {4:0.##} {4:0.##} 0 {5} 1 {6:0.##} {7:0.##} Z\" fill=\"{8}\" stroke=\"#FFFFFF\" stroke-width=\"1\"/>",
                        cx, cy, x1, y1, radius, largeArc, x2, y2, color);
                }
                angle = endAngle;
            }

            if (isDoughnut)
            {
                sb.AppendFormat(CultureInfo.InvariantCulture,
                    "<circle cx=\"{0:0.##}\" cy=\"{1:0.##}\" r=\"{2:0.##}\" fill=\"#FFFFFF\"/>",
                    cx, cy, radius * 0.48);
            }
        }

        private static void AppendSvgRadarChart(StringBuilder sb, ExtractedChart chart, double px, double py, double pw, double ph)
        {
            int count = chart.Series.Max(s => s.Values.Count);
            if (count < 3) return;
            double maxVal = chart.Series.SelectMany(s => s.Values).DefaultIfEmpty(1).Max();
            if (maxVal <= 0) maxVal = 1.0;

            double cx = px + (pw / 2.0);
            double cy = py + (ph / 2.0);
            double radius = Math.Max(14.0, (Math.Min(pw, ph) / 2.0) - 10.0);

            for (int ring = 1; ring <= 3; ring++)
            {
                double rr = radius * ring / 3.0;
                var pts = new StringBuilder();
                for (int i = 0; i < count; i++)
                {
                    double a = -Math.PI / 2.0 + (Math.PI * 2.0 * i / count);
                    if (i > 0) pts.Append(' ');
                    pts.AppendFormat(CultureInfo.InvariantCulture, "{0:0.##},{1:0.##}", cx + (rr * Math.Cos(a)), cy + (rr * Math.Sin(a)));
                }
                sb.AppendFormat(CultureInfo.InvariantCulture, "<polygon points=\"{0}\" fill=\"none\" stroke=\"#CBD5E1\" stroke-width=\"0.75\"/>", pts);
            }

            for (int s = 0; s < chart.Series.Count; s++)
            {
                var ser = chart.Series[s];
                string color = ChartPalette[s % ChartPalette.Length];
                var pts = new StringBuilder();
                for (int i = 0; i < count; i++)
                {
                    double v = i < ser.Values.Count ? Math.Max(0, ser.Values[i]) : 0;
                    double rv = (v / maxVal) * radius;
                    double a = -Math.PI / 2.0 + (Math.PI * 2.0 * i / count);
                    if (i > 0) pts.Append(' ');
                    pts.AppendFormat(CultureInfo.InvariantCulture, "{0:0.##},{1:0.##}", cx + (rv * Math.Cos(a)), cy + (rv * Math.Sin(a)));
                }
                sb.AppendFormat(CultureInfo.InvariantCulture, "<polygon points=\"{0}\" fill=\"{1}\" fill-opacity=\"0.2\" stroke=\"{1}\" stroke-width=\"1.75\"/>", pts, color);
            }
        }

        private static void AppendSvgHorizontalBarChart(StringBuilder sb, ExtractedChart chart, double px, double py, double pw, double ph, string safeFont)
        {
            double maxVal = chart.Series.SelectMany(s => s.Values).DefaultIfEmpty(0).Max();
            if (maxVal <= 0) maxVal = 1.0;

            int catCount = chart.Series.Max(s => s.Values.Count);
            if (catCount == 0) return;

            // Axes
            sb.AppendFormat(CultureInfo.InvariantCulture,
                "<line x1=\"{0:0.##}\" y1=\"{1:0.##}\" x2=\"{0:0.##}\" y2=\"{2:0.##}\" stroke=\"#94A3B8\" stroke-width=\"1\"/>" +
                "<line x1=\"{0:0.##}\" y1=\"{2:0.##}\" x2=\"{3:0.##}\" y2=\"{2:0.##}\" stroke=\"#94A3B8\" stroke-width=\"1\"/>",
                px, py, py + ph, px + pw);

            double groupH = ph / catCount;
            double barH = Math.Max(3.0, (groupH * 0.72) / chart.Series.Count);
            var cats = chart.Series[0].Categories;

            for (int i = 0; i < catCount; i++)
            {
                double gy = py + (i * groupH) + (groupH * 0.14);
                string catLabel = i < cats.Count ? cats[i] : (i + 1).ToString(CultureInfo.InvariantCulture);
                sb.AppendFormat(CultureInfo.InvariantCulture,
                    "<text x=\"{0:0.##}\" y=\"{1:0.##}\" font-family=\"{2}\" font-size=\"8.5\" fill=\"#475569\" text-anchor=\"end\">{3}</text>",
                    px - 4.0, gy + (groupH * 0.45), safeFont, SecurityElement.Escape(catLabel));

                for (int s = 0; s < chart.Series.Count; s++)
                {
                    if (i >= chart.Series[s].Values.Count) continue;
                    double v = Math.Max(0, chart.Series[s].Values[i]);
                    double bw = (v / maxVal) * pw;
                    double by = gy + (s * barH);
                    sb.AppendFormat(CultureInfo.InvariantCulture,
                        "<rect x=\"{0:0.##}\" y=\"{1:0.##}\" width=\"{2:0.##}\" height=\"{3:0.##}\" fill=\"{4}\"/>",
                        px, by, bw, Math.Max(1.0, barH - 1.0), ChartPalette[s % ChartPalette.Length]);
                }
            }
        }

        private static void AppendSvgCartesianChart(StringBuilder sb, ExtractedChart chart, double px, double py, double pw, double ph, string safeFont)
        {
            double minVal = Math.Min(0.0, chart.Series.SelectMany(s => s.Values).DefaultIfEmpty(0).Min());
            double maxVal = Math.Max(0.0, chart.Series.SelectMany(s => s.Values).DefaultIfEmpty(1).Max());
            double span = maxVal - minVal;
            if (span < 1e-9) span = 1.0;

            // Horizontal gridlines + Y labels (4 ticks)
            for (int t = 0; t <= 4; t++)
            {
                double frac = t / 4.0;
                double gy = py + ph - (frac * ph);
                double tickVal = minVal + (frac * span);
                sb.AppendFormat(CultureInfo.InvariantCulture,
                    "<line x1=\"{0:0.##}\" y1=\"{1:0.##}\" x2=\"{2:0.##}\" y2=\"{1:0.##}\" stroke=\"#E2E8F0\" stroke-width=\"0.75\"/>" +
                    "<text x=\"{3:0.##}\" y=\"{4:0.##}\" font-family=\"{5}\" font-size=\"8\" fill=\"#64748B\" text-anchor=\"end\">{6:0.##}</text>",
                    px, gy, px + pw, px - 4.0, gy + 3.0, safeFont, tickVal);
            }

            // Axes
            sb.AppendFormat(CultureInfo.InvariantCulture,
                "<line x1=\"{0:0.##}\" y1=\"{1:0.##}\" x2=\"{0:0.##}\" y2=\"{2:0.##}\" stroke=\"#94A3B8\" stroke-width=\"1\"/>" +
                "<line x1=\"{0:0.##}\" y1=\"{2:0.##}\" x2=\"{3:0.##}\" y2=\"{2:0.##}\" stroke=\"#94A3B8\" stroke-width=\"1\"/>",
                px, py, py + ph, px + pw);

            int catCount = chart.Series.Max(s => s.Values.Count);
            if (catCount == 0) return;

            double zeroY = py + ph - ((0.0 - minVal) / span * ph);
            var cats = chart.Series[0].Categories;

            if (chart.Kind == ChartKind.Column || chart.Kind == ChartKind.Combo)
            {
                var primarySeries = chart.Series.Where(s => !s.IsSecondaryAxis).ToList();
                var secondarySeries = chart.Series.Where(s => s.IsSecondaryAxis).ToList();
                if (primarySeries.Count == 0) primarySeries = chart.Series;

                double pMin = Math.Min(0.0, primarySeries.SelectMany(s => s.Values).DefaultIfEmpty(0).Min());
                double pMax = Math.Max(0.0, primarySeries.SelectMany(s => s.Values).DefaultIfEmpty(1).Max());
                double pSpan = Math.Max(1e-9, pMax - pMin);
                double pZeroY = py + ph - ((0.0 - pMin) / pSpan * ph);

                double groupW = pw / catCount;
                double barW = Math.Max(3.0, (groupW * 0.72) / primarySeries.Count);
                for (int i = 0; i < catCount; i++)
                {
                    double gx = px + (i * groupW) + (groupW * 0.14);
                    string catLabel = i < cats.Count ? cats[i] : (i + 1).ToString(CultureInfo.InvariantCulture);
                    sb.AppendFormat(CultureInfo.InvariantCulture,
                        "<text x=\"{0:0.##}\" y=\"{1:0.##}\" font-family=\"{2}\" font-size=\"8\" fill=\"#475569\" text-anchor=\"middle\">{3}</text>",
                        px + ((i + 0.5) * groupW), py + ph + 11.0, safeFont, SecurityElement.Escape(catLabel));

                    for (int s = 0; s < primarySeries.Count; s++)
                    {
                        if (i >= primarySeries[s].Values.Count) continue;
                        double v = primarySeries[s].Values[i];
                        double vy = py + ph - ((v - pMin) / pSpan * ph);
                        double top = Math.Min(pZeroY, vy);
                        double bh = Math.Max(1.0, Math.Abs(pZeroY - vy));
                        double bx = gx + (s * barW);
                        sb.AppendFormat(CultureInfo.InvariantCulture,
                            "<rect x=\"{0:0.##}\" y=\"{1:0.##}\" width=\"{2:0.##}\" height=\"{3:0.##}\" fill=\"{4}\"/>",
                            bx, top, Math.Max(1.5, barW - 1.0), bh, ChartPalette[s % ChartPalette.Length]);

                        if (chart.ShowDataLabels)
                        {
                            sb.AppendFormat(CultureInfo.InvariantCulture,
                                "<text x=\"{0:0.##}\" y=\"{1:0.##}\" font-family=\"{2}\" font-size=\"7.5\" fill=\"#1E293B\" text-anchor=\"middle\">{3:0.##}</text>",
                                bx + (barW / 2.0), Math.Max(py + 8.0, top - 3.0), safeFont, v);
                        }
                    }
                }

                // Secondary Y-axis & line overlay for Combo charts
                if (secondarySeries.Count > 0)
                {
                    double sMin = Math.Min(0.0, secondarySeries.SelectMany(s => s.Values).DefaultIfEmpty(0).Min());
                    double sMax = Math.Max(0.0, secondarySeries.SelectMany(s => s.Values).DefaultIfEmpty(1).Max());
                    double sSpan = Math.Max(1e-9, sMax - sMin);

                    sb.AppendFormat(CultureInfo.InvariantCulture,
                        "<line x1=\"{0:0.##}\" y1=\"{1:0.##}\" x2=\"{0:0.##}\" y2=\"{2:0.##}\" stroke=\"#94A3B8\" stroke-width=\"1\"/>",
                        px + pw, py, py + ph);
                    for (int t = 0; t <= 4; t++)
                    {
                        double frac = t / 4.0;
                        double gy = py + ph - (frac * ph);
                        double tv = sMin + (frac * sSpan);
                        sb.AppendFormat(CultureInfo.InvariantCulture,
                            "<text x=\"{0:0.##}\" y=\"{1:0.##}\" font-family=\"{2}\" font-size=\"8\" fill=\"#64748B\" text-anchor=\"start\">{3:0.##}</text>",
                            px + pw + 4.0, gy + 3.0, safeFont, tv);
                    }

                    for (int s = 0; s < secondarySeries.Count; s++)
                    {
                        var ser = secondarySeries[s];
                        string color = ChartPalette[(primarySeries.Count + s) % ChartPalette.Length];
                        var pts = new StringBuilder();
                        for (int i = 0; i < ser.Values.Count; i++)
                        {
                            double cx = px + ((i + 0.5) * groupW);
                            double cy = py + ph - ((ser.Values[i] - sMin) / sSpan * ph);
                            if (i > 0) pts.Append(' ');
                            pts.AppendFormat(CultureInfo.InvariantCulture, "{0:0.##},{1:0.##}", cx, cy);
                        }
                        if (ser.Values.Count >= 2)
                        {
                            sb.AppendFormat(CultureInfo.InvariantCulture,
                                "<polyline points=\"{0}\" fill=\"none\" stroke=\"{1}\" stroke-width=\"2\" class=\"secondary-series\"/>",
                                pts, color);
                        }
                    }
                }

                // Linear trendline overlay on primary series
                if (primarySeries.Count > 0 && primarySeries[0].HasTrendline && primarySeries[0].Values.Count >= 2)
                {
                    var vals = primarySeries[0].Values;
                    int n = vals.Count;
                    double sx = 0, sy = 0, sxy = 0, sxx = 0;
                    for (int i = 0; i < n; i++) { sx += i; sy += vals[i]; sxy += i * vals[i]; sxx += i * i; }
                    double denom = (n * sxx) - (sx * sx);
                    if (Math.Abs(denom) > 1e-12)
                    {
                        double slope = ((n * sxy) - (sx * sy)) / denom;
                        double intercept = (sy - (slope * sx)) / n;
                        double tx1 = px + (0.5 * groupW);
                        double ty1 = py + ph - ((intercept - pMin) / pSpan * ph);
                        double tx2 = px + (((n - 1) + 0.5) * groupW);
                        double ty2 = py + ph - (((intercept + (slope * (n - 1))) - pMin) / pSpan * ph);
                        sb.AppendFormat(CultureInfo.InvariantCulture,
                            "<line x1=\"{0:0.##}\" y1=\"{1:0.##}\" x2=\"{2:0.##}\" y2=\"{3:0.##}\" stroke=\"#EF4444\" stroke-width=\"1.5\" stroke-dasharray=\"4,3\" class=\"trendline\"/>",
                            tx1, ty1, tx2, ty2);
                    }
                }
            }
            else if (chart.Kind == ChartKind.Scatter)
            {
                double minX = chart.Series.SelectMany(s => s.XValues).DefaultIfEmpty(0).Min();
                double maxX = chart.Series.SelectMany(s => s.XValues).DefaultIfEmpty(1).Max();
                double spanX = maxX - minX;
                if (spanX < 1e-9) spanX = 1.0;

                for (int s = 0; s < chart.Series.Count; s++)
                {
                    string color = ChartPalette[s % ChartPalette.Length];
                    var ser = chart.Series[s];
                    int count = Math.Min(ser.XValues.Count, ser.Values.Count);
                    for (int i = 0; i < count; i++)
                    {
                        double cx = px + ((ser.XValues[i] - minX) / spanX * pw);
                        double cy = py + ph - ((ser.Values[i] - minVal) / span * ph);
                        sb.AppendFormat(CultureInfo.InvariantCulture,
                            "<circle cx=\"{0:0.##}\" cy=\"{1:0.##}\" r=\"3\" fill=\"{2}\"/>",
                            cx, cy, color);
                    }
                }
            }
            else
            {
                // Line or Area
                for (int i = 0; i < catCount; i++)
                {
                    double cx = catCount == 1 ? px + (pw / 2.0) : px + (pw * i / (catCount - 1));
                    string catLabel = i < cats.Count ? cats[i] : (i + 1).ToString(CultureInfo.InvariantCulture);
                    sb.AppendFormat(CultureInfo.InvariantCulture,
                        "<text x=\"{0:0.##}\" y=\"{1:0.##}\" font-family=\"{2}\" font-size=\"8\" fill=\"#475569\" text-anchor=\"middle\">{3}</text>",
                        cx, py + ph + 11.0, safeFont, SecurityElement.Escape(catLabel));
                }

                for (int s = 0; s < chart.Series.Count; s++)
                {
                    var ser = chart.Series[s];
                    if (ser.Values.Count == 0) continue;
                    string color = ChartPalette[s % ChartPalette.Length];
                    var pts = new StringBuilder();
                    for (int i = 0; i < ser.Values.Count; i++)
                    {
                        double cx = catCount == 1 ? px + (pw / 2.0) : px + (pw * i / (catCount - 1));
                        double cy = py + ph - ((ser.Values[i] - minVal) / span * ph);
                        if (i > 0) pts.Append(' ');
                        pts.AppendFormat(CultureInfo.InvariantCulture, "{0:0.##},{1:0.##}", cx, cy);
                    }

                    if (chart.Kind == ChartKind.Area && ser.Values.Count >= 2)
                    {
                        double firstX = px;
                        double lastX = px + (pw * (ser.Values.Count - 1) / Math.Max(1, catCount - 1));
                        sb.AppendFormat(CultureInfo.InvariantCulture,
                            "<polygon points=\"{0:0.##},{1:0.##} {2} {3:0.##},{1:0.##}\" fill=\"{4}\" fill-opacity=\"0.28\"/>",
                            firstX, zeroY, pts, lastX, color);
                    }

                    sb.AppendFormat(CultureInfo.InvariantCulture,
                        "<polyline points=\"{0}\" fill=\"none\" stroke=\"{1}\" stroke-width=\"2\"/>",
                        pts, color);
                }
            }
        }

        private static void AppendEmbeddedImages(
            StringBuilder sb,
            XSSFSheet xssfSheet,
            int firstRow, int lastRow, int firstCol, int lastCol,
            double[] colX, double[] rowY)
        {
            if (xssfSheet.DrawingPatriarch is not XSSFDrawing drawing) return;
            var shapes = drawing.GetShapes();
            if (shapes == null || shapes.Count == 0) return;

            foreach (var shape in shapes)
            {
                if (shape is not XSSFPicture pic) continue;
                var picData = pic.PictureData;
                if (picData?.Data == null || picData.Data.Length == 0) continue;

                var anchor = pic.ClientAnchor;
                if (anchor == null) continue;

                int c1 = Math.Max(firstCol, Math.Min(lastCol, anchor.Col1));
                int c2 = Math.Max(c1 + 1, Math.Min(lastCol + 1, anchor.Col2));
                int r1 = Math.Max(firstRow, Math.Min(lastRow, anchor.Row1));
                int r2 = Math.Max(r1 + 1, Math.Min(lastRow + 1, anchor.Row2));

                double x = colX[c1 - firstCol];
                double y = rowY[r1 - firstRow];
                double w = Math.Max(16, colX[c2 - firstCol] - x);
                double h = Math.Max(16, rowY[r2 - firstRow] - y);

                string mime = picData.MimeType;
                if (string.IsNullOrWhiteSpace(mime)) mime = "image/png";
                string b64 = Convert.ToBase64String(picData.Data);

                sb.AppendFormat(
                    CultureInfo.InvariantCulture,
                    "<image x=\"{0:0.##}\" y=\"{1:0.##}\" width=\"{2:0.##}\" height=\"{3:0.##}\" preserveAspectRatio=\"xMidYMid meet\" href=\"data:{4};base64,{5}\"/>",
                    x, y, w, h, SecurityElement.Escape(mime), b64);
            }
        }

        private static void AppendBorderLine(StringBuilder sb, double x1, double y1, double x2, double y2, BorderStyle style)
        {
            double strokeWidth = style switch
            {
                BorderStyle.Thick => 2.2,
                BorderStyle.Medium => 1.5,
                _ => 1.0
            };
            string dash = (style == BorderStyle.Dashed || style == BorderStyle.Dotted) ? " stroke-dasharray=\"3,2\"" : string.Empty;
            sb.AppendFormat(
                CultureInfo.InvariantCulture,
                "<line x1=\"{0:0.##}\" y1=\"{1:0.##}\" x2=\"{2:0.##}\" y2=\"{3:0.##}\" stroke=\"#334155\" stroke-width=\"{4:0.##}\"{5}/>",
                x1, y1, x2, y2, strokeWidth, dash);
        }

        private static double GetColumnWidthPx(ISheet sheet, int col)
        {
            try
            {
                double px = sheet.GetColumnWidthInPixels(col);
                return px > 0 ? px : 64.0;
            }
            catch
            {
                return 64.0;
            }
        }

        private static double GetRowHeightPx(ISheet sheet, IRow? row)
        {
            float pts = row != null && row.HeightInPoints > 0 ? row.HeightInPoints : sheet.DefaultRowHeightInPoints;
            if (pts <= 0) pts = 15f;
            return pts * 96.0 / 72.0;
        }

        private static string FormatCellText(ICell cell, DataFormatter formatter)
        {
            if (cell.CellType == CellType.Formula)
            {
                return cell.CachedFormulaResultType switch
                {
                    CellType.Numeric => formatter.FormatRawCellContents(cell.NumericCellValue, cell.CellStyle?.DataFormat ?? 0, cell.CellStyle?.GetDataFormatString() ?? "General"),
                    CellType.String => cell.StringCellValue ?? string.Empty,
                    CellType.Boolean => cell.BooleanCellValue ? "TRUE" : "FALSE",
                    CellType.Error => FormulaError.ForInt(cell.ErrorCellValue).String,
                    _ => string.Empty
                };
            }
            return formatter.FormatCellValue(cell);
        }

        private static bool TryGetFillHex(IWorkbook workbook, ICellStyle style, out string hex)
        {
            hex = string.Empty;
            if (style is XSSFCellStyle xssfStyle)
            {
                var c = xssfStyle.FillForegroundXSSFColor;
                if (c?.RGB is { Length: >= 3 } rgb)
                {
                    int o = rgb.Length == 4 ? 1 : 0;
                    hex = $"#{rgb[o]:X2}{rgb[o + 1]:X2}{rgb[o + 2]:X2}";
                    return true;
                }
            }
            else if (workbook is HSSFWorkbook hssfWb)
            {
                var c = hssfWb.GetCustomPalette().GetColor(style.FillForegroundColor);
                if (c?.RGB is { Length: 3 } rgb)
                {
                    hex = $"#{rgb[0]:X2}{rgb[1]:X2}{rgb[2]:X2}";
                    return true;
                }
            }
            return false;
        }

        private static bool TryGetFontHex(IWorkbook workbook, IFont font, out string hex)
        {
            hex = string.Empty;
            if (font is XSSFFont xssfFont)
            {
                var c = xssfFont.GetXSSFColor();
                if (c?.RGB is { Length: >= 3 } rgb)
                {
                    int o = rgb.Length == 4 ? 1 : 0;
                    hex = $"#{rgb[o]:X2}{rgb[o + 1]:X2}{rgb[o + 2]:X2}";
                    return true;
                }
            }
            else if (workbook is HSSFWorkbook hssfWb)
            {
                var c = hssfWb.GetCustomPalette().GetColor(font.Color);
                if (c?.RGB is { Length: 3 } rgb)
                {
                    hex = $"#{rgb[0]:X2}{rgb[1]:X2}{rgb[2]:X2}";
                    return true;
                }
            }
            return false;
        }

        private static void TryEvaluateAll(IWorkbook workbook)
        {
            try
            {
                workbook.GetCreationHelper().CreateFormulaEvaluator().EvaluateAll();
            }
            catch
            {
                // Best-effort evaluation; fall back to cached values
            }
        }
    }
}
