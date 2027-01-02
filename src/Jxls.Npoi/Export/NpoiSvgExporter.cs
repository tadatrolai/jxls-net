using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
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

            sb.Append("</svg>");
            return sb.ToString();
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
