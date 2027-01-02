using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using NPOI.HSSF.UserModel;
using NPOI.HSSF.Util;
using NPOI.SS.UserModel;
using NPOI.SS.Util;
using NPOI.XSSF.UserModel;

namespace Jxls.Npoi.Pdf.Raster
{
    /// <summary>
    /// Options for pure-managed Excel-to-PNG sheet rasterization via <see cref="NpoiPngRasterizer"/>.
    /// </summary>
    public sealed class PngRasterOptions
    {
        /// <summary>Optional target sheet name. When <c>null</c>, renders the first visible sheet.</summary>
        public string? SheetName { get; set; }

        /// <summary>Pixel scale multiplier (e.g. <c>1.0</c> = standard 96 DPI, <c>2.0</c> = HiDPI). Defaults to <c>1.0</c>.</summary>
        public float Scale { get; set; } = 1.0f;

        /// <summary>Outer padding around the rendered worksheet in pixels. Defaults to <c>12</c>.</summary>
        public int PaddingPx { get; set; } = 12;

        /// <summary>Draws light gray gridlines around cells without explicit borders. Defaults to <c>true</c>.</summary>
        public bool ShowGridlines { get; set; } = true;

        /// <summary>Renders Conditional Formatting DataBars inside numeric cells. Defaults to <c>true</c>.</summary>
        public bool IncludeDataBars { get; set; } = true;

        /// <summary>Maximum image width in pixels (safety cap against huge sheets). Defaults to <c>4096</c>.</summary>
        public int MaxWidthPx { get; set; } = 4096;

        /// <summary>Maximum image height in pixels (safety cap against huge sheets). Defaults to <c>4096</c>.</summary>
        public int MaxHeightPx { get; set; } = 4096;

        /// <summary>Evaluates workbook formulas before rendering. Defaults to <c>true</c>.</summary>
        public bool EvaluateFormulas { get; set; } = true;
    }

    /// <summary>
    /// 100% pure-managed Excel worksheet-to-PNG rasterizer (zero SkiaSharp, zero <c>System.Drawing</c>,
    /// zero <c>libgdiplus</c>). Renders cell backgrounds, borders, gridlines, merged regions, aligned text,
    /// and DataBars directly into a valid RGBA PNG byte array on Windows, Linux, macOS, and Docker.
    /// </summary>
    public static class NpoiPngRasterizer
    {
        /// <summary>Renders an Excel stream (<c>.xlsx</c>/<c>.xls</c>) to a PNG byte array.</summary>
        public static byte[] RenderToPng(Stream excelStream, PngRasterOptions? options = null)
        {
            if (excelStream == null) throw new ArgumentNullException(nameof(excelStream));
            using var workbook = WorkbookFactory.Create(excelStream);
            return RenderToPng(workbook, options);
        }

        /// <summary>Renders all visible sheets in an NPOI <see cref="IWorkbook"/> to a dictionary of PNG byte arrays.</summary>
        public static Dictionary<string, byte[]> RenderAllSheetsToPng(IWorkbook workbook, PngRasterOptions? options = null)
        {
            if (workbook == null) throw new ArgumentNullException(nameof(workbook));
            var result = new Dictionary<string, byte[]>(StringComparer.OrdinalIgnoreCase);
            for (int i = 0; i < workbook.NumberOfSheets; i++)
            {
                if (workbook.IsSheetHidden(i) || workbook.IsSheetVeryHidden(i)) continue;
                var sheet = workbook.GetSheetAt(i);
                if (sheet == null) continue;
                var perSheetOpts = new PngRasterOptions
                {
                    SheetName = sheet.SheetName,
                    Scale = options?.Scale ?? 1.0f,
                    PaddingPx = options?.PaddingPx ?? 12,
                    ShowGridlines = options?.ShowGridlines ?? true,
                    IncludeDataBars = options?.IncludeDataBars ?? true,
                    MaxWidthPx = options?.MaxWidthPx ?? 4096,
                    MaxHeightPx = options?.MaxHeightPx ?? 4096,
                    EvaluateFormulas = i == 0 && (options?.EvaluateFormulas ?? true)
                };
                result[sheet.SheetName] = RenderToPng(workbook, perSheetOpts);
            }
            return result;
        }

        /// <summary>Renders the target worksheet of an NPOI <see cref="IWorkbook"/> to a PNG byte array.</summary>
        public static byte[] RenderToPng(IWorkbook workbook, PngRasterOptions? options = null)
        {
            if (workbook == null) throw new ArgumentNullException(nameof(workbook));
            options ??= new PngRasterOptions();

            if (options.EvaluateFormulas)
            {
                try
                {
                    workbook.GetCreationHelper().CreateFormulaEvaluator().EvaluateAll();
                }
                catch
                {
                    // Best-effort evaluation
                }
            }

            ISheet? sheet = !string.IsNullOrWhiteSpace(options.SheetName)
                ? workbook.GetSheet(options.SheetName!)
                : (workbook.NumberOfSheets > 0 ? workbook.GetSheetAt(0) : null);

            if (sheet == null)
            {
                byte[] blank = CreateWhiteCanvas(120, 60);
                return PureManagedPngEncoder.EncodeRgba(120, 60, blank);
            }

            float scale = Math.Max(0.5f, Math.Min(4.0f, options.Scale));
            int pad = Math.Max(0, options.PaddingPx);

            int firstRow = Math.Max(0, sheet.FirstRowNum);
            int lastRow = sheet.LastRowNum;
            int maxCol = 0;
            for (int r = firstRow; r <= lastRow; r++)
            {
                var row = sheet.GetRow(r);
                if (row != null && row.LastCellNum > maxCol) maxCol = row.LastCellNum;
            }

            if (maxCol == 0 || lastRow < firstRow)
            {
                byte[] blank = CreateWhiteCanvas(200, 80);
                return PureManagedPngEncoder.EncodeRgba(200, 80, blank);
            }

            var mergedOrigins = new Dictionary<(int Row, int Col), CellRangeAddress>();
            var mergedCovered = new HashSet<(int Row, int Col)>();
            for (int m = 0; m < sheet.NumMergedRegions; m++)
            {
                var reg = sheet.GetMergedRegion(m);
                if (reg == null) continue;
                mergedOrigins[(reg.FirstRow, reg.FirstColumn)] = reg;
                if (reg.LastColumn + 1 > maxCol) maxCol = reg.LastColumn + 1;
                for (int mr = reg.FirstRow; mr <= reg.LastRow; mr++)
                {
                    for (int mc = reg.FirstColumn; mc <= reg.LastColumn; mc++)
                    {
                        if (mr != reg.FirstRow || mc != reg.FirstColumn)
                        {
                            mergedCovered.Add((mr, mc));
                        }
                    }
                }
            }

            int[] colW = new int[maxCol];
            int[] colX = new int[maxCol + 1];
            colX[0] = pad;
            for (int c = 0; c < maxCol; c++)
            {
                float px = (float)sheet.GetColumnWidthInPixels(c);
                int w = Math.Max(24, (int)Math.Round((px > 0 ? px : 64f) * scale));
                colW[c] = w;
                colX[c + 1] = colX[c] + w;
            }

            int rowCount = (lastRow - firstRow) + 1;
            int[] rowH = new int[rowCount];
            int[] rowY = new int[rowCount + 1];
            rowY[0] = pad;
            for (int i = 0; i < rowCount; i++)
            {
                var row = sheet.GetRow(firstRow + i);
                float pt = row != null && row.HeightInPoints > 0
                    ? row.HeightInPoints
                    : (sheet.DefaultRowHeightInPoints > 0 ? sheet.DefaultRowHeightInPoints : 15f);
                int h = Math.Max(16, (int)Math.Round(pt * (96f / 72f) * scale));
                rowH[i] = h;
                rowY[i + 1] = rowY[i] + h;
            }

            int imgW = Math.Min(options.MaxWidthPx, Math.Max(64, colX[maxCol] + pad));
            int imgH = Math.Min(options.MaxHeightPx, Math.Max(48, rowY[rowCount] + pad));
            byte[] rgba = CreateWhiteCanvas(imgW, imgH);

            var dataBars = options.IncludeDataBars
                ? ExtractDataBars(sheet)
                : new Dictionary<(int Row, int Col), (float Fraction, byte R, byte G, byte B)>();

            var formatter = new DataFormatter(CultureInfo.InvariantCulture);
            int textScale = Math.Max(1, (int)Math.Round(scale));

            for (int i = 0; i < rowCount; i++)
            {
                int r = firstRow + i;
                int y = rowY[i];
                if (y >= imgH) break;
                var row = sheet.GetRow(r);

                for (int c = 0; c < maxCol; c++)
                {
                    if (mergedCovered.Contains((r, c))) continue;
                    int x = colX[c];
                    if (x >= imgW) break;

                    int w = colW[c];
                    int h = rowH[i];
                    if (mergedOrigins.TryGetValue((r, c), out var reg))
                    {
                        int endC = Math.Min(reg.LastColumn, maxCol - 1);
                        int endRi = Math.Min(reg.LastRow - firstRow, rowCount - 1);
                        w = colX[endC + 1] - x;
                        h = rowY[endRi + 1] - y;
                    }

                    var cell = row?.GetCell(c);
                    var style = cell?.CellStyle;

                    // 1. Background fill
                    if (style != null && style.FillPattern == FillPattern.SolidForeground &&
                        TryGetFillRgb(workbook, style, out byte fr, out byte fg, out byte fb))
                    {
                        FillRect(rgba, imgW, imgH, x, y, w, h, fr, fg, fb);
                    }

                    // 2. DataBar
                    if (dataBars.TryGetValue((r, c), out var db) && db.Fraction > 0f)
                    {
                        int bw = Math.Max(2, (int)Math.Round((w - 4) * db.Fraction));
                        FillRect(rgba, imgW, imgH, x + 2, y + 2, bw, Math.Max(2, h - 4), db.R, db.G, db.B);
                    }

                    // 3. Borders / Gridlines
                    bool hasTop = style != null && style.BorderTop != BorderStyle.None;
                    bool hasBottom = style != null && style.BorderBottom != BorderStyle.None;
                    bool hasLeft = style != null && style.BorderLeft != BorderStyle.None;
                    bool hasRight = style != null && style.BorderRight != BorderStyle.None;

                    if (hasTop || options.ShowGridlines)
                        FillRect(rgba, imgW, imgH, x, y, w, hasTop ? 1 : 1, hasTop ? (byte)45 : (byte)220, hasTop ? (byte)45 : (byte)220, hasTop ? (byte)45 : (byte)220);
                    if (hasBottom || options.ShowGridlines)
                        FillRect(rgba, imgW, imgH, x, y + h - 1, w, 1, hasBottom ? (byte)45 : (byte)220, hasBottom ? (byte)45 : (byte)220, hasBottom ? (byte)45 : (byte)220);
                    if (hasLeft || options.ShowGridlines)
                        FillRect(rgba, imgW, imgH, x, y, 1, h, hasLeft ? (byte)45 : (byte)220, hasLeft ? (byte)45 : (byte)220, hasLeft ? (byte)45 : (byte)220);
                    if (hasRight || options.ShowGridlines)
                        FillRect(rgba, imgW, imgH, x + w - 1, y, 1, h, hasRight ? (byte)45 : (byte)220, hasRight ? (byte)45 : (byte)220, hasRight ? (byte)45 : (byte)220);

                    // 4. Text
                    if (cell != null)
                    {
                        string text = FormatCellText(cell, formatter);
                        if (!string.IsNullOrEmpty(text))
                        {
                            string ascii = BitmapFont5x7.NormalizeToAscii(text);
                            var font = style != null ? workbook.GetFontAt(style.FontIndex) : null;
                            GetFontRgb(workbook, font, out byte tr, out byte tg, out byte tb);
                            bool bold = font?.IsBold ?? false;

                            int textW = ascii.Length * BitmapFont5x7.CharAdvance * textScale;
                            int textH = BitmapFont5x7.GlyphHeight * textScale;
                            int ty = y + Math.Max(2, (h - textH) / 2);

                            var align = ResolveAlignment(cell, style);
                            int tx = align switch
                            {
                                HorizontalAlignment.Right => Math.Max(x + 3, x + w - 3 - textW),
                                HorizontalAlignment.Center => Math.Max(x + 3, x + ((w - textW) / 2)),
                                _ => x + 4
                            };

                            DrawText(rgba, imgW, imgH, ascii, tx, ty, textScale, bold, tr, tg, tb, x + 1, y + 1, x + w - 1, y + h - 1);
                        }
                    }
                }
            }

            return PureManagedPngEncoder.EncodeRgba(imgW, imgH, rgba);
        }

        private static byte[] CreateWhiteCanvas(int width, int height)
        {
            byte[] rgba = new byte[width * height * 4];
            for (int i = 0; i < rgba.Length; i++) rgba[i] = 255;
            return rgba;
        }

        private static void FillRect(byte[] rgba, int imgW, int imgH, int x, int y, int w, int h, byte r, byte g, byte b)
        {
            int x0 = Math.Max(0, x);
            int y0 = Math.Max(0, y);
            int x1 = Math.Min(imgW, x + w);
            int y1 = Math.Min(imgH, y + h);
            for (int py = y0; py < y1; py++)
            {
                int rowOff = py * imgW * 4;
                for (int px = x0; px < x1; px++)
                {
                    int off = rowOff + (px * 4);
                    rgba[off] = r;
                    rgba[off + 1] = g;
                    rgba[off + 2] = b;
                    rgba[off + 3] = 255;
                }
            }
        }

        private static void DrawText(
            byte[] rgba,
            int imgW,
            int imgH,
            string text,
            int startX,
            int startY,
            int scale,
            bool bold,
            byte r,
            byte g,
            byte b,
            int clipX0,
            int clipY0,
            int clipX1,
            int clipY1)
        {
            int cx = startX;
            for (int i = 0; i < text.Length; i++)
            {
                if (cx >= clipX1) break;
                byte[] glyph = BitmapFont5x7.GetGlyph(text[i]);
                for (int gy = 0; gy < BitmapFont5x7.GlyphHeight; gy++)
                {
                    byte bits = glyph[gy];
                    for (int gx = 0; gx < BitmapFont5x7.GlyphWidth; gx++)
                    {
                        if ((bits & (1 << (4 - gx))) == 0) continue;
                        int px = cx + (gx * scale);
                        int py = startY + (gy * scale);
                        SetClippedBlock(rgba, imgW, imgH, px, py, scale, scale, r, g, b, clipX0, clipY0, clipX1, clipY1);
                        if (bold)
                        {
                            SetClippedBlock(rgba, imgW, imgH, px + 1, py, scale, scale, r, g, b, clipX0, clipY0, clipX1, clipY1);
                        }
                    }
                }
                cx += BitmapFont5x7.CharAdvance * scale;
            }
        }

        private static void SetClippedBlock(
            byte[] rgba,
            int imgW,
            int imgH,
            int x,
            int y,
            int w,
            int h,
            byte r,
            byte g,
            byte b,
            int clipX0,
            int clipY0,
            int clipX1,
            int clipY1)
        {
            int x0 = Math.Max(Math.Max(0, clipX0), x);
            int y0 = Math.Max(Math.Max(0, clipY0), y);
            int x1 = Math.Min(Math.Min(imgW, clipX1), x + w);
            int y1 = Math.Min(Math.Min(imgH, clipY1), y + h);
            for (int py = y0; py < y1; py++)
            {
                int rowOff = py * imgW * 4;
                for (int px = x0; px < x1; px++)
                {
                    int off = rowOff + (px * 4);
                    rgba[off] = r;
                    rgba[off + 1] = g;
                    rgba[off + 2] = b;
                    rgba[off + 3] = 255;
                }
            }
        }

        private static string FormatCellText(ICell cell, DataFormatter formatter)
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

        private static HorizontalAlignment ResolveAlignment(ICell cell, ICellStyle? style)
        {
            if (style != null && style.Alignment != HorizontalAlignment.General) return style.Alignment;
            if (cell.CellType == CellType.Numeric ||
                (cell.CellType == CellType.Formula && cell.CachedFormulaResultType == CellType.Numeric))
            {
                return HorizontalAlignment.Right;
            }
            return HorizontalAlignment.Left;
        }

        private static bool TryGetFillRgb(IWorkbook workbook, ICellStyle style, out byte r, out byte g, out byte b)
        {
            r = g = b = 255;
            if (style.FillForegroundColorColor is XSSFColor xssf && xssf.RGB != null && xssf.RGB.Length >= 3)
            {
                int off = xssf.RGB.Length == 4 ? 1 : 0;
                r = xssf.RGB[off];
                g = xssf.RGB[off + 1];
                b = xssf.RGB[off + 2];
                return true;
            }
            if (workbook is HSSFWorkbook hssf)
            {
                var rgb = hssf.GetCustomPalette().GetColor(style.FillForegroundColor)?.GetTriplet();
                if (rgb != null && rgb.Length == 3)
                {
                    r = rgb[0]; g = rgb[1]; b = rgb[2];
                    return true;
                }
            }
            else if (style.FillForegroundColor != IndexedColors.Automatic.Index && style.FillForegroundColor > 0)
            {
                if (HSSFColor.GetIndexHash().TryGetValue(style.FillForegroundColor, out var mapped))
                {
                    var rgb = mapped?.GetTriplet();
                    if (rgb != null && rgb.Length == 3)
                    {
                        r = rgb[0]; g = rgb[1]; b = rgb[2];
                        return true;
                    }
                }
            }
            return false;
        }

        private static void GetFontRgb(IWorkbook workbook, IFont? font, out byte r, out byte g, out byte b)
        {
            r = g = b = 24;
            if (font == null) return;
            if (font is XSSFFont xf)
            {
                var xc = xf.GetXSSFColor();
                if (xc?.RGB != null && xc.RGB.Length >= 3)
                {
                    int off = xc.RGB.Length == 4 ? 1 : 0;
                    r = xc.RGB[off]; g = xc.RGB[off + 1]; b = xc.RGB[off + 2];
                    return;
                }
            }
            if (font.Color == IndexedColors.White.Index)
            {
                r = g = b = 255;
            }
        }

        private static Dictionary<(int Row, int Col), (float Fraction, byte R, byte G, byte B)> ExtractDataBars(ISheet sheet)
        {
            var result = new Dictionary<(int Row, int Col), (float Fraction, byte R, byte G, byte B)>();
            try
            {
                var scf = sheet.SheetConditionalFormatting;
                if (scf == null) return result;
                for (int i = 0; i < scf.NumConditionalFormattings; i++)
                {
                    var cf = scf.GetConditionalFormattingAt(i);
                    if (cf == null) continue;
                    var ranges = cf.GetFormattingRanges();
                    if (ranges == null || ranges.Length == 0) continue;

                    for (int ri = 0; ri < cf.NumberOfRules; ri++)
                    {
                        var db = cf.GetRule(ri)?.DataBarFormatting;
                        if (db == null) continue;

                        byte dr = 99, dg = 142, dbCol = 198;
                        if (db.Color is XSSFColor xc && xc.RGB != null && xc.RGB.Length >= 3)
                        {
                            int off = xc.RGB.Length == 4 ? 1 : 0;
                            dr = xc.RGB[off]; dg = xc.RGB[off + 1]; dbCol = xc.RGB[off + 2];
                        }

                        var vals = new List<(int Row, int Col, double Val)>();
                        double minV = double.MaxValue, maxV = double.MinValue;
                        foreach (var reg in ranges)
                        {
                            for (int r = reg.FirstRow; r <= reg.LastRow; r++)
                            {
                                var row = sheet.GetRow(r);
                                if (row == null) continue;
                                for (int c = reg.FirstColumn; c <= reg.LastColumn; c++)
                                {
                                    var cell = row.GetCell(c);
                                    if (cell == null) continue;
                                    if (cell.CellType == CellType.Numeric ||
                                        (cell.CellType == CellType.Formula && cell.CachedFormulaResultType == CellType.Numeric))
                                    {
                                        double v = cell.NumericCellValue;
                                        vals.Add((r, c, v));
                                        if (v < minV) minV = v;
                                        if (v > maxV) maxV = v;
                                    }
                                }
                            }
                        }

                        double baseMin = Math.Min(0.0, minV);
                        double span = maxV - baseMin;
                        if (span <= 1e-9) span = 1.0;

                        foreach (var item in vals)
                        {
                            float frac = (float)Math.Max(0.05, Math.Min(1.0, (item.Val - baseMin) / span));
                            result[(item.Row, item.Col)] = (frac, dr, dg, dbCol);
                        }
                    }
                }
            }
            catch
            {
                // Best-effort DataBars
            }
            return result;
        }
    }
}
