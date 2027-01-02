using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using Jxls.Npoi.Pdf.Internal;
using NPOI.HSSF.UserModel;
using NPOI.HSSF.Util;
using NPOI.SS.UserModel;
using NPOI.SS.Util;
using NPOI.XSSF.UserModel;

namespace Jxls.Npoi.Pdf
{
    /// <summary>
    /// Pure-managed, cross-platform Excel-to-PDF exporter for NPOI <see cref="IWorkbook"/> instances.
    /// Zero native or <c>System.Drawing</c> dependencies; works on Windows, Linux, macOS, and Docker.
    /// </summary>
    public static class NpoiPdfExporter
    {
        /// <summary>
        /// Exports an Excel stream (<c>.xlsx</c> / <c>.xls</c>) to a PDF stream.
        /// </summary>
        public static void Export(Stream excelStream, Stream pdfOutputStream, PdfExportOptions? options = null)
        {
            if (excelStream == null) throw new ArgumentNullException(nameof(excelStream));
            if (pdfOutputStream == null) throw new ArgumentNullException(nameof(pdfOutputStream));

            using var workbook = WorkbookFactory.Create(excelStream);
            Export(workbook, pdfOutputStream, options);
        }

        /// <summary>
        /// Exports an Excel stream to a PDF byte array.
        /// </summary>
        public static byte[] ExportToBytes(Stream excelStream, PdfExportOptions? options = null)
        {
            using var ms = new MemoryStream();
            Export(excelStream, ms, options);
            return ms.ToArray();
        }

        /// <summary>
        /// Exports an NPOI <see cref="IWorkbook"/> to a PDF byte array.
        /// </summary>
        public static byte[] ExportToBytes(IWorkbook workbook, PdfExportOptions? options = null)
        {
            using var ms = new MemoryStream();
            Export(workbook, ms, options);
            return ms.ToArray();
        }

        /// <summary>
        /// Exports an NPOI <see cref="IWorkbook"/> to a PDF stream.
        /// </summary>
        public static void Export(IWorkbook workbook, Stream pdfOutputStream, PdfExportOptions? options = null)
        {
            if (workbook == null) throw new ArgumentNullException(nameof(workbook));
            if (pdfOutputStream == null) throw new ArgumentNullException(nameof(pdfOutputStream));

            options ??= new PdfExportOptions();

            if (options.EvaluateFormulas)
            {
                try
                {
                    workbook.GetCreationHelper().CreateFormulaEvaluator().EvaluateAll();
                }
                catch
                {
                    // Best-effort formula evaluation; fall back to cached values if any custom function fails
                }
            }

            var formatter = new DataFormatter(CultureInfo.InvariantCulture);
            bool explicitCustomFont = !string.IsNullOrWhiteSpace(options.FontFilePath) || options.FontStream != null;
            TrueTypeFontData? unicodeFont = ResolveUnicodeFont(options);
            var writer = new PdfDocumentWriter(options.CompressStreams, unicodeFont, forceUnicodeForAscii: explicitCustomFont);

            var targetSheets = ResolveTargetSheets(workbook, options);
            var pageSheets = new List<ISheet>();
            foreach (var sheet in targetSheets)
            {
                int before = writer.PageCount;
                RenderSheet(workbook, sheet, formatter, writer, options);
                for (int p = before; p < writer.PageCount; p++)
                {
                    pageSheets.Add(sheet);
                }
            }

            int total = writer.PageCount;
            if (total > 0)
            {
                for (int i = 0; i < total; i++)
                {
                    var page = writer.GetPage(i);
                    ISheet? ownerSheet = i < pageSheets.Count ? pageSheets[i] : null;

                    if (!string.IsNullOrWhiteSpace(options.WatermarkText))
                    {
                        page.DrawDiagonalWatermark(options.WatermarkText!);
                    }

                    if (options.IncludeHeaderFooter && ownerSheet != null)
                    {
                        DrawHeaderFooter(page, ownerSheet, i + 1, total, options);
                    }

                    if (options.ShowPageNumbers)
                    {
                        string label = $"Page {i + 1} of {total}";
                        float textW = page.MeasureTextWidth(label, 8f, bold: false);
                        float x = (page.WidthPt - textW) / 2f;
                        float y = page.HeightPt - (options.MarginBottomPt * 0.45f);
                        page.DrawUnclippedText(label, x, y, isBold: false, isItalic: false, 8f, 0.45f, 0.45f, 0.45f);
                    }
                }
            }

            writer.WriteTo(pdfOutputStream);
        }

        private static TrueTypeFontData? ResolveUnicodeFont(PdfExportOptions options)
        {
            if (!string.IsNullOrWhiteSpace(options.FontFilePath))
            {
                var loaded = TrueTypeFontData.TryLoadFromFile(options.FontFilePath!);
                if (loaded != null) return loaded;
            }

            if (options.FontStream != null)
            {
                var loaded = TrueTypeFontData.TryLoadFromStream(options.FontStream);
                if (loaded != null) return loaded;
            }

            if (options.AutoDiscoverSystemUnicodeFont)
            {
                return TrueTypeFontData.TryDiscoverSystemUnicodeFont();
            }

            return null;
        }

        private static void DrawHeaderFooter(PdfPage page, ISheet sheet, int pageNum, int totalPages, PdfExportOptions options)
        {
            const float hfSize = 8f;
            float headerY = Math.Max(12f, options.MarginTopPt * 0.55f);
            float footerY = page.HeightPt - Math.Max(10f, options.MarginBottomPt * 0.45f);

            if (sheet.Header != null)
            {
                DrawHeaderFooterBand(page, sheet.Header.Left, sheet.Header.Center, sheet.Header.Right, headerY, hfSize, pageNum, totalPages, options);
            }
            if (sheet.Footer != null)
            {
                DrawHeaderFooterBand(page, sheet.Footer.Left, sheet.Footer.Center, sheet.Footer.Right, footerY, hfSize, pageNum, totalPages, options);
            }
        }

        private static void DrawHeaderFooterBand(
            PdfPage page,
            string? left,
            string? center,
            string? right,
            float y,
            float fontSize,
            int pageNum,
            int totalPages,
            PdfExportOptions options)
        {
            string l = CleanHeaderFooterText(left, pageNum, totalPages);
            string c = CleanHeaderFooterText(center, pageNum, totalPages);
            string r = CleanHeaderFooterText(right, pageNum, totalPages);

            if (!string.IsNullOrEmpty(l))
            {
                page.DrawUnclippedText(l, options.MarginLeftPt, y, isBold: false, isItalic: false, fontSize, 0.4f, 0.4f, 0.4f);
            }
            if (!string.IsNullOrEmpty(c))
            {
                float w = page.MeasureTextWidth(c, fontSize, bold: false);
                page.DrawUnclippedText(c, (page.WidthPt - w) / 2f, y, isBold: false, isItalic: false, fontSize, 0.4f, 0.4f, 0.4f);
            }
            if (!string.IsNullOrEmpty(r))
            {
                float w = page.MeasureTextWidth(r, fontSize, bold: false);
                page.DrawUnclippedText(r, page.WidthPt - options.MarginRightPt - w, y, isBold: false, isItalic: false, fontSize, 0.4f, 0.4f, 0.4f);
            }
        }

        private static string CleanHeaderFooterText(string? raw, int pageNum, int totalPages)
        {
            if (string.IsNullOrWhiteSpace(raw)) return string.Empty;
            string s = raw!
                .Replace("&P", pageNum.ToString(CultureInfo.InvariantCulture))
                .Replace("&N", totalPages.ToString(CultureInfo.InvariantCulture))
                .Replace("&D", DateTime.Now.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture))
                .Replace("&T", DateTime.Now.ToString("HH:mm", CultureInfo.InvariantCulture));
            // Strip simple Excel style escapes like &B, &I, &U, &L, &C, &R, &Kxxxxxx
            var sb = new System.Text.StringBuilder(s.Length);
            for (int i = 0; i < s.Length; i++)
            {
                if (s[i] == '&' && i + 1 < s.Length)
                {
                    char next = s[i + 1];
                    if (next == '&')
                    {
                        sb.Append('&');
                        i++;
                        continue;
                    }
                    if (next == '"')
                    {
                        int endQuote = s.IndexOf('"', i + 2);
                        if (endQuote > i)
                        {
                            i = endQuote;
                            continue;
                        }
                    }
                    if (next == 'K' && i + 7 < s.Length)
                    {
                        i += 7;
                        continue;
                    }
                    if (char.IsLetter(next) || char.IsDigit(next))
                    {
                        i++;
                        continue;
                    }
                }
                sb.Append(s[i]);
            }
            return sb.ToString().Trim();
        }

        private static List<ISheet> ResolveTargetSheets(IWorkbook workbook, PdfExportOptions options)
        {
            var result = new List<ISheet>();
            if (options.SheetNames != null && options.SheetNames.Count > 0)
            {
                foreach (var name in options.SheetNames)
                {
                    var sheet = workbook.GetSheet(name);
                    if (sheet != null)
                    {
                        result.Add(sheet);
                    }
                }
                return result;
            }

            for (int i = 0; i < workbook.NumberOfSheets; i++)
            {
                if (!workbook.IsSheetHidden(i) && !workbook.IsSheetVeryHidden(i))
                {
                    var sheet = workbook.GetSheetAt(i);
                    if (sheet != null)
                    {
                        result.Add(sheet);
                    }
                }
            }
            return result;
        }

        private static void RenderSheet(
            IWorkbook workbook,
            ISheet sheet,
            DataFormatter formatter,
            PdfDocumentWriter writer,
            PdfExportOptions options)
        {
            bool isLandscape = options.Landscape ?? (sheet.PrintSetup?.Landscape ?? false);
            var (pageW, pageH) = options.ResolveDimensions(isLandscape);
            float printableW = Math.Max(72f, pageW - options.MarginLeftPt - options.MarginRightPt);
            float printableH = Math.Max(72f, pageH - options.MarginTopPt - options.MarginBottomPt);

            // Determine populated bounds
            int firstRow = Math.Max(0, sheet.FirstRowNum);
            int lastRow = sheet.LastRowNum;
            int maxCol = 0;

            for (int r = firstRow; r <= lastRow; r++)
            {
                var row = sheet.GetRow(r);
                if (row != null && row.LastCellNum > maxCol)
                {
                    maxCol = row.LastCellNum;
                }
            }

            if (maxCol == 0 || lastRow < firstRow)
            {
                writer.AddPage(pageW, pageH);
                return;
            }

            // Build merged-region lookup
            var mergedOrigins = new Dictionary<(int Row, int Col), CellRangeAddress>();
            var mergedCovered = new HashSet<(int Row, int Col)>();
            for (int m = 0; m < sheet.NumMergedRegions; m++)
            {
                var region = sheet.GetMergedRegion(m);
                if (region == null) continue;
                mergedOrigins[(region.FirstRow, region.FirstColumn)] = region;
                if (region.LastColumn + 1 > maxCol)
                {
                    maxCol = region.LastColumn + 1;
                }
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

            // Compute column widths in PDF points
            var colWidths = new float[maxCol];
            float totalColW = 0f;
            for (int c = 0; c < maxCol; c++)
            {
                float px = (float)sheet.GetColumnWidthInPixels(c);
                float pt = px > 0 ? px * 0.75f : 48f;
                colWidths[c] = Math.Max(14f, pt);
                totalColW += colWidths[c];
            }

            float scale = 1f;
            if (options.FitColumnsToPageWidth && totalColW > printableW && totalColW > 0f)
            {
                scale = printableW / totalColW;
                for (int c = 0; c < maxCol; c++)
                {
                    colWidths[c] *= scale;
                }
            }

            var colX = new float[maxCol + 1];
            colX[0] = options.MarginLeftPt;
            for (int c = 0; c < maxCol; c++)
            {
                colX[c + 1] = colX[c] + colWidths[c];
            }

            // Row breaks & repeating header rows
            var rowBreaks = new HashSet<int>();
            if (sheet.RowBreaks != null)
            {
                foreach (var rb in sheet.RowBreaks)
                {
                    rowBreaks.Add(rb);
                }
            }

            int repeatFirst = -1;
            int repeatLast = -1;
            var repeatingRows = sheet.RepeatingRows;
            if (repeatingRows != null && repeatingRows.FirstRow >= 0 && repeatingRows.LastRow >= repeatingRows.FirstRow)
            {
                repeatFirst = repeatingRows.FirstRow;
                repeatLast = Math.Min(repeatingRows.LastRow, lastRow);
            }

            float GetRowHeightPt(int r)
            {
                var row = sheet.GetRow(r);
                float pt = row != null && row.HeightInPoints > 0
                    ? row.HeightInPoints
                    : (sheet.DefaultRowHeightInPoints > 0 ? sheet.DefaultRowHeightInPoints : 15f);
                return Math.Max(10f, pt * Math.Min(1f, Math.Max(0.75f, scale)));
            }

            PdfPage currentPage = writer.AddPage(pageW, pageH);
            float cursorY = options.MarginTopPt;
            float maxY = options.MarginTopPt + printableH;

            void RenderRowOnPage(PdfPage page, int r, float yTop, float rowH)
            {
                var row = sheet.GetRow(r);
                for (int c = 0; c < maxCol; c++)
                {
                    if (mergedCovered.Contains((r, c)))
                    {
                        continue;
                    }

                    float cellX = colX[c];
                    float cellW = colWidths[c];
                    float cellH = rowH;

                    if (mergedOrigins.TryGetValue((r, c), out var region))
                    {
                        int endCol = Math.Min(region.LastColumn, maxCol - 1);
                        cellW = colX[endCol + 1] - cellX;
                        float mergedH = 0f;
                        for (int mr = region.FirstRow; mr <= Math.Min(region.LastRow, lastRow); mr++)
                        {
                            mergedH += GetRowHeightPt(mr);
                        }
                        if (mergedH > 0f) cellH = mergedH;
                    }

                    var cell = row?.GetCell(c);
                    var style = cell?.CellStyle;

                    // 1. Background fill
                    if (style != null && style.FillPattern == FillPattern.SolidForeground)
                    {
                        if (TryGetFillColor(workbook, style, out float br, out float bg, out float bb))
                        {
                            page.FillRect(cellX, yTop, cellW, cellH, br, bg, bb);
                        }
                    }

                    // 2. Borders or subtle gridlines
                    DrawCellBorders(page, style, cellX, yTop, cellW, cellH, options.ShowGridlines);

                    // 3. Cell text
                    if (cell != null)
                    {
                        string text = FormatCellText(cell, formatter);
                        if (!string.IsNullOrEmpty(text))
                        {
                            var font = style != null ? workbook.GetFontAt(style.FontIndex) : null;
                            bool isBold = font?.IsBold ?? false;
                            bool isItalic = font?.IsItalic ?? false;

                            float rawFontSize = font != null && font.FontHeightInPoints > 0
                                ? (float)font.FontHeightInPoints
                                : options.DefaultFontSizePt;
                            float fontSize = Math.Max(5.5f, rawFontSize * Math.Min(1f, Math.Max(0.72f, scale)));

                            GetFontColor(workbook, font, out float fr, out float fg, out float fb);

                            float padX = 2.5f;
                            float textW = page.MeasureTextWidth(text, fontSize, isBold);
                            var align = ResolveHorizontalAlignment(cell, style);
                            float textX = align switch
                            {
                                HorizontalAlignment.Right => Math.Max(cellX + padX, cellX + cellW - padX - textW),
                                HorizontalAlignment.Center => Math.Max(cellX + padX, cellX + ((cellW - textW) / 2f)),
                                _ => cellX + padX
                            };

                            float baselineY = yTop + ((cellH + (fontSize * 0.72f)) / 2f);
                            page.DrawText(text, textX, baselineY, isBold, isItalic, fontSize, fr, fg, fb, cellX, yTop, cellW, cellH);
                        }
                    }
                }
            }

            void StartNewPageWithRepeatingHeaders()
            {
                currentPage = writer.AddPage(pageW, pageH);
                cursorY = options.MarginTopPt;
                if (repeatFirst >= 0 && repeatLast >= repeatFirst)
                {
                    for (int rr = repeatFirst; rr <= repeatLast; rr++)
                    {
                        float rh = GetRowHeightPt(rr);
                        RenderRowOnPage(currentPage, rr, cursorY, rh);
                        cursorY += rh;
                    }
                }
            }

            // Track row -> (PdfPage, yTop, rowH) so anchored images can be placed on the exact page
            var rowPlacements = new Dictionary<int, (PdfPage Page, float YTop, float RowH)>();

            for (int r = firstRow; r <= lastRow; r++)
            {
                float rowH = GetRowHeightPt(r);
                if (cursorY + rowH > maxY && cursorY > options.MarginTopPt)
                {
                    StartNewPageWithRepeatingHeaders();
                }

                RenderRowOnPage(currentPage, r, cursorY, rowH);
                rowPlacements[r] = (currentPage, cursorY, rowH);
                cursorY += rowH;

                if (rowBreaks.Contains(r) && r < lastRow)
                {
                    StartNewPageWithRepeatingHeaders();
                }
            }

            if (options.IncludeImages)
            {
                RenderSheetImages(sheet, writer, colX, colWidths, maxCol, rowPlacements, lastRow);
            }
        }

        private static void RenderSheetImages(
            ISheet sheet,
            PdfDocumentWriter writer,
            float[] colX,
            float[] colWidths,
            int maxCol,
            Dictionary<int, (PdfPage Page, float YTop, float RowH)> rowPlacements,
            int lastRow)
        {
            var pictures = ExtractSheetPictures(sheet);
            if (pictures.Count == 0)
            {
                return;
            }

            foreach (var pic in pictures)
            {
                var pdfImg = PdfImageEncoder.TryEncode(pic.Data);
                if (pdfImg == null)
                {
                    continue;
                }

                int r1 = Math.Max(0, pic.Row1);
                if (!rowPlacements.TryGetValue(r1, out var startPlacement))
                {
                    // Fallback to closest rendered row if image is anchored outside populated rows
                    if (!rowPlacements.TryGetValue(Math.Min(r1, lastRow), out startPlacement))
                    {
                        continue;
                    }
                }

                int c1 = Math.Max(0, Math.Min(pic.Col1, maxCol - 1));
                int c2 = Math.Max(c1 + 1, Math.Min(pic.Col2, maxCol));
                float imgX = colX[c1];
                float imgW = Math.Max(16f, colX[c2] - colX[c1]);

                float imgY = startPlacement.YTop;
                float imgH = startPlacement.RowH;
                int r2 = Math.Max(r1 + 1, pic.Row2);
                for (int r = r1 + 1; r < r2; r++)
                {
                    if (rowPlacements.TryGetValue(r, out var rp) && ReferenceEquals(rp.Page, startPlacement.Page))
                    {
                        imgH += rp.RowH;
                    }
                    else
                    {
                        imgH += startPlacement.RowH;
                    }
                }

                // Preserve aspect ratio within the anchor bounding box
                if (pdfImg.Width > 0 && pdfImg.Height > 0)
                {
                    float aspect = (float)pdfImg.Width / pdfImg.Height;
                    float boxAspect = imgW / Math.Max(1f, imgH);
                    if (boxAspect > aspect)
                    {
                        imgW = imgH * aspect;
                    }
                    else
                    {
                        imgH = imgW / aspect;
                    }
                }

                string imgKey = writer.RegisterImage(pdfImg);
                startPlacement.Page.DrawImage(imgKey, imgX, imgY, imgW, imgH);
            }
        }

        private static List<(byte[] Data, int Col1, int Row1, int Col2, int Row2)> ExtractSheetPictures(ISheet sheet)
        {
            var result = new List<(byte[] Data, int Col1, int Row1, int Col2, int Row2)>();
            try
            {
                if (sheet is XSSFSheet xssfSheet)
                {
                    var drawing = xssfSheet.DrawingPatriarch as XSSFDrawing;
                    if (drawing != null)
                    {
                        foreach (var shape in drawing.GetShapes())
                        {
                            if (shape is XSSFPicture pic && pic.PictureData?.Data != null)
                            {
                                var anchor = pic.ClientAnchor;
                                if (anchor != null)
                                {
                                    result.Add((pic.PictureData.Data, anchor.Col1, anchor.Row1, anchor.Col2, anchor.Row2));
                                }
                            }
                        }
                    }
                }
                else if (sheet is HSSFSheet hssfSheet)
                {
                    var patriarch = hssfSheet.DrawingPatriarch as HSSFPatriarch;
                    if (patriarch != null)
                    {
                        foreach (var shape in patriarch.Children)
                        {
                            if (shape is HSSFPicture pic && pic.PictureData?.Data != null && pic.ClientAnchor != null)
                            {
                                var a = pic.ClientAnchor;
                                result.Add((pic.PictureData.Data, a.Col1, a.Row1, a.Col2, a.Row2));
                            }
                        }
                    }
                }
            }
            catch
            {
                // Best-effort picture extraction
            }
            return result;
        }

        private static string FormatCellText(ICell cell, DataFormatter formatter)
        {
            if (cell.CellType == CellType.Formula)
            {
                switch (cell.CachedFormulaResultType)
                {
                    case CellType.Numeric:
                        return DateUtil.IsCellDateFormatted(cell)
                            ? (cell.DateCellValue?.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture) ?? string.Empty)
                            : cell.NumericCellValue.ToString("G", CultureInfo.InvariantCulture);
                    case CellType.String:
                        return cell.StringCellValue ?? string.Empty;
                    case CellType.Boolean:
                        return cell.BooleanCellValue ? "TRUE" : "FALSE";
                    default:
                        return string.Empty;
                }
            }

            return formatter.FormatCellValue(cell) ?? string.Empty;
        }

        private static HorizontalAlignment ResolveHorizontalAlignment(ICell cell, ICellStyle? style)
        {
            if (style != null && style.Alignment != HorizontalAlignment.General)
            {
                return style.Alignment;
            }
            if (cell.CellType == CellType.Numeric ||
                (cell.CellType == CellType.Formula && cell.CachedFormulaResultType == CellType.Numeric))
            {
                return HorizontalAlignment.Right;
            }
            return HorizontalAlignment.Left;
        }

        private static void DrawCellBorders(
            PdfPage page,
            ICellStyle? style,
            float x,
            float yTop,
            float w,
            float h,
            bool showGridlines)
        {
            bool hasTop = style != null && style.BorderTop != BorderStyle.None;
            bool hasBottom = style != null && style.BorderBottom != BorderStyle.None;
            bool hasLeft = style != null && style.BorderLeft != BorderStyle.None;
            bool hasRight = style != null && style.BorderRight != BorderStyle.None;

            if (hasTop)
                page.DrawLine(x, yTop, x + w, yTop, BorderWidth(style!.BorderTop), 0.15f, 0.15f, 0.15f);
            else if (showGridlines)
                page.DrawLine(x, yTop, x + w, yTop, 0.25f, 0.85f, 0.85f, 0.85f);

            if (hasBottom)
                page.DrawLine(x, yTop + h, x + w, yTop + h, BorderWidth(style!.BorderBottom), 0.15f, 0.15f, 0.15f);
            else if (showGridlines)
                page.DrawLine(x, yTop + h, x + w, yTop + h, 0.25f, 0.85f, 0.85f, 0.85f);

            if (hasLeft)
                page.DrawLine(x, yTop, x, yTop + h, BorderWidth(style!.BorderLeft), 0.15f, 0.15f, 0.15f);
            else if (showGridlines)
                page.DrawLine(x, yTop, x, yTop + h, 0.25f, 0.85f, 0.85f, 0.85f);

            if (hasRight)
                page.DrawLine(x + w, yTop, x + w, yTop + h, BorderWidth(style!.BorderRight), 0.15f, 0.15f, 0.15f);
            else if (showGridlines)
                page.DrawLine(x + w, yTop, x + w, yTop + h, 0.25f, 0.85f, 0.85f, 0.85f);
        }

        private static float BorderWidth(BorderStyle bs) => bs switch
        {
            BorderStyle.Medium => 1.0f,
            BorderStyle.Thick => 1.5f,
            BorderStyle.Double => 1.0f,
            _ => 0.45f
        };

        private static bool TryGetFillColor(IWorkbook workbook, ICellStyle style, out float r, out float g, out float b)
        {
            r = g = b = 1f;
            if (style.FillForegroundColorColor is XSSFColor xssf && xssf.RGB != null && xssf.RGB.Length >= 3)
            {
                int offset = xssf.RGB.Length == 4 ? 1 : 0;
                r = xssf.RGB[offset] / 255f;
                g = xssf.RGB[offset + 1] / 255f;
                b = xssf.RGB[offset + 2] / 255f;
                return true;
            }
            if (workbook is HSSFWorkbook hssf)
            {
                var hColor = hssf.GetCustomPalette().GetColor(style.FillForegroundColor);
                if (hColor != null)
                {
                    var rgb = hColor.GetTriplet();
                    if (rgb != null && rgb.Length == 3)
                    {
                        r = rgb[0] / 255f;
                        g = rgb[1] / 255f;
                        b = rgb[2] / 255f;
                        return true;
                    }
                }
            }
            else if (style.FillForegroundColor != IndexedColors.Automatic.Index && style.FillForegroundColor > 0)
            {
                var hColor = HSSFColor.GetIndexHash().TryGetValue(style.FillForegroundColor, out var mapped) ? mapped : null;
                if (hColor != null)
                {
                    var rgb = hColor.GetTriplet();
                    if (rgb != null && rgb.Length == 3)
                    {
                        r = rgb[0] / 255f;
                        g = rgb[1] / 255f;
                        b = rgb[2] / 255f;
                        return true;
                    }
                }
            }
            return false;
        }

        private static void GetFontColor(IWorkbook workbook, IFont? font, out float r, out float g, out float b)
        {
            r = g = b = 0f;
            if (font == null) return;

            if (font is XSSFFont xssfFont)
            {
                var xColor = xssfFont.GetXSSFColor();
                if (xColor?.RGB != null && xColor.RGB.Length >= 3)
                {
                    int offset = xColor.RGB.Length == 4 ? 1 : 0;
                    r = xColor.RGB[offset] / 255f;
                    g = xColor.RGB[offset + 1] / 255f;
                    b = xColor.RGB[offset + 2] / 255f;
                    return;
                }
            }

            if (font.Color == IndexedColors.White.Index)
            {
                r = g = b = 1f;
            }
            else if (font.Color > 0 && font.Color != IndexedColors.Automatic.Index && font.Color != IndexedColors.Black.Index)
            {
                if (workbook is HSSFWorkbook hssf)
                {
                    var hColor = hssf.GetCustomPalette().GetColor(font.Color);
                    var rgb = hColor?.GetTriplet();
                    if (rgb != null && rgb.Length == 3)
                    {
                        r = rgb[0] / 255f;
                        g = rgb[1] / 255f;
                        b = rgb[2] / 255f;
                    }
                }
            }
        }
    }
}
