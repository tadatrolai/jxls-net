using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Xml.Linq;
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

            bool hasPassword = !string.IsNullOrEmpty(options.UserPassword) || !string.IsNullOrEmpty(options.OwnerPassword);
            if (options.Compliance == PdfCompliance.PdfA2b && hasPassword)
            {
                throw new InvalidOperationException("PDF/A-2b (ISO 19005-2) prohibits document encryption. Disable UserPassword/OwnerPassword or use PdfCompliance.Standard.");
            }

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
            var writer = new PdfDocumentWriter(options.CompressStreams, unicodeFont, forceUnicodeForAscii: explicitCustomFont)
            {
                Compliance = options.Compliance,
                EnablePdfUa = options.EnablePdfUa,
                EnableFontSubsetting = options.EnableFontSubsetting,
                DocumentLanguage = options.DocumentLanguage,
                SigningCertificate = options.SigningCertificate,
                SignatureReason = options.SignatureReason,
                SignatureLocation = options.SignatureLocation,
                SignatureContactInfo = options.SignatureContactInfo,
                SignatureSignerName = options.SignatureSignerName
            };
            if (hasPassword)
            {
                writer.Encryption = new PdfEncryption(
                    options.UserPassword,
                    options.OwnerPassword,
                    options.AllowPrint,
                    options.AllowCopy,
                    options.AllowModify,
                    Guid.NewGuid().ToByteArray(),
                    options.EncryptionAlgorithm);
            }
            PopulateMetadata(workbook, writer, options);

            var targetSheets = ResolveTargetSheets(workbook, options);
            var pageSheets = new List<ISheet>();
            foreach (var sheet in targetSheets)
            {
                int before = writer.PageCount;
                RenderSheet(workbook, sheet, formatter, writer, options);
                if (writer.PageCount > before)
                {
                    writer.RegisterSheetStartPage(sheet.SheetName, before);
                    if (options.IncludeBookmarks)
                    {
                        writer.AddBookmark(sheet.SheetName, before);
                    }
                }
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

            // Estimate total unscaled sheet height for FitToHeight calculation
            float totalRawRowH = 0f;
            for (int r = firstRow; r <= lastRow; r++)
            {
                var row = sheet.GetRow(r);
                float pt = row != null && row.HeightInPoints > 0
                    ? row.HeightInPoints
                    : (sheet.DefaultRowHeightInPoints > 0 ? sheet.DefaultRowHeightInPoints : 15f);
                totalRawRowH += Math.Max(10f, pt);
            }

            float scale = 1f;
            int fitW = options.FitToWidth.HasValue && options.FitToWidth.Value > 0 ? options.FitToWidth.Value : 0;
            int fitH = options.FitToHeight.HasValue && options.FitToHeight.Value > 0 ? options.FitToHeight.Value : 0;

            if (fitW > 0 || fitH > 0)
            {
                float scaleX = fitW > 0 && totalColW > 0f ? Math.Min(1f, (fitW * printableW) / totalColW) : 1f;
                float scaleY = fitH > 0 && totalRawRowH > 0f ? Math.Min(1f, (fitH * printableH) / totalRawRowH) : 1f;
                scale = Math.Max(0.25f, Math.Min(scaleX, scaleY));
                for (int c = 0; c < maxCol; c++)
                {
                    colWidths[c] *= scale;
                }
            }
            else if (options.FitColumnsToPageWidth && totalColW > printableW && totalColW > 0f)
            {
                scale = printableW / totalColW;
                for (int c = 0; c < maxCol; c++)
                {
                    colWidths[c] *= scale;
                }
            }

            // Partition columns into horizontal bands when total scaled width exceeds printableW
            int repeatColFirst = -1;
            int repeatColLast = -1;
            var repeatingCols = sheet.RepeatingColumns;
            if (repeatingCols != null && repeatingCols.FirstColumn >= 0 && repeatingCols.LastColumn >= repeatingCols.FirstColumn)
            {
                repeatColFirst = repeatingCols.FirstColumn;
                repeatColLast = Math.Min(repeatingCols.LastColumn, maxCol - 1);
            }

            var colBands = BuildColumnBands(colWidths, maxCol, printableW, repeatColFirst, repeatColLast, fitW);

            var colX = new float[maxCol + 1];
            colX[0] = options.MarginLeftPt;
            for (int c = 0; c < maxCol; c++)
            {
                colX[c + 1] = colX[c] + colWidths[c];
            }

            // Precompute Conditional Formatting DataBars lookup (row, col) -> (fraction 0..1, r, g, b)
            var dataBars = options.IncludeDataBars
                ? ExtractDataBars(sheet)
                : new Dictionary<(int Row, int Col), (float Fraction, float R, float G, float B)>();

            // Precompute AcroForm field definitions (row, col) -> PdfFormWidgetAnnotation template
            var formFields = options.EnableAcroForm
                ? ExtractFormControlsForAcroForm(sheet)
                : new Dictionary<(int Row, int Col), PdfFormWidgetAnnotation>();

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
                float rowScale = fitH > 0 ? scale : Math.Min(1f, Math.Max(0.75f, scale));
                return Math.Max(8f, pt * rowScale);
            }

            PdfUaStructureCollector.StructTable? uaTable = options.EnablePdfUa
                ? writer.UaStructure.BeginTable(sheet.SheetName)
                : null;

            // Track primary-band row placements for images/sparklines/charts/shapes
            var rowPlacements = new Dictionary<int, (PdfPage Page, int PageIndex, float YTop, float RowH)>();
            PdfPage lastPage = null!;
            float lastCursorY = options.MarginTopPt;

            for (int bandIdx = 0; bandIdx < colBands.Count; bandIdx++)
            {
                var bandCols = colBands[bandIdx];
                var bandColX = new float[bandCols.Count + 1];
                bandColX[0] = options.MarginLeftPt;
                for (int i = 0; i < bandCols.Count; i++)
                {
                    bandColX[i + 1] = bandColX[i] + colWidths[bandCols[i]];
                }

                PdfPage currentPage = writer.AddPage(pageW, pageH);
                int currentPageIndex = writer.PageCount - 1;
                float cursorY = options.MarginTopPt;
                float maxY = options.MarginTopPt + printableH;

                void RenderRowOnPage(PdfPage page, int pageIndex, int r, float yTop, float rowH, bool isHeaderRow)
                {
                    var row = sheet.GetRow(r);
                    PdfUaStructureCollector.StructRow? uaRow = uaTable != null && bandIdx == 0
                        ? writer.UaStructure.BeginRow(uaTable)
                        : null;

                    for (int ci = 0; ci < bandCols.Count; ci++)
                    {
                        int c = bandCols[ci];
                        if (mergedCovered.Contains((r, c)))
                        {
                            continue;
                        }

                        float cellX = bandColX[ci];
                        float cellW = colWidths[c];
                        float cellH = rowH;

                        if (mergedOrigins.TryGetValue((r, c), out var region))
                        {
                            float mergedW = 0f;
                            for (int mc = region.FirstColumn; mc <= Math.Min(region.LastColumn, maxCol - 1); mc++)
                            {
                                mergedW += colWidths[mc];
                            }
                            if (mergedW > 0f) cellW = Math.Min(mergedW, (options.MarginLeftPt + printableW) - cellX);

                            float mergedH = 0f;
                            for (int mr = region.FirstRow; mr <= Math.Min(region.LastRow, lastRow); mr++)
                            {
                                mergedH += GetRowHeightPt(mr);
                            }
                            if (mergedH > 0f) cellH = mergedH;
                        }

                        var cell = row?.GetCell(c);
                        var style = cell?.CellStyle;

                        int mcid = -1;
                        if (uaRow != null)
                        {
                            mcid = page.BeginMarkedContent(isHeaderRow ? "TH" : "TD");
                            writer.UaStructure.AddCell(uaRow, isHeaderRow, pageIndex, mcid);
                        }

                        // 1. Background fill
                        if (style != null && style.FillPattern == FillPattern.SolidForeground)
                        {
                            if (TryGetFillColor(workbook, style, out float br, out float bg, out float bb))
                            {
                                page.FillRect(cellX, yTop, cellW, cellH, br, bg, bb);
                            }
                        }

                        // 1b. Conditional Formatting DataBar
                        if (dataBars.TryGetValue((r, c), out var db) && db.Fraction > 0f)
                        {
                            float barPad = 1.5f;
                            float barW = Math.Max(1.5f, (cellW - (barPad * 2f)) * db.Fraction);
                            float barH = Math.Max(2f, cellH - (barPad * 2f));
                            page.FillRect(cellX + barPad, yTop + barPad, barW, barH, db.R, db.G, db.B);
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

                            // 4. Clickable PDF Hyperlink annotation
                            if (options.IncludeHyperlinks && cell.Hyperlink != null && !string.IsNullOrWhiteSpace(cell.Hyperlink.Address))
                            {
                                var hl = cell.Hyperlink;
                                string addr = hl.Address.Trim();
                                if (hl.Type == HyperlinkType.Url)
                                {
                                    page.AddExternalLink(cellX, yTop, cellW, cellH, addr);
                                }
                                else if (hl.Type == HyperlinkType.Email)
                                {
                                    string mailUri = addr.StartsWith("mailto:", StringComparison.OrdinalIgnoreCase) ? addr : "mailto:" + addr;
                                    page.AddExternalLink(cellX, yTop, cellW, cellH, mailUri);
                                }
                                else if (hl.Type == HyperlinkType.Document)
                                {
                                    int bang = addr.IndexOf('!');
                                    string targetSheet = bang > 0 ? addr.Substring(0, bang).Trim().Trim('\'') : addr.Trim('\'');
                                    if (!string.IsNullOrWhiteSpace(targetSheet))
                                    {
                                        page.AddInternalLink(cellX, yTop, cellW, cellH, targetSheet);
                                    }
                                }
                            }
                        }

                        // 5. AcroForm Widget Annotation (if enabled and cell has a form control / dropdown / checkbox)
                        if (options.EnableAcroForm && formFields.TryGetValue((r, c), out var tmplWidget))
                        {
                            var placed = new PdfFormWidgetAnnotation
                            {
                                FieldType = tmplWidget.FieldType,
                                Name = tmplWidget.Name,
                                X = cellX + 1f,
                                YTop = yTop + 1f,
                                Width = Math.Max(8f, cellW - 2f),
                                Height = Math.Max(8f, cellH - 2f),
                                Value = tmplWidget.Value ?? (cell != null ? FormatCellText(cell, formatter) : null),
                                IsChecked = tmplWidget.IsChecked
                            };
                            placed.Options.AddRange(tmplWidget.Options);
                            page.AddFormWidget(placed);
                        }

                        if (mcid >= 0)
                        {
                            page.EndMarkedContent();
                        }
                    }
                }

                void StartNewPageWithRepeatingHeaders()
                {
                    currentPage = writer.AddPage(pageW, pageH);
                    currentPageIndex = writer.PageCount - 1;
                    cursorY = options.MarginTopPt;
                    if (repeatFirst >= 0 && repeatLast >= repeatFirst)
                    {
                        for (int rr = repeatFirst; rr <= repeatLast; rr++)
                        {
                            float rh = GetRowHeightPt(rr);
                            RenderRowOnPage(currentPage, currentPageIndex, rr, cursorY, rh, isHeaderRow: true);
                            cursorY += rh;
                        }
                    }
                }

                for (int r = firstRow; r <= lastRow; r++)
                {
                    float rowH = GetRowHeightPt(r);
                    if (cursorY + rowH > maxY && cursorY > options.MarginTopPt)
                    {
                        StartNewPageWithRepeatingHeaders();
                    }

                    bool isHeader = r == firstRow || (repeatFirst >= 0 && r >= repeatFirst && r <= repeatLast);
                    RenderRowOnPage(currentPage, currentPageIndex, r, cursorY, rowH, isHeader);
                    if (bandIdx == 0)
                    {
                        rowPlacements[r] = (currentPage, currentPageIndex, cursorY, rowH);
                    }
                    cursorY += rowH;

                    if (rowBreaks.Contains(r) && r < lastRow)
                    {
                        StartNewPageWithRepeatingHeaders();
                    }
                }

                lastPage = currentPage;
                lastCursorY = cursorY;
            }

            // Convert rowPlacements for existing helper signatures
            var simplePlacements = new Dictionary<int, (PdfPage Page, float YTop, float RowH)>(rowPlacements.Count);
            foreach (var kv in rowPlacements)
            {
                simplePlacements[kv.Key] = (kv.Value.Page, kv.Value.YTop, kv.Value.RowH);
            }

            if (options.IncludeImages)
            {
                RenderSheetImages(sheet, writer, colX, colWidths, maxCol, rowPlacements, lastRow, options.EnablePdfUa);
            }

            if (options.IncludeSparklines)
            {
                RenderSheetSparklines(workbook, sheet, colX, colWidths, maxCol, simplePlacements);
            }

            if (options.IncludeShapes)
            {
                RenderSheetShapes(sheet, colX, colWidths, maxCol, rowPlacements, lastRow, options.EnablePdfUa, writer);
            }

            if (options.IncludeCharts && lastPage != null)
            {
                int figMcid = -1;
                if (options.EnablePdfUa)
                {
                    figMcid = lastPage.BeginMarkedContent("Figure");
                    writer.UaStructure.AddFigure(writer.PageCount - 1, figMcid, $"Chart on sheet {sheet.SheetName}");
                }
                PdfChartRenderer.RenderSheetCharts(
                    workbook, sheet, colX, maxCol, simplePlacements, lastRow,
                    lastPage, options.MarginLeftPt, printableW, lastCursorY + 8f);
                if (figMcid >= 0)
                {
                    lastPage.EndMarkedContent();
                }
            }
        }

        private static void PopulateMetadata(IWorkbook workbook, PdfDocumentWriter writer, PdfExportOptions options)
        {
            string? title = options.Title;
            string? author = options.Author;
            string? subject = options.Subject;
            string? keywords = options.Keywords;

            if (workbook is XSSFWorkbook xssfWorkbook)
            {
                try
                {
                    var core = xssfWorkbook.GetProperties()?.CoreProperties;
                    if (core != null)
                    {
                        title ??= core.Title;
                        author ??= core.Creator;
                        subject ??= core.Subject;
                        keywords ??= core.Keywords;
                    }
                }
                catch
                {
                    // Best-effort metadata extraction
                }
            }

            writer.Title = title;
            writer.Author = author;
            writer.Subject = subject;
            writer.Keywords = keywords;
        }

        private static void RenderSheetSparklines(
            IWorkbook workbook,
            ISheet sheet,
            float[] colX,
            float[] colWidths,
            int maxCol,
            Dictionary<int, (PdfPage Page, float YTop, float RowH)> rowPlacements)
        {
            if (sheet is not XSSFSheet xssfSheet)
            {
                return;
            }

            var extLst = xssfSheet.GetCTWorksheet()?.extLst;
            if (extLst == null || extLst.ext == null || extLst.ext.Count == 0)
            {
                return;
            }

            foreach (var ext in extLst.ext)
            {
                string? rawXml = ext?.Any;
                if (string.IsNullOrWhiteSpace(rawXml) || rawXml!.IndexOf("sparklineGroups", StringComparison.OrdinalIgnoreCase) < 0)
                {
                    continue;
                }

                try
                {
                    var doc = XDocument.Parse(rawXml);
                    foreach (var groupEl in doc.Descendants().Where(e => e.Name.LocalName == "sparklineGroup"))
                    {
                        string type = (groupEl.Attribute("type")?.Value ?? "line").Trim().ToLowerInvariant();
                        string? seriesHex = groupEl.Elements().FirstOrDefault(e => e.Name.LocalName == "colorSeries")?.Attribute("rgb")?.Value;
                        string? negHex = groupEl.Elements().FirstOrDefault(e => e.Name.LocalName == "colorNegative")?.Attribute("rgb")?.Value;
                        var (sr, sg, sb) = ParseHexColor(seriesHex, 0.216f, 0.376f, 0.573f); // #376092
                        var (nr, ng, nb) = ParseHexColor(negHex, 0.816f, 0.0f, 0.0f);       // #D00000

                        foreach (var spEl in groupEl.Descendants().Where(e => e.Name.LocalName == "sparkline"))
                        {
                            string? formula = spEl.Elements().FirstOrDefault(e => e.Name.LocalName == "f")?.Value?.Trim();
                            string? sqref = spEl.Elements().FirstOrDefault(e => e.Name.LocalName == "sqref")?.Value?.Trim();
                            if (string.IsNullOrEmpty(formula) || string.IsNullOrEmpty(sqref))
                            {
                                continue;
                            }

                            var loc = new CellReference(sqref);
                            if (loc.Col < 0 || loc.Col >= maxCol || !rowPlacements.TryGetValue(loc.Row, out var placement))
                            {
                                continue;
                            }

                            var values = ReadNumericSeries(workbook, sheet, formula!);
                            if (values.Count == 0)
                            {
                                continue;
                            }

                            float pad = 2f;
                            float x = colX[loc.Col] + pad;
                            float w = Math.Max(4f, colWidths[loc.Col] - (pad * 2f));
                            float y = placement.YTop + pad;
                            float h = Math.Max(4f, placement.RowH - (pad * 2f));

                            DrawVectorSparkline(placement.Page, type, values, x, y, w, h, sr, sg, sb, nr, ng, nb);
                        }
                    }
                }
                catch
                {
                    // Best-effort sparkline rendering
                }
            }
        }

        private static List<double> ReadNumericSeries(IWorkbook workbook, ISheet defaultSheet, string formula)
        {
            var values = new List<double>();
            ISheet targetSheet = defaultSheet;
            string addr = formula.Trim();
            int bang = addr.LastIndexOf('!');
            if (bang > 0)
            {
                string sheetName = addr.Substring(0, bang).Trim().Trim('\'');
                var found = workbook.GetSheet(sheetName);
                if (found != null) targetSheet = found;
                addr = addr.Substring(bang + 1).Trim();
            }

            CellRangeAddress range;
            try
            {
                range = CellRangeAddress.ValueOf(addr);
            }
            catch
            {
                return values;
            }

            for (int r = range.FirstRow; r <= range.LastRow; r++)
            {
                var row = targetSheet.GetRow(r);
                for (int c = range.FirstColumn; c <= range.LastColumn; c++)
                {
                    var cell = row?.GetCell(c);
                    if (cell == null) continue;
                    if (cell.CellType == CellType.Numeric)
                    {
                        values.Add(cell.NumericCellValue);
                    }
                    else if (cell.CellType == CellType.Formula && cell.CachedFormulaResultType == CellType.Numeric)
                    {
                        values.Add(cell.NumericCellValue);
                    }
                }
            }

            return values;
        }

        private static void DrawVectorSparkline(
            PdfPage page,
            string type,
            List<double> values,
            float x,
            float y,
            float w,
            float h,
            float sr,
            float sg,
            float sb,
            float nr,
            float ng,
            float nb)
        {
            if (values.Count == 0) return;

            if (type == "column" || type == "stacked")
            {
                double min = Math.Min(0.0, values.Min());
                double max = Math.Max(0.0, values.Max());
                double span = max - min;
                if (span < 1e-9) span = 1.0;

                float slotW = w / values.Count;
                float barW = Math.Max(1.2f, slotW * 0.72f);
                float gap = (slotW - barW) * 0.5f;
                float zeroY = type == "stacked"
                    ? y + (h * 0.5f)
                    : y + (float)((max / span) * h);

                for (int i = 0; i < values.Count; i++)
                {
                    double v = values[i];
                    float bx = x + (i * slotW) + gap;
                    bool isNeg = v < 0;
                    float cr = isNeg ? nr : sr;
                    float cg = isNeg ? ng : sg;
                    float cb = isNeg ? nb : sb;

                    if (type == "stacked")
                    {
                        float halfH = Math.Max(1.5f, (h * 0.45f));
                        float by = isNeg ? zeroY : zeroY - halfH;
                        page.FillRect(bx, by, barW, halfH, cr, cg, cb);
                    }
                    else
                    {
                        float bh = Math.Max(1f, (float)(Math.Abs(v) / span * h));
                        float by = isNeg ? zeroY : zeroY - bh;
                        page.FillRect(bx, by, barW, bh, cr, cg, cb);
                    }
                }
            }
            else
            {
                // Line sparkline
                double min = values.Min();
                double max = values.Max();
                double span = max - min;
                var pts = new List<(float X, float YTop)>(values.Count);
                for (int i = 0; i < values.Count; i++)
                {
                    float px = values.Count == 1 ? x + (w * 0.5f) : x + (w * i / (values.Count - 1));
                    float norm = span < 1e-9 ? 0.5f : (float)((values[i] - min) / span);
                    float py = y + h - (norm * h);
                    pts.Add((px, py));
                }

                if (pts.Count >= 2)
                {
                    page.DrawPolyline(pts, 0.9f, sr, sg, sb);
                }
            }
        }

        private static (float R, float G, float B) ParseHexColor(string? hex, float defR, float defG, float defB)
        {
            if (string.IsNullOrWhiteSpace(hex)) return (defR, defG, defB);
            string s = hex!.Trim().TrimStart('#');
            if (s.Length == 8) s = s.Substring(2); // strip ARGB alpha prefix
            if (s.Length == 6 &&
                byte.TryParse(s.Substring(0, 2), NumberStyles.HexNumber, CultureInfo.InvariantCulture, out byte r) &&
                byte.TryParse(s.Substring(2, 2), NumberStyles.HexNumber, CultureInfo.InvariantCulture, out byte g) &&
                byte.TryParse(s.Substring(4, 2), NumberStyles.HexNumber, CultureInfo.InvariantCulture, out byte b))
            {
                return (r / 255f, g / 255f, b / 255f);
            }
            return (defR, defG, defB);
        }

        private static void RenderSheetImages(
            ISheet sheet,
            PdfDocumentWriter writer,
            float[] colX,
            float[] colWidths,
            int maxCol,
            Dictionary<int, (PdfPage Page, int PageIndex, float YTop, float RowH)> rowPlacements,
            int lastRow,
            bool enablePdfUa)
        {
            var pictures = ExtractSheetPictures(sheet);
            if (pictures.Count == 0)
            {
                return;
            }

            int imgIdx = 0;
            foreach (var pic in pictures)
            {
                imgIdx++;
                var pdfImg = PdfImageEncoder.TryEncode(pic.Data);
                if (pdfImg == null)
                {
                    continue;
                }

                int r1 = Math.Max(0, pic.Row1);
                if (!rowPlacements.TryGetValue(r1, out var startPlacement))
                {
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
                int figMcid = -1;
                if (enablePdfUa)
                {
                    figMcid = startPlacement.Page.BeginMarkedContent("Figure");
                    writer.UaStructure.AddFigure(startPlacement.PageIndex, figMcid, $"Image {imgIdx} on {sheet.SheetName}");
                }
                startPlacement.Page.DrawImage(imgKey, imgX, imgY, imgW, imgH);
                if (figMcid >= 0)
                {
                    startPlacement.Page.EndMarkedContent();
                }
            }
        }

        private static List<List<int>> BuildColumnBands(
            float[] colWidths,
            int maxCol,
            float printableW,
            int repeatColFirst,
            int repeatColLast,
            int fitToWidth)
        {
            var bands = new List<List<int>>();
            float totalW = 0f;
            for (int c = 0; c < maxCol; c++) totalW += colWidths[c];

            if (totalW <= printableW + 1f || fitToWidth == 1)
            {
                var single = new List<int>(maxCol);
                for (int c = 0; c < maxCol; c++) single.Add(c);
                bands.Add(single);
                return bands;
            }

            int col = 0;
            while (col < maxCol)
            {
                var band = new List<int>();
                float usedW = 0f;

                // Prepend repeating columns on subsequent horizontal bands
                if (bands.Count > 0 && repeatColFirst >= 0 && repeatColLast >= repeatColFirst)
                {
                    for (int rc = repeatColFirst; rc <= repeatColLast && rc < col; rc++)
                    {
                        band.Add(rc);
                        usedW += colWidths[rc];
                    }
                }

                while (col < maxCol)
                {
                    if (band.Count > 0 && usedW + colWidths[col] > printableW + 0.5f)
                    {
                        break;
                    }
                    band.Add(col);
                    usedW += colWidths[col];
                    col++;
                }

                if (band.Count == 0 && col < maxCol)
                {
                    band.Add(col++);
                }
                bands.Add(band);
            }

            return bands;
        }

        private static Dictionary<(int Row, int Col), (float Fraction, float R, float G, float B)> ExtractDataBars(ISheet sheet)
        {
            var result = new Dictionary<(int Row, int Col), (float Fraction, float R, float G, float B)>();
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
                        var rule = cf.GetRule(ri);
                        var db = rule?.DataBarFormatting;
                        if (db == null) continue;

                        float dr = 0.39f, dg = 0.55f, dbCol = 0.78f; // Default Excel blue DataBar (#638EC6)
                        if (db.Color is XSSFColor xc && xc.RGB != null && xc.RGB.Length >= 3)
                        {
                            int off = xc.RGB.Length == 4 ? 1 : 0;
                            dr = xc.RGB[off] / 255f;
                            dg = xc.RGB[off + 1] / 255f;
                            dbCol = xc.RGB[off + 2] / 255f;
                        }

                        var cellValues = new List<(int Row, int Col, double Val)>();
                        double minV = double.MaxValue;
                        double maxV = double.MinValue;
                        foreach (var range in ranges)
                        {
                            for (int r = range.FirstRow; r <= range.LastRow; r++)
                            {
                                var row = sheet.GetRow(r);
                                if (row == null) continue;
                                for (int c = range.FirstColumn; c <= range.LastColumn; c++)
                                {
                                    var cell = row.GetCell(c);
                                    if (cell == null) continue;
                                    if (cell.CellType == CellType.Numeric ||
                                        (cell.CellType == CellType.Formula && cell.CachedFormulaResultType == CellType.Numeric))
                                    {
                                        double v = cell.NumericCellValue;
                                        cellValues.Add((r, c, v));
                                        if (v < minV) minV = v;
                                        if (v > maxV) maxV = v;
                                    }
                                }
                            }
                        }

                        double baseMin = Math.Min(0.0, minV);
                        double span = maxV - baseMin;
                        if (span <= 1e-9) span = 1.0;

                        foreach (var item in cellValues)
                        {
                            float frac = (float)Math.Max(0.05, Math.Min(1.0, (item.Val - baseMin) / span));
                            result[(item.Row, item.Col)] = (frac, dr, dg, dbCol);
                        }
                    }
                }
            }
            catch
            {
                // Best-effort DataBar extraction
            }
            return result;
        }

        private static void RenderSheetShapes(
            ISheet sheet,
            float[] colX,
            float[] colWidths,
            int maxCol,
            Dictionary<int, (PdfPage Page, int PageIndex, float YTop, float RowH)> rowPlacements,
            int lastRow,
            bool enablePdfUa,
            PdfDocumentWriter writer)
        {
            if (sheet is not XSSFSheet xssfSheet) return;
            try
            {
                var drawing = xssfSheet.DrawingPatriarch as XSSFDrawing;
                if (drawing == null) return;

                int shapeIdx = 0;
                foreach (var s in drawing.GetShapes())
                {
                    if (s is not XSSFSimpleShape simpleShape) continue;
                    var anchor = simpleShape.GetAnchor() as XSSFClientAnchor;
                    if (anchor == null) continue;

                    int r1 = Math.Max(0, anchor.Row1);
                    if (!rowPlacements.TryGetValue(r1, out var startPlacement))
                    {
                        if (!rowPlacements.TryGetValue(Math.Min(r1, lastRow), out startPlacement))
                        {
                            continue;
                        }
                    }

                    shapeIdx++;
                    int c1 = Math.Max(0, Math.Min(anchor.Col1, maxCol - 1));
                    int c2 = Math.Max(c1 + 1, Math.Min(anchor.Col2, maxCol));
                    float sx = colX[c1];
                    float sw = Math.Max(28f, colX[c2] - colX[c1]);

                    float sy = startPlacement.YTop;
                    float sh = startPlacement.RowH;
                    int r2 = Math.Max(r1 + 1, anchor.Row2);
                    for (int r = r1 + 1; r < r2; r++)
                    {
                        sh += rowPlacements.TryGetValue(r, out var rp) ? rp.RowH : startPlacement.RowH;
                    }
                    sh = Math.Max(18f, sh);

                    // Extract fill/border colors from CTShape if present, else use clean default badge styling
                    float fillR = 0.90f, fillG = 0.94f, fillB = 0.99f;
                    float lineR = 0.22f, lineG = 0.45f, lineB = 0.72f;
                    try
                    {
                        var spPr = simpleShape.GetCTShape()?.spPr;
                        var solidRgb = spPr?.solidFill?.srgbClr?.val;
                        if (solidRgb != null && solidRgb.Length == 3)
                        {
                            fillR = solidRgb[0] / 255f;
                            fillG = solidRgb[1] / 255f;
                            fillB = solidRgb[2] / 255f;
                        }
                        var lnRgb = spPr?.ln?.solidFill?.srgbClr?.val;
                        if (lnRgb != null && lnRgb.Length == 3)
                        {
                            lineR = lnRgb[0] / 255f;
                            lineG = lnRgb[1] / 255f;
                            lineB = lnRgb[2] / 255f;
                        }
                    }
                    catch
                    {
                        // Use defaults
                    }

                    string shapeText = simpleShape.Text?.Trim() ?? string.Empty;
                    int figMcid = -1;
                    if (enablePdfUa)
                    {
                        figMcid = startPlacement.Page.BeginMarkedContent("Figure");
                        writer.UaStructure.AddFigure(
                            startPlacement.PageIndex,
                            figMcid,
                            string.IsNullOrEmpty(shapeText) ? $"Shape {shapeIdx} on {sheet.SheetName}" : shapeText);
                    }

                    startPlacement.Page.FillRect(sx, sy, sw, sh, fillR, fillG, fillB);
                    startPlacement.Page.StrokeRect(sx, sy, sw, sh, 0.9f, lineR, lineG, lineB);

                    if (!string.IsNullOrEmpty(shapeText))
                    {
                        float fontSize = 8.5f;
                        float tw = startPlacement.Page.MeasureTextWidth(shapeText, fontSize, bold: true);
                        float tx = Math.Max(sx + 3f, sx + ((sw - tw) / 2f));
                        float ty = sy + ((sh + (fontSize * 0.72f)) / 2f);
                        startPlacement.Page.DrawText(shapeText, tx, ty, isBold: true, isItalic: false, fontSize, 0.12f, 0.16f, 0.22f, sx, sy, sw, sh);
                    }

                    if (figMcid >= 0)
                    {
                        startPlacement.Page.EndMarkedContent();
                    }
                }
            }
            catch
            {
                // Best-effort shape rendering
            }
        }

        private static Dictionary<(int Row, int Col), PdfFormWidgetAnnotation> ExtractFormControlsForAcroForm(ISheet sheet)
        {
            var result = new Dictionary<(int Row, int Col), PdfFormWidgetAnnotation>();
            int fieldCounter = 0;

            // 1. Extract Excel List DataValidations -> ComboBox (/FT /Ch)
            try
            {
                var validations = sheet.GetDataValidations();
                if (validations != null)
                {
                    foreach (var dv in validations)
                    {
                        var constraint = dv?.ValidationConstraint;
                        if (constraint == null || constraint.GetValidationType() != ValidationType.LIST) continue;

                        var options = new List<string>();
                        if (constraint.ExplicitListValues != null && constraint.ExplicitListValues.Length > 0)
                        {
                            foreach (var v in constraint.ExplicitListValues)
                            {
                                if (!string.IsNullOrWhiteSpace(v)) options.Add(v.Trim());
                            }
                        }
                        else if (!string.IsNullOrWhiteSpace(constraint.Formula1))
                        {
                            string f1 = constraint.Formula1.Trim();
                            if (f1.StartsWith("\"", StringComparison.Ordinal) && f1.EndsWith("\"", StringComparison.Ordinal))
                            {
                                foreach (var part in f1.Trim('"').Split(','))
                                {
                                    if (!string.IsNullOrWhiteSpace(part)) options.Add(part.Trim());
                                }
                            }
                            else
                            {
                                TryReadStringRange(sheet, f1, options);
                            }
                        }

                        var regions = dv!.Regions?.CellRangeAddresses;
                        if (regions == null) continue;
                        foreach (var reg in regions)
                        {
                            int maxR = Math.Min(reg.LastRow, Math.Max(reg.FirstRow, sheet.LastRowNum));
                            for (int r = reg.FirstRow; r <= maxR; r++)
                            {
                                for (int c = reg.FirstColumn; c <= reg.LastColumn; c++)
                                {
                                    if (result.ContainsKey((r, c))) continue;
                                    var widget = new PdfFormWidgetAnnotation
                                    {
                                        FieldType = PdfAcroFieldType.ComboBox,
                                        Name = $"{sheet.SheetName}_Drop_{++fieldCounter}"
                                    };
                                    widget.Options.AddRange(options);
                                    result[(r, c)] = widget;
                                }
                            }
                        }
                    }
                }
            }
            catch
            {
                // Best-effort validation extraction
            }

            // 2. Detect jx:checkbox cells (☑ / ☐) -> CheckBox (/FT /Btn)
            for (int r = Math.Max(0, sheet.FirstRowNum); r <= sheet.LastRowNum; r++)
            {
                var row = sheet.GetRow(r);
                if (row == null) continue;
                for (int c = 0; c < row.LastCellNum; c++)
                {
                    if (result.ContainsKey((r, c))) continue;
                    var cell = row.GetCell(c);
                    if (cell == null) continue;
                    if (cell.CellType == CellType.String)
                    {
                        string val = cell.StringCellValue?.Trim() ?? string.Empty;
                        if (val == "☑" || val == "☐")
                        {
                            result[(r, c)] = new PdfFormWidgetAnnotation
                            {
                                FieldType = PdfAcroFieldType.CheckBox,
                                Name = $"{sheet.SheetName}_Check_{++fieldCounter}",
                                IsChecked = val == "☑"
                            };
                        }
                    }
                }
            }

            // 3. Extract jx:formControl OOXML ctrlProp metadata if present on XSSFSheet
            if (sheet is XSSFSheet xssfSheet)
            {
                try
                {
                    var pkg = xssfSheet.GetPackagePart()?.Package;
                    var rels = xssfSheet.GetPackagePart()?.GetRelationshipsByType(
                        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/ctrlProp");
                    if (pkg != null && rels != null)
                    {
                        foreach (var rel in rels)
                        {
                            var targetUri = NPOI.OpenXml4Net.OPC.PackagingUriHelper.ResolvePartUri(
                                xssfSheet.GetPackagePart().PartName.URI, rel.TargetUri);
                            var partName = NPOI.OpenXml4Net.OPC.PackagingUriHelper.CreatePartName(targetUri);
                            if (!pkg.ContainPart(partName)) continue;

                            using var s = pkg.GetPart(partName).GetInputStream();
                            var doc = XDocument.Load(s);
                            var root = doc.Root;
                            if (root == null) continue;

                            string objType = (root.Attribute("objectType")?.Value ?? "Edit").Trim();
                            string? fmlaLink = root.Attribute("fmlaLink")?.Value?.Trim();
                            string? fmlaRange = root.Attribute("fmlaRange")?.Value?.Trim();
                            string? ctrlName = root.Attribute("name")?.Value?.Trim();
                            string? checkedAttr = root.Attribute("checked")?.Value?.Trim();

                            if (string.IsNullOrWhiteSpace(fmlaLink)) continue;
                            string linkStr = fmlaLink!;
                            var cellRef = new CellReference(linkStr.Contains("!") ? linkStr.Substring(linkStr.LastIndexOf('!') + 1) : linkStr);

                            var fieldType = objType.ToLowerInvariant() switch
                            {
                                "drop" => PdfAcroFieldType.ComboBox,
                                "checkbox" or "radio" => PdfAcroFieldType.CheckBox,
                                "button" => PdfAcroFieldType.PushButton,
                                _ => PdfAcroFieldType.Text
                            };

                            var widget = new PdfFormWidgetAnnotation
                            {
                                FieldType = fieldType,
                                Name = !string.IsNullOrWhiteSpace(ctrlName) ? ctrlName! : $"{sheet.SheetName}_{objType}_{++fieldCounter}",
                                IsChecked = string.Equals(checkedAttr, "Checked", StringComparison.OrdinalIgnoreCase)
                            };

                            if (fieldType == PdfAcroFieldType.ComboBox && !string.IsNullOrWhiteSpace(fmlaRange))
                            {
                                TryReadStringRange(sheet, fmlaRange!, widget.Options);
                            }

                            result[(cellRef.Row, cellRef.Col)] = widget;
                        }
                    }
                }
                catch
                {
                    // Best-effort OOXML ctrlProp extraction
                }
            }

            return result;
        }

        private static void TryReadStringRange(ISheet defaultSheet, string rangeExpr, List<string> target)
        {
            try
            {
                ISheet targetSheet = defaultSheet;
                string addr = rangeExpr.Trim().TrimStart('=');
                int bang = addr.LastIndexOf('!');
                if (bang > 0)
                {
                    string sName = addr.Substring(0, bang).Trim().Trim('\'');
                    var found = defaultSheet.Workbook.GetSheet(sName);
                    if (found != null) targetSheet = found;
                    addr = addr.Substring(bang + 1).Trim();
                }

                var range = CellRangeAddress.ValueOf(addr);
                var fmt = new DataFormatter(CultureInfo.InvariantCulture);
                for (int r = range.FirstRow; r <= range.LastRow; r++)
                {
                    var row = targetSheet.GetRow(r);
                    if (row == null) continue;
                    for (int c = range.FirstColumn; c <= range.LastColumn; c++)
                    {
                        var cell = row.GetCell(c);
                        if (cell == null) continue;
                        string v = fmt.FormatCellValue(cell)?.Trim() ?? string.Empty;
                        if (!string.IsNullOrEmpty(v)) target.Add(v);
                    }
                }
            }
            catch
            {
                // Ignore invalid range formula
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
