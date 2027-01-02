using System;
using System.Collections.Generic;
using System.Globalization;
using NPOI.SS.UserModel;
using NPOI.SS.Util;

namespace Jxls.Npoi.Export
{
    /// <summary>
    /// Configuration options for <see cref="PureManagedAutoFitEngine"/>.
    /// </summary>
    public sealed class AutoFitOptions
    {
        /// <summary>Minimum column width in Excel character units. Defaults to <c>8</c>.</summary>
        public double MinColumnWidth { get; set; } = 8.0;

        /// <summary>Maximum column width in Excel character units (Excel hard limit is 255). Defaults to <c>65</c>.</summary>
        public double MaxColumnWidth { get; set; } = 65.0;

        /// <summary>Extra horizontal padding in character units (accounts for cell margins / filter dropdown). Defaults to <c>2.5</c>.</summary>
        public double HorizontalPaddingChars { get; set; } = 2.5;

        /// <summary>Minimum row height in points. Defaults to <c>15</c>.</summary>
        public double MinRowHeightPt { get; set; } = 15.0;

        /// <summary>Maximum row height in points (Excel hard limit is 409). Defaults to <c>220</c>.</summary>
        public double MaxRowHeightPt { get; set; } = 220.0;

        /// <summary>Vertical line height multiplier (e.g. <c>1.32</c>). Defaults to <c>1.32</c>.</summary>
        public double LineHeightMultiplier { get; set; } = 1.32;

        /// <summary>When <c>true</c>, also recalculates row heights for wrapped or multi-line cells. Defaults to <c>true</c>.</summary>
        public bool AutoFitRowHeights { get; set; } = true;

        /// <summary>When <c>true</c>, ignores merged cells when computing single-column widths. Defaults to <c>true</c>.</summary>
        public bool IgnoreMergedCellsForColumnWidth { get; set; } = true;
    }

    /// <summary>
    /// Pure-managed, cross-platform column width &amp; row height auto-fit engine for NPOI worksheets.
    /// Eliminates the Linux/Docker <c>libgdiplus</c> / SkiaSharp failure of <c>ISheet.AutoSizeColumn</c>
    /// by computing proportional glyph advance widths (Latin, Vietnamese diacritics, CJK full-width, bold, font size,
    /// line wrapping) in 100% managed C#.
    /// </summary>
    public static class PureManagedAutoFitEngine
    {
        private static readonly DataFormatter DefaultFormatter = new(CultureInfo.InvariantCulture);

        /// <summary>
        /// Auto-fits all populated columns (and optionally row heights) across every worksheet in <paramref name="workbook"/>.
        /// </summary>
        public static void AutoFitWorkbook(IWorkbook workbook, AutoFitOptions? options = null)
        {
            if (workbook == null) throw new ArgumentNullException(nameof(workbook));
            for (int i = 0; i < workbook.NumberOfSheets; i++)
            {
                AutoFitSheet(workbook.GetSheetAt(i), options);
            }
        }

        /// <summary>
        /// Auto-fits all populated columns (and optionally row heights) on <paramref name="sheet"/>.
        /// </summary>
        public static void AutoFitSheet(ISheet sheet, AutoFitOptions? options = null)
        {
            if (sheet == null) throw new ArgumentNullException(nameof(sheet));
            options ??= new AutoFitOptions();

            var mergedSet = options.IgnoreMergedCellsForColumnWidth ? BuildHorizontalMergedCellLookup(sheet) : null;
            var maxColChars = new Dictionary<int, double>();

            for (int r = sheet.FirstRowNum; r <= sheet.LastRowNum; r++)
            {
                var row = sheet.GetRow(r);
                if (row == null || row.LastCellNum <= 0) continue;

                for (int c = row.FirstCellNum; c < row.LastCellNum; c++)
                {
                    if (c < 0) continue;
                    var cell = row.GetCell(c);
                    if (cell == null) continue;
                    if (mergedSet != null && mergedSet.Contains(((long)r << 32) | (uint)c)) continue;

                    string text = FormatCellText(cell);
                    if (string.IsNullOrEmpty(text)) continue;

                    var font = GetCellFont(sheet.Workbook, cell);
                    double widthChars = MeasureMaxLineWidthInChars(text, font);

                    if (!maxColChars.TryGetValue(c, out double current) || widthChars > current)
                    {
                        maxColChars[c] = widthChars;
                    }
                }
            }

            foreach (var kvp in maxColChars)
            {
                double clamped = Math.Max(options.MinColumnWidth, Math.Min(options.MaxColumnWidth, kvp.Value + options.HorizontalPaddingChars));
                int excelWidth = (int)Math.Min(255 * 256, Math.Round(clamped * 256.0));
                sheet.SetColumnWidth(kvp.Key, excelWidth);
            }

            if (options.AutoFitRowHeights)
            {
                AutoFitRows(sheet, options);
            }
        }

        /// <summary>
        /// Auto-fits a single column on <paramref name="sheet"/> using pure-managed glyph metrics.
        /// Returns the computed width in Excel character units.
        /// </summary>
        public static double AutoFitColumn(ISheet sheet, int columnIndex, AutoFitOptions? options = null)
        {
            if (sheet == null) throw new ArgumentNullException(nameof(sheet));
            if (columnIndex < 0) throw new ArgumentOutOfRangeException(nameof(columnIndex));
            options ??= new AutoFitOptions();

            double maxChars = 0;
            for (int r = sheet.FirstRowNum; r <= sheet.LastRowNum; r++)
            {
                var cell = sheet.GetRow(r)?.GetCell(columnIndex);
                if (cell == null) continue;
                string text = FormatCellText(cell);
                if (string.IsNullOrEmpty(text)) continue;
                var font = GetCellFont(sheet.Workbook, cell);
                double w = MeasureMaxLineWidthInChars(text, font);
                if (w > maxChars) maxChars = w;
            }

            double clamped = Math.Max(options.MinColumnWidth, Math.Min(options.MaxColumnWidth, maxChars + options.HorizontalPaddingChars));
            sheet.SetColumnWidth(columnIndex, (int)Math.Min(255 * 256, Math.Round(clamped * 256.0)));
            return clamped;
        }

        /// <summary>
        /// Recalculates row heights for wrapped or multi-line text cells on <paramref name="sheet"/>.
        /// </summary>
        public static void AutoFitRows(ISheet sheet, AutoFitOptions? options = null)
        {
            if (sheet == null) throw new ArgumentNullException(nameof(sheet));
            options ??= new AutoFitOptions();

            for (int r = sheet.FirstRowNum; r <= sheet.LastRowNum; r++)
            {
                var row = sheet.GetRow(r);
                if (row == null || row.LastCellNum <= 0) continue;

                double maxHeightPt = options.MinRowHeightPt;
                for (int c = row.FirstCellNum; c < row.LastCellNum; c++)
                {
                    if (c < 0) continue;
                    var cell = row.GetCell(c);
                    if (cell == null) continue;

                    string text = FormatCellText(cell);
                    if (string.IsNullOrEmpty(text)) continue;

                    var font = GetCellFont(sheet.Workbook, cell);
                    double fontPt = font != null && font.FontHeightInPoints > 0 ? font.FontHeightInPoints : 11.0;
                    bool wrap = cell.CellStyle?.WrapText == true;
                    double colChars = Math.Max(4.0, sheet.GetColumnWidth(c) / 256.0 - 1.5);

                    int lineCount = CountVisualLines(text, font, wrap ? colChars : double.MaxValue);
                    double cellHeightPt = (lineCount * fontPt * options.LineHeightMultiplier) + 4.0;
                    if (cellHeightPt > maxHeightPt)
                    {
                        maxHeightPt = cellHeightPt;
                    }
                }

                double clampedHeight = Math.Max(options.MinRowHeightPt, Math.Min(options.MaxRowHeightPt, maxHeightPt));
                if (clampedHeight > row.HeightInPoints)
                {
                    row.HeightInPoints = (float)clampedHeight;
                }
            }
        }

        /// <summary>
        /// Measures the maximum single-line visual width of <paramref name="text"/> in Excel character units
        /// (relative to 11pt Calibri digit '0').
        /// </summary>
        public static double MeasureMaxLineWidthInChars(string text, IFont? font)
        {
            if (string.IsNullOrEmpty(text)) return 0;

            double fontScale = GetFontScale(font);
            double maxLine = 0;
            double current = 0;

            for (int i = 0; i < text.Length; i++)
            {
                char ch = text[i];
                if (ch == '\r') continue;
                if (ch == '\n')
                {
                    if (current > maxLine) maxLine = current;
                    current = 0;
                    continue;
                }
                current += GetCharAdvanceUnits(ch) * fontScale;
            }

            return Math.Max(maxLine, current);
        }

        private static int CountVisualLines(string text, IFont? font, double maxLineChars)
        {
            double fontScale = GetFontScale(font);
            int lines = 1;
            double current = 0;

            for (int i = 0; i < text.Length; i++)
            {
                char ch = text[i];
                if (ch == '\r') continue;
                if (ch == '\n')
                {
                    lines++;
                    current = 0;
                    continue;
                }

                double adv = GetCharAdvanceUnits(ch) * fontScale;
                if (current + adv > maxLineChars && current > 0)
                {
                    lines++;
                    current = adv;
                }
                else
                {
                    current += adv;
                }
            }

            return Math.Max(1, lines);
        }

        private static double GetFontScale(IFont? font)
        {
            double pt = font != null && font.FontHeightInPoints > 0 ? font.FontHeightInPoints : 11.0;
            double scale = pt / 11.0;
            if (font?.IsBold == true) scale *= 1.07;

            string? name = font?.FontName;
            if (!string.IsNullOrEmpty(name))
            {
                if (name!.IndexOf("Consolas", StringComparison.OrdinalIgnoreCase) >= 0 ||
                    name.IndexOf("Courier", StringComparison.OrdinalIgnoreCase) >= 0 ||
                    name.IndexOf("Mono", StringComparison.OrdinalIgnoreCase) >= 0)
                {
                    scale *= 1.12;
                }
                else if (name.IndexOf("Arial", StringComparison.OrdinalIgnoreCase) >= 0 ||
                         name.IndexOf("Verdana", StringComparison.OrdinalIgnoreCase) >= 0)
                {
                    scale *= 1.05;
                }
            }
            return scale;
        }

        private static double GetCharAdvanceUnits(char ch)
        {
            // Combining diacritical marks contribute 0 advance width
            if ((ch >= '\u0300' && ch <= '\u036F') || (ch >= '\u1AB0' && ch <= '\u1AFF')) return 0.0;

            // CJK / Full-width characters
            if ((ch >= '\u2E80' && ch <= '\u9FFF') ||
                (ch >= '\uAC00' && ch <= '\uD7AF') ||
                (ch >= '\uF900' && ch <= '\uFAFF') ||
                (ch >= '\uFF01' && ch <= '\uFF60'))
            {
                return 1.85;
            }

            // Narrow Latin punctuation & letters
            if (ch == 'i' || ch == 'l' || ch == 'I' || ch == 'j' || ch == '!' || ch == '|' || ch == '.' || ch == ',' || ch == ':' || ch == ';' || ch == '\'' || ch == ' ')
            {
                return 0.52;
            }

            // Wide Latin uppercase & symbols
            if (ch == 'W' || ch == 'M' || ch == 'w' || ch == 'm' || ch == '@' || ch == '%' || ch == '&')
            {
                return 1.32;
            }

            if (char.IsUpper(ch)) return 1.12;
            if (char.IsDigit(ch)) return 1.0;

            // Precomposed Vietnamese & accented Latin characters
            if (ch > 0x007F) return 1.04;

            return 0.94;
        }

        private static IFont? GetCellFont(IWorkbook? wb, ICell cell)
        {
            if (wb == null || cell.CellStyle == null) return null;
            return wb.GetFontAt(cell.CellStyle.FontIndex);
        }

        private static string FormatCellText(ICell cell)
        {
            try
            {
                return DefaultFormatter.FormatCellValue(cell) ?? string.Empty;
            }
            catch
            {
                return cell.ToString() ?? string.Empty;
            }
        }

        private static HashSet<long> BuildHorizontalMergedCellLookup(ISheet sheet)
        {
            var set = new HashSet<long>();
            for (int i = 0; i < sheet.NumMergedRegions; i++)
            {
                CellRangeAddress range = sheet.GetMergedRegion(i);
                if (range == null || range.LastColumn <= range.FirstColumn) continue;
                for (int r = range.FirstRow; r <= range.LastRow; r++)
                {
                    for (int c = range.FirstColumn; c <= range.LastColumn; c++)
                    {
                        set.Add(((long)r << 32) | (uint)c);
                    }
                }
            }
            return set;
        }
    }
}
