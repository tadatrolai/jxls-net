using System;
using System.Collections.Generic;
using System.Globalization;
using Jxls.Common;
using NPOI.SS.UserModel;

namespace Jxls.Transform.Npoi
{
    /// <summary>
    /// Pure-managed, cross-platform column auto-fit pre-write action that estimates column widths from
    /// formatted cell text and font metrics without calling NPOI's <c>AutoSizeColumn</c> (which requires
    /// native graphics / <c>System.Drawing</c> / SkiaSharp on Linux containers).
    /// </summary>
    public class AutoFitColumnsPreWriteAction : IPreWriteAction
    {
        private readonly double _minWidthChars;
        private readonly double _maxWidthChars;
        private readonly double _paddingChars;
        private readonly string[]? _sheetNames;

        public AutoFitColumnsPreWriteAction(
            double minWidthChars = 8.0,
            double maxWidthChars = 60.0,
            double paddingChars = 2.5,
            params string[]? sheetNames)
        {
            _minWidthChars = Math.Max(2.0, minWidthChars);
            _maxWidthChars = Math.Max(_minWidthChars, Math.Min(250.0, maxWidthChars));
            _paddingChars = Math.Max(0.0, paddingChars);
            _sheetNames = sheetNames;
        }

        public void PreWrite(ITransformer transformer, IPublicContext context)
        {
            if (transformer is not NpoiTransformer npoiTransformer || npoiTransformer.Workbook == null)
            {
                return;
            }

            IWorkbook workbook = npoiTransformer.Workbook;
            var formatter = new DataFormatter(CultureInfo.InvariantCulture);

            for (int s = 0; s < workbook.NumberOfSheets; s++)
            {
                ISheet? sheet = workbook.GetSheetAt(s);
                if (sheet == null || !MatchesSheetFilter(sheet.SheetName))
                {
                    continue;
                }

                // Skip merged multi-column cells from distorting single-column widths
                var multiColMergedCells = new HashSet<(int Row, int Col)>();
                for (int m = 0; m < sheet.NumMergedRegions; m++)
                {
                    var region = sheet.GetMergedRegion(m);
                    if (region != null && region.LastColumn > region.FirstColumn)
                    {
                        for (int mr = region.FirstRow; mr <= region.LastRow; mr++)
                        {
                            for (int mc = region.FirstColumn; mc <= region.LastColumn; mc++)
                            {
                                multiColMergedCells.Add((mr, mc));
                            }
                        }
                    }
                }

                var maxWidths = new Dictionary<int, double>();
                int firstRow = Math.Max(0, sheet.FirstRowNum);
                int lastRow = sheet.LastRowNum;

                for (int r = firstRow; r <= lastRow; r++)
                {
                    IRow? row = sheet.GetRow(r);
                    if (row == null || row.FirstCellNum < 0) continue;

                    for (int c = row.FirstCellNum; c < row.LastCellNum; c++)
                    {
                        if (multiColMergedCells.Contains((r, c))) continue;

                        ICell? cell = row.GetCell(c);
                        if (cell == null) continue;

                        string text = GetDisplayText(cell, formatter);
                        if (string.IsNullOrEmpty(text)) continue;

                        var style = cell.CellStyle;
                        var font = style != null ? workbook.GetFontAt(style.FontIndex) : null;
                        double fontScale = font != null && font.FontHeightInPoints > 0
                            ? font.FontHeightInPoints / 11.0
                            : 1.0;
                        double boldScale = (font?.IsBold ?? false) ? 1.08 : 1.0;

                        double charWidth = MeasureLongestLineWidth(text) * fontScale * boldScale;
                        if (!maxWidths.TryGetValue(c, out double existing) || charWidth > existing)
                        {
                            maxWidths[c] = charWidth;
                        }
                    }
                }

                foreach (var kv in maxWidths)
                {
                    double targetChars = Math.Max(_minWidthChars, Math.Min(_maxWidthChars, kv.Value + _paddingChars));
                    int excelUnits = Math.Min(255 * 256, (int)Math.Round(targetChars * 256.0));
                    sheet.SetColumnWidth(kv.Key, excelUnits);
                }
            }
        }

        private static string GetDisplayText(ICell cell, DataFormatter formatter)
        {
            if (cell.CellType == CellType.Formula)
            {
                return cell.CachedFormulaResultType switch
                {
                    CellType.Numeric => cell.NumericCellValue.ToString("#,##0.##", CultureInfo.InvariantCulture),
                    CellType.String => cell.StringCellValue ?? string.Empty,
                    CellType.Boolean => cell.BooleanCellValue ? "TRUE" : "FALSE",
                    _ => string.Empty
                };
            }
            return formatter.FormatCellValue(cell) ?? string.Empty;
        }

        private static double MeasureLongestLineWidth(string text)
        {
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

                current += EstimateCharWidth(ch);
            }
            return Math.Max(maxLine, current);
        }

        private static double EstimateCharWidth(char ch)
        {
            // CJK / Fullwidth characters occupy ~2 character cells
            if ((ch >= 0x1100 && ch <= 0x11FF) ||
                (ch >= 0x2E80 && ch <= 0x9FFF) ||
                (ch >= 0xAC00 && ch <= 0xD7AF) ||
                (ch >= 0xF900 && ch <= 0xFAFF) ||
                (ch >= 0xFF01 && ch <= 0xFF60))
            {
                return 1.95;
            }

            if (ch is 'i' or 'l' or 'I' or '!' or '.' or ',' or ':' or ';' or '|' or '\'' or ' ')
            {
                return 0.55;
            }

            if (ch is 'W' or 'M' or 'm' or 'w' or '@' or '%' or 'Đ' or 'Ơ' or 'Ư')
            {
                return 1.35;
            }

            if (char.IsUpper(ch))
            {
                return 1.15;
            }

            return 1.0;
        }

        private bool MatchesSheetFilter(string sheetName)
        {
            if (_sheetNames == null || _sheetNames.Length == 0)
            {
                return true;
            }
            foreach (string name in _sheetNames)
            {
                if (string.Equals(name, sheetName, StringComparison.OrdinalIgnoreCase))
                {
                    return true;
                }
            }
            return false;
        }
    }
}
