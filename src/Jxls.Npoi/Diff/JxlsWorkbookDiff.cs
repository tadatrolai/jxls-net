using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using NPOI.SS.UserModel;
using NPOI.SS.Util;
using NPOI.XSSF.UserModel;

namespace Jxls.Npoi.Diff
{
    /// <summary>
    /// Compares two Excel workbooks (<c>.xlsx</c> / <c>.xls</c>) cell-by-cell for snapshot regression testing
    /// and CI/CD verification. Detects added/removed sheets, value changes, formula changes, style changes,
    /// and merged region differences.
    /// </summary>
    public static class JxlsWorkbookDiff
    {
        public static WorkbookDiffResult CompareFiles(
            string expectedPath,
            string actualPath,
            WorkbookDiffOptions? options = null)
        {
            if (string.IsNullOrWhiteSpace(expectedPath))
                throw new ArgumentException("Expected path must not be null or empty.", nameof(expectedPath));
            if (string.IsNullOrWhiteSpace(actualPath))
                throw new ArgumentException("Actual path must not be null or empty.", nameof(actualPath));

            using var expectedFs = File.OpenRead(expectedPath);
            using var actualFs = File.OpenRead(actualPath);
            return Compare(expectedFs, actualFs, options);
        }

        public static WorkbookDiffResult Compare(
            Stream expectedStream,
            Stream actualStream,
            WorkbookDiffOptions? options = null)
        {
            if (expectedStream == null) throw new ArgumentNullException(nameof(expectedStream));
            if (actualStream == null) throw new ArgumentNullException(nameof(actualStream));

            using var expectedWb = OpenNonClosing(expectedStream);
            using var actualWb = OpenNonClosing(actualStream);
            return Compare(expectedWb, actualWb, options);
        }

        public static WorkbookDiffResult Compare(
            IWorkbook expected,
            IWorkbook actual,
            WorkbookDiffOptions? options = null)
        {
            if (expected == null) throw new ArgumentNullException(nameof(expected));
            if (actual == null) throw new ArgumentNullException(nameof(actual));

            options ??= new WorkbookDiffOptions();
            var diffs = new List<WorkbookDiffEntry>();

            var expectedSheets = GetSheetMap(expected, options.IgnoreSheetNames);
            var actualSheets = GetSheetMap(actual, options.IgnoreSheetNames);

            foreach (var kv in expectedSheets)
            {
                if (!actualSheets.ContainsKey(kv.Key))
                {
                    diffs.Add(new WorkbookDiffEntry(
                        WorkbookDiffKind.SheetRemoved,
                        kv.Key,
                        null,
                        kv.Key,
                        null,
                        $"Worksheet '{kv.Key}' was removed."));
                }
            }

            foreach (var kv in actualSheets)
            {
                if (!expectedSheets.ContainsKey(kv.Key))
                {
                    diffs.Add(new WorkbookDiffEntry(
                        WorkbookDiffKind.SheetAdded,
                        kv.Key,
                        null,
                        null,
                        kv.Key,
                        $"Worksheet '{kv.Key}' was added."));
                }
            }

            foreach (var kv in expectedSheets)
            {
                if (!actualSheets.TryGetValue(kv.Key, out var actualSheet)) continue;
                CompareSheet(expected, kv.Value, actual, actualSheet, options, diffs);
            }

            return new WorkbookDiffResult(diffs);
        }

        private static void CompareSheet(
            IWorkbook expectedWb,
            ISheet expectedSheet,
            IWorkbook actualWb,
            ISheet actualSheet,
            WorkbookDiffOptions options,
            List<WorkbookDiffEntry> diffs)
        {
            string sheetName = expectedSheet.SheetName;
            int maxRow = Math.Max(expectedSheet.LastRowNum, actualSheet.LastRowNum);

            for (int r = 0; r <= maxRow; r++)
            {
                var expRow = expectedSheet.GetRow(r);
                var actRow = actualSheet.GetRow(r);
                if (expRow == null && actRow == null) continue;

                int maxCol = Math.Max(expRow?.LastCellNum ?? 0, actRow?.LastCellNum ?? 0);
                for (int c = 0; c < maxCol; c++)
                {
                    var expCell = expRow?.GetCell(c);
                    var actCell = actRow?.GetCell(c);

                    bool expBlank = IsBlank(expCell);
                    bool actBlank = IsBlank(actCell);
                    if (expBlank && actBlank) continue;

                    string cellA1 = $"{CellReference.ConvertNumToColString(c)}{r + 1}";

                    // 1. Formula comparison
                    if (!options.IgnoreFormulas)
                    {
                        string? expFormula = expCell?.CellType == CellType.Formula ? expCell.CellFormula : null;
                        string? actFormula = actCell?.CellType == CellType.Formula ? actCell.CellFormula : null;
                        if (!string.Equals(expFormula, actFormula, StringComparison.Ordinal))
                        {
                            diffs.Add(new WorkbookDiffEntry(
                                WorkbookDiffKind.FormulaChanged,
                                sheetName,
                                cellA1,
                                expFormula != null ? "=" + expFormula : null,
                                actFormula != null ? "=" + actFormula : null,
                                $"Formula changed from '{(expFormula != null ? "=" + expFormula : "<none>")}' to '{(actFormula != null ? "=" + actFormula : "<none>")}'."));
                        }
                    }

                    // 2. Value comparison
                    if (!ValuesEqual(expCell, actCell, options.NumericTolerance, out string? expDisplay, out string? actDisplay))
                    {
                        diffs.Add(new WorkbookDiffEntry(
                            WorkbookDiffKind.ValueChanged,
                            sheetName,
                            cellA1,
                            expDisplay,
                            actDisplay,
                            $"Value changed from '{expDisplay ?? "<empty>"}' to '{actDisplay ?? "<empty>"}'."));
                    }

                    // 3. Style comparison
                    if (!options.IgnoreStyles)
                    {
                        string expStyle = GetStyleSignature(expectedWb, expCell);
                        string actStyle = GetStyleSignature(actualWb, actCell);
                        if (!string.Equals(expStyle, actStyle, StringComparison.Ordinal))
                        {
                            diffs.Add(new WorkbookDiffEntry(
                                WorkbookDiffKind.StyleChanged,
                                sheetName,
                                cellA1,
                                expStyle,
                                actStyle,
                                $"Style changed from [{expStyle}] to [{actStyle}]."));
                        }
                    }
                }
            }

            // 4. Merged regions
            if (!options.IgnoreMergedRegions)
            {
                var expMerges = GetMergedRegions(expectedSheet);
                var actMerges = GetMergedRegions(actualSheet);

                foreach (var m in expMerges.Except(actMerges))
                {
                    diffs.Add(new WorkbookDiffEntry(
                        WorkbookDiffKind.MergedRegionRemoved,
                        sheetName,
                        m,
                        m,
                        null,
                        $"Merged region '{m}' was removed."));
                }

                foreach (var m in actMerges.Except(expMerges))
                {
                    diffs.Add(new WorkbookDiffEntry(
                        WorkbookDiffKind.MergedRegionAdded,
                        sheetName,
                        m,
                        null,
                        m,
                        $"Merged region '{m}' was added."));
                }
            }
        }

        private static bool ValuesEqual(
            ICell? exp,
            ICell? act,
            double tolerance,
            out string? expStr,
            out string? actStr)
        {
            expStr = FormatCellValue(exp);
            actStr = FormatCellValue(act);

            if (IsBlank(exp) && IsBlank(act)) return true;
            if (IsBlank(exp) || IsBlank(act)) return false;

            if (TryGetNumericValue(exp!, out double d1) && TryGetNumericValue(act!, out double d2))
            {
                return Math.Abs(d1 - d2) <= tolerance;
            }

            return string.Equals(expStr, actStr, StringComparison.Ordinal);
        }

        private static bool TryGetNumericValue(ICell cell, out double value)
        {
            var effective = cell.CellType == CellType.Formula ? cell.CachedFormulaResultType : cell.CellType;
            if (effective == CellType.Numeric && !DateUtil.IsCellDateFormatted(cell))
            {
                value = cell.NumericCellValue;
                return true;
            }
            value = 0;
            return false;
        }

        private static string? FormatCellValue(ICell? cell)
        {
            if (IsBlank(cell)) return null;
            var effective = cell!.CellType == CellType.Formula ? cell.CachedFormulaResultType : cell.CellType;
            return effective switch
            {
                CellType.String => cell.StringCellValue,
                CellType.Numeric => DateUtil.IsCellDateFormatted(cell)
                    ? cell.DateCellValue?.ToString("yyyy-MM-ddTHH:mm:ss", CultureInfo.InvariantCulture)
                    : cell.NumericCellValue.ToString("G15", CultureInfo.InvariantCulture),
                CellType.Boolean => cell.BooleanCellValue ? "TRUE" : "FALSE",
                CellType.Error => $"#ERR({cell.ErrorCellValue})",
                _ => null
            };
        }

        private static bool IsBlank(ICell? cell)
        {
            if (cell == null || cell.CellType == CellType.Blank) return true;
            if (cell.CellType == CellType.String && string.IsNullOrEmpty(cell.StringCellValue)) return true;
            return false;
        }

        private static string GetStyleSignature(IWorkbook wb, ICell? cell)
        {
            if (cell?.CellStyle == null) return "default";
            var st = cell.CellStyle;
            var font = wb.GetFontAt(st.FontIndex);
            string fmt = st.GetDataFormatString() ?? "General";
            string bgHex = string.Empty;
            if (st is XSSFCellStyle xst && xst.FillPattern != FillPattern.NoFill)
            {
                var rgb = (xst.FillForegroundColorColor as XSSFColor)?.RGB;
                if (rgb != null && rgb.Length >= 3)
                {
                    bgHex = $"#{rgb[0]:X2}{rgb[1]:X2}{rgb[2]:X2}";
                }
            }

            return $"fmt={fmt};font={font?.FontName}/{font?.FontHeightInPoints:F0}/b={(font?.IsBold == true ? 1 : 0)}/i={(font?.IsItalic == true ? 1 : 0)};align={st.Alignment};bg={bgHex}";
        }

        private static HashSet<string> GetMergedRegions(ISheet sheet)
        {
            var set = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            for (int i = 0; i < sheet.NumMergedRegions; i++)
            {
                var region = sheet.GetMergedRegion(i);
                if (region != null) set.Add(region.FormatAsString());
            }
            return set;
        }

        private static Dictionary<string, ISheet> GetSheetMap(IWorkbook wb, HashSet<string> ignoreSheets)
        {
            var map = new Dictionary<string, ISheet>(StringComparer.OrdinalIgnoreCase);
            for (int i = 0; i < wb.NumberOfSheets; i++)
            {
                var s = wb.GetSheetAt(i);
                if (!ignoreSheets.Contains(s.SheetName))
                {
                    map[s.SheetName] = s;
                }
            }
            return map;
        }

        private static IWorkbook OpenNonClosing(Stream stream)
        {
            if (stream.CanSeek) stream.Position = 0;
            using var ms = new MemoryStream();
            stream.CopyTo(ms);
            ms.Position = 0;
            return WorkbookFactory.Create(ms);
        }
    }
}
