using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using NPOI.SS.UserModel;
using NPOI.SS.Util;
using NPOI.XSSF.UserModel;

namespace Jxls.Npoi.Composition
{
    /// <summary>
    /// Options for merging multiple Excel workbooks via <see cref="JxlsWorkbookComposer"/>.
    /// </summary>
    public sealed class WorkbookMergeOptions
    {
        /// <summary>Preserve merged cell regions from source sheets. Defaults to <c>true</c>.</summary>
        public bool CopyMergedRegions { get; set; } = true;

        /// <summary>Preserve cell styles and fonts via a deduplicated style map. Defaults to <c>true</c>.</summary>
        public bool CopyStyles { get; set; } = true;

        /// <summary>Preserve column widths and row heights. Defaults to <c>true</c>.</summary>
        public bool CopyDimensions { get; set; } = true;

        /// <summary>Skip hidden or very-hidden sheets when merging. Defaults to <c>false</c>.</summary>
        public bool SkipHiddenSheets { get; set; } = false;
    }

    /// <summary>
    /// Pure-managed workbook composition engine: merges multiple <c>.xlsx</c>/<c>.xls</c> workbooks into a
    /// single master <c>.xlsx</c> workbook, splits multi-sheet workbooks into individual <c>.xlsx</c> files,
    /// and packages split workbooks directly into a <c>.zip</c> archive.
    /// </summary>
    public static class JxlsWorkbookComposer
    {
        /// <summary>
        /// Merges all sheets from <paramref name="workbookStreams"/> into a single <c>.xlsx</c> workbook written to <paramref name="outputStream"/>.
        /// Automatically deduplicates conflicting sheet names (e.g. <c>Report</c>, <c>Report (2)</c>, <c>Report (3)</c>).
        /// </summary>
        public static void Merge(
            IEnumerable<Stream> workbookStreams,
            Stream outputStream,
            WorkbookMergeOptions? options = null)
        {
            if (workbookStreams == null) throw new ArgumentNullException(nameof(workbookStreams));
            if (outputStream == null) throw new ArgumentNullException(nameof(outputStream));
            options ??= new WorkbookMergeOptions();

            using var targetWb = new XSSFWorkbook();
            var usedNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            foreach (var srcStream in workbookStreams)
            {
                if (srcStream == null) continue;
                using var srcWb = WorkbookFactory.Create(srcStream);
                var styleMap = new Dictionary<short, ICellStyle>();

                for (int s = 0; s < srcWb.NumberOfSheets; s++)
                {
                    if (options.SkipHiddenSheets && (srcWb.IsSheetHidden(s) || srcWb.IsSheetVeryHidden(s)))
                    {
                        continue;
                    }

                    ISheet srcSheet = srcWb.GetSheetAt(s);
                    string targetName = MakeUniqueSheetName(srcSheet.SheetName, usedNames);
                    ISheet dstSheet = targetWb.CreateSheet(targetName);
                    CopySheet(srcWb, srcSheet, targetWb, dstSheet, styleMap, options);
                }
            }

            if (targetWb.NumberOfSheets == 0)
            {
                targetWb.CreateSheet("Sheet1");
            }

            targetWb.Write(outputStream, leaveOpen: true);
        }

        /// <summary>
        /// Merges multiple workbook streams and returns the combined <c>.xlsx</c> bytes.
        /// </summary>
        public static byte[] MergeToBytes(IEnumerable<Stream> workbookStreams, WorkbookMergeOptions? options = null)
        {
            using var ms = new MemoryStream();
            Merge(workbookStreams, ms, options);
            return ms.ToArray();
        }

        /// <summary>
        /// Splits a multi-sheet workbook into individual single-sheet <c>.xlsx</c> byte arrays keyed by sheet name.
        /// </summary>
        public static Dictionary<string, byte[]> SplitBySheet(Stream workbookStream, WorkbookMergeOptions? options = null)
        {
            if (workbookStream == null) throw new ArgumentNullException(nameof(workbookStream));
            options ??= new WorkbookMergeOptions();

            using var srcWb = WorkbookFactory.Create(workbookStream);
            var result = new Dictionary<string, byte[]>(StringComparer.Ordinal);

            for (int s = 0; s < srcWb.NumberOfSheets; s++)
            {
                if (options.SkipHiddenSheets && (srcWb.IsSheetHidden(s) || srcWb.IsSheetVeryHidden(s)))
                {
                    continue;
                }

                ISheet srcSheet = srcWb.GetSheetAt(s);
                using var singleWb = new XSSFWorkbook();
                var styleMap = new Dictionary<short, ICellStyle>();
                ISheet dstSheet = singleWb.CreateSheet(WorkbookUtil.CreateSafeSheetName(srcSheet.SheetName));
                CopySheet(srcWb, srcSheet, singleWb, dstSheet, styleMap, options);

                using var outMs = new MemoryStream();
                singleWb.Write(outMs, leaveOpen: true);
                result[srcSheet.SheetName] = outMs.ToArray();
            }

            return result;
        }

        /// <summary>
        /// Splits a multi-sheet workbook into individual <c>.xlsx</c> files and streams them into a <c>.zip</c> archive.
        /// </summary>
        public static void SplitToZip(
            Stream workbookStream,
            Stream zipOutputStream,
            Func<string, string>? fileNameSelector = null,
            WorkbookMergeOptions? options = null)
        {
            if (workbookStream == null) throw new ArgumentNullException(nameof(workbookStream));
            if (zipOutputStream == null) throw new ArgumentNullException(nameof(zipOutputStream));

            var split = SplitBySheet(workbookStream, options);
            var usedEntries = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            using var archive = new ZipArchive(zipOutputStream, ZipArchiveMode.Create, leaveOpen: true);
            foreach (var kv in split)
            {
                string rawName = fileNameSelector != null ? fileNameSelector(kv.Key) : SanitizeFileName(kv.Key) + ".xlsx";
                if (!rawName.EndsWith(".xlsx", StringComparison.OrdinalIgnoreCase))
                {
                    rawName += ".xlsx";
                }

                string entryName = rawName;
                int dup = 2;
                while (!usedEntries.Add(entryName))
                {
                    string stem = Path.GetFileNameWithoutExtension(rawName);
                    entryName = $"{stem}_{dup++}.xlsx";
                }

                var entry = archive.CreateEntry(entryName, CompressionLevel.Optimal);
                using var entryStream = entry.Open();
                entryStream.Write(kv.Value, 0, kv.Value.Length);
            }
        }

        private static void CopySheet(
            IWorkbook srcWb,
            ISheet srcSheet,
            IWorkbook dstWb,
            ISheet dstSheet,
            Dictionary<short, ICellStyle> styleMap,
            WorkbookMergeOptions options)
        {
            dstSheet.DefaultColumnWidth = srcSheet.DefaultColumnWidth;
            dstSheet.DefaultRowHeight = srcSheet.DefaultRowHeight;

            int firstRow = Math.Max(0, srcSheet.FirstRowNum);
            int lastRow = srcSheet.LastRowNum;
            int maxCol = 0;

            for (int r = firstRow; r <= lastRow; r++)
            {
                IRow? srcRow = srcSheet.GetRow(r);
                if (srcRow == null) continue;

                IRow dstRow = dstSheet.CreateRow(r);
                if (options.CopyDimensions && srcRow.Height >= 0)
                {
                    dstRow.Height = srcRow.Height;
                }

                if (srcRow.LastCellNum > maxCol) maxCol = srcRow.LastCellNum;

                for (int c = srcRow.FirstCellNum; c >= 0 && c < srcRow.LastCellNum; c++)
                {
                    ICell? srcCell = srcRow.GetCell(c);
                    if (srcCell == null) continue;

                    ICell dstCell = dstRow.CreateCell(c);
                    CopyCellValue(srcCell, dstCell);

                    if (options.CopyStyles && srcCell.CellStyle != null)
                    {
                        short idx = srcCell.CellStyle.Index;
                        if (!styleMap.TryGetValue(idx, out ICellStyle? dstStyle))
                        {
                            dstStyle = dstWb.CreateCellStyle();
                            try
                            {
                                dstStyle.CloneStyleFrom(srcCell.CellStyle);
                            }
                            catch
                            {
                                // Fallback for cross-format HSSF -> XSSF style cloning
                                dstStyle.Alignment = srcCell.CellStyle.Alignment;
                                dstStyle.VerticalAlignment = srcCell.CellStyle.VerticalAlignment;
                                dstStyle.WrapText = srcCell.CellStyle.WrapText;
                                dstStyle.BorderTop = srcCell.CellStyle.BorderTop;
                                dstStyle.BorderBottom = srcCell.CellStyle.BorderBottom;
                                dstStyle.BorderLeft = srcCell.CellStyle.BorderLeft;
                                dstStyle.BorderRight = srcCell.CellStyle.BorderRight;
                            }
                            styleMap[idx] = dstStyle;
                        }
                        dstCell.CellStyle = dstStyle;
                    }
                }
            }

            if (options.CopyDimensions)
            {
                for (int c = 0; c < maxCol; c++)
                {
                    int w = (int)srcSheet.GetColumnWidth(c);
                    if (w > 0) dstSheet.SetColumnWidth(c, w);
                }
            }

            if (options.CopyMergedRegions)
            {
                for (int m = 0; m < srcSheet.NumMergedRegions; m++)
                {
                    var region = srcSheet.GetMergedRegion(m);
                    if (region != null)
                    {
                        dstSheet.AddMergedRegion(region.Copy());
                    }
                }
            }
        }

        private static void CopyCellValue(ICell src, ICell dst)
        {
            switch (src.CellType)
            {
                case CellType.Numeric:
                    dst.SetCellValue(src.NumericCellValue);
                    break;
                case CellType.String:
                    dst.SetCellValue(src.StringCellValue);
                    break;
                case CellType.Boolean:
                    dst.SetCellValue(src.BooleanCellValue);
                    break;
                case CellType.Formula:
                    dst.SetCellFormula(src.CellFormula);
                    break;
                case CellType.Error:
                    dst.SetCellErrorValue(src.ErrorCellValue);
                    break;
                default:
                    dst.SetBlank();
                    break;
            }
        }

        private static string MakeUniqueSheetName(string desired, HashSet<string> usedNames)
        {
            string safe = WorkbookUtil.CreateSafeSheetName(string.IsNullOrWhiteSpace(desired) ? "Sheet" : desired);
            if (usedNames.Add(safe)) return safe;

            for (int i = 2; i < 10000; i++)
            {
                string suffix = $" ({i})";
                int maxStemLen = Math.Max(1, 31 - suffix.Length);
                string stem = safe.Length > maxStemLen ? safe.Substring(0, maxStemLen) : safe;
                string candidate = stem + suffix;
                if (usedNames.Add(candidate)) return candidate;
            }

            return WorkbookUtil.CreateSafeSheetName(Guid.NewGuid().ToString("N").Substring(0, 12));
        }

        private static string SanitizeFileName(string name)
        {
            var invalid = Path.GetInvalidFileNameChars();
            var chars = name.ToCharArray();
            for (int i = 0; i < chars.Length; i++)
            {
                if (Array.IndexOf(invalid, chars[i]) >= 0) chars[i] = '_';
            }
            string cleaned = new string(chars).Trim();
            return string.IsNullOrEmpty(cleaned) ? "sheet" : cleaned;
        }
    }
}
