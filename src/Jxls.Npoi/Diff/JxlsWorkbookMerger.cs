using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using NPOI.SS.UserModel;
using NPOI.SS.Util;
using NPOI.XSSF.UserModel;

namespace Jxls.Npoi.Diff
{
    /// <summary>
    /// Performs a pure-managed 3-way merge of Excel workbooks (<c>base</c>, <c>ours</c>, <c>theirs</c>)
    /// with automatic non-conflicting edit resolution, conflict highlighting + cell comments,
    /// and an optional <c>_MergeAudit</c> revision trail worksheet.
    /// </summary>
    public static class JxlsWorkbookMerger
    {
        public static WorkbookMergeReport MergeFiles(
            string basePath,
            string oursPath,
            string theirsPath,
            string outputPath,
            WorkbookMergeOptions? options = null)
        {
            if (string.IsNullOrWhiteSpace(basePath)) throw new ArgumentException("Base path must not be empty.", nameof(basePath));
            if (string.IsNullOrWhiteSpace(oursPath)) throw new ArgumentException("Ours path must not be empty.", nameof(oursPath));
            if (string.IsNullOrWhiteSpace(theirsPath)) throw new ArgumentException("Theirs path must not be empty.", nameof(theirsPath));
            if (string.IsNullOrWhiteSpace(outputPath)) throw new ArgumentException("Output path must not be empty.", nameof(outputPath));

            using var baseFs = File.OpenRead(basePath);
            using var oursFs = File.OpenRead(oursPath);
            using var theirsFs = File.OpenRead(theirsPath);
            using var outMs = new MemoryStream();

            var report = Merge(baseFs, oursFs, theirsFs, outMs, options);
            string? dir = Path.GetDirectoryName(outputPath);
            if (!string.IsNullOrEmpty(dir) && !Directory.Exists(dir)) Directory.CreateDirectory(dir);
            File.WriteAllBytes(outputPath, outMs.ToArray());
            return report;
        }

        public static WorkbookMergeReport Merge(
            Stream baseStream,
            Stream oursStream,
            Stream theirsStream,
            Stream outputStream,
            WorkbookMergeOptions? options = null)
        {
            if (baseStream == null) throw new ArgumentNullException(nameof(baseStream));
            if (oursStream == null) throw new ArgumentNullException(nameof(oursStream));
            if (theirsStream == null) throw new ArgumentNullException(nameof(theirsStream));
            if (outputStream == null) throw new ArgumentNullException(nameof(outputStream));

            options ??= new WorkbookMergeOptions();

            byte[] baseBytes = ReadAllBytes(baseStream);
            byte[] oursBytes = ReadAllBytes(oursStream);
            byte[] theirsBytes = ReadAllBytes(theirsStream);

            using var baseWb = OpenWorkbook(baseBytes);
            using var theirsWb = OpenWorkbook(theirsBytes);
            // Start output workbook as a clone of ours so all styles, charts, and layout are preserved
            using var mergedWb = OpenWorkbook(oursBytes);

            var report = new WorkbookMergeReport();
            var conflictStyleCache = new Dictionary<short, ICellStyle>();

            // Collect ordered union of sheet names across ours, theirs, and base
            var sheetNames = new List<string>();
            var seenSheets = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            void CollectSheets(IWorkbook wb)
            {
                for (int i = 0; i < wb.NumberOfSheets; i++)
                {
                    string name = wb.GetSheetName(i);
                    if (string.Equals(name, options.AuditSheetName, StringComparison.OrdinalIgnoreCase)) continue;
                    if (seenSheets.Add(name)) sheetNames.Add(name);
                }
            }

            CollectSheets(mergedWb);
            CollectSheets(theirsWb);
            CollectSheets(baseWb);

            foreach (string sheetName in sheetNames)
            {
                ISheet? baseSheet = baseWb.GetSheet(sheetName);
                ISheet? oursSheet = mergedWb.GetSheet(sheetName);
                ISheet? theirsSheet = theirsWb.GetSheet(sheetName);

                // If sheet was newly added in theirs (didn't exist in base or ours), create and copy it
                if (oursSheet == null && theirsSheet != null && baseSheet == null)
                {
                    oursSheet = mergedWb.CreateSheet(sheetName);
                    CopyAllCellsFromTheirs(theirsSheet, oursSheet, sheetName, report);
                    continue;
                }

                // If sheet was deleted in ours or doesn't exist in ours/theirs, skip
                if (oursSheet == null) continue;

                MergeSheet(baseSheet, oursSheet, theirsSheet, mergedWb, sheetName, options, report, conflictStyleCache);
            }

            if (options.IncludeAuditSheet)
            {
                WriteAuditSheet(mergedWb, options.AuditSheetName, report);
            }

            mergedWb.Write(outputStream, leaveOpen: true);
            return report;
        }

        private static void CopyAllCellsFromTheirs(
            ISheet theirsSheet,
            ISheet targetSheet,
            string sheetName,
            WorkbookMergeReport report)
        {
            for (int r = 0; r <= theirsSheet.LastRowNum; r++)
            {
                var srcRow = theirsSheet.GetRow(r);
                if (srcRow == null) continue;
                var dstRow = targetSheet.GetRow(r) ?? targetSheet.CreateRow(r);
                for (int c = 0; c < srcRow.LastCellNum; c++)
                {
                    var srcCell = srcRow.GetCell(c);
                    if (srcCell == null || srcCell.CellType == CellType.Blank) continue;
                    var dstCell = dstRow.GetCell(c) ?? dstRow.CreateCell(c);
                    CopyCellValue(srcCell, dstCell);
                    string addr = new CellReference(r, c).FormatAsString();
                    string? val = Snapshot(srcCell).Display;
                    report.AutoMergedFromTheirs++;
                    report.Changes.Add(new MergeChangeEntry(sheetName, addr, "Theirs (New Sheet)", null, null, val, val));
                }
            }
        }

        private static void MergeSheet(
            ISheet? baseSheet,
            ISheet oursSheet,
            ISheet? theirsSheet,
            IWorkbook mergedWb,
            string sheetName,
            WorkbookMergeOptions options,
            WorkbookMergeReport report,
            Dictionary<short, ICellStyle> conflictStyleCache)
        {
            int maxRow = Math.Max(
                baseSheet?.LastRowNum ?? -1,
                Math.Max(oursSheet.LastRowNum, theirsSheet?.LastRowNum ?? -1));

            for (int r = 0; r <= maxRow; r++)
            {
                var baseRow = baseSheet?.GetRow(r);
                var oursRow = oursSheet.GetRow(r);
                var theirsRow = theirsSheet?.GetRow(r);

                if (baseRow == null && oursRow == null && theirsRow == null) continue;

                int maxCol = Math.Max(
                    baseRow?.LastCellNum ?? 0,
                    Math.Max(oursRow?.LastCellNum ?? 0, theirsRow?.LastCellNum ?? 0));

                for (int c = 0; c < maxCol; c++)
                {
                    var baseCell = baseRow?.GetCell(c);
                    var oursCell = oursRow?.GetCell(c);
                    var theirsCell = theirsRow?.GetCell(c);

                    var baseSnap = Snapshot(baseCell);
                    var oursSnap = Snapshot(oursCell);
                    var theirsSnap = Snapshot(theirsCell);

                    bool oursChanged = !SnapshotsEqual(baseSnap, oursSnap, options.NumericTolerance);
                    bool theirsChanged = !SnapshotsEqual(baseSnap, theirsSnap, options.NumericTolerance);

                    if (!oursChanged && !theirsChanged) continue;

                    string addr = new CellReference(r, c).FormatAsString();

                    if (oursChanged && !theirsChanged)
                    {
                        report.AutoMergedFromOurs++;
                        report.Changes.Add(new MergeChangeEntry(
                            sheetName, addr, "Ours", baseSnap.Display, oursSnap.Display, theirsSnap.Display, oursSnap.Display));
                    }
                    else if (!oursChanged && theirsChanged)
                    {
                        ApplyCellToTarget(oursSheet, r, c, theirsCell);
                        report.AutoMergedFromTheirs++;
                        report.Changes.Add(new MergeChangeEntry(
                            sheetName, addr, "Theirs", baseSnap.Display, oursSnap.Display, theirsSnap.Display, theirsSnap.Display));
                    }
                    else
                    {
                        // Both changed
                        if (SnapshotsEqual(oursSnap, theirsSnap, options.NumericTolerance))
                        {
                            report.AutoMergedFromOurs++;
                            report.Changes.Add(new MergeChangeEntry(
                                sheetName, addr, "Convergent", baseSnap.Display, oursSnap.Display, theirsSnap.Display, oursSnap.Display));
                            continue;
                        }

                        // True 3-way conflict
                        string resolution;
                        string? finalDisplay;

                        switch (options.ConflictStrategy)
                        {
                            case MergeConflictStrategy.Ours:
                                resolution = "Ours";
                                finalDisplay = oursSnap.Display;
                                break;
                            case MergeConflictStrategy.Theirs:
                                ApplyCellToTarget(oursSheet, r, c, theirsCell);
                                resolution = "Theirs";
                                finalDisplay = theirsSnap.Display;
                                break;
                            default:
                                resolution = "Conflict";
                                finalDisplay = oursSnap.Display;
                                MarkConflictCell(mergedWb, oursSheet, r, c, baseSnap.Display, oursSnap.Display, theirsSnap.Display, options, conflictStyleCache);
                                break;
                        }

                        report.Conflicts.Add(new MergeConflict(
                            sheetName, addr, baseSnap.Display, oursSnap.Display, theirsSnap.Display, resolution));
                        report.Changes.Add(new MergeChangeEntry(
                            sheetName, addr, $"Conflict ({resolution})", baseSnap.Display, oursSnap.Display, theirsSnap.Display, finalDisplay));
                    }
                }
            }
        }

        private static void ApplyCellToTarget(ISheet targetSheet, int rowIndex, int colIndex, ICell? sourceCell)
        {
            var row = targetSheet.GetRow(rowIndex) ?? targetSheet.CreateRow(rowIndex);
            if (sourceCell == null || sourceCell.CellType == CellType.Blank)
            {
                var existing = row.GetCell(colIndex);
                existing?.SetBlank();
                return;
            }

            var targetCell = row.GetCell(colIndex) ?? row.CreateCell(colIndex);
            CopyCellValue(sourceCell, targetCell);
        }

        private static void CopyCellValue(ICell source, ICell target)
        {
            switch (source.CellType)
            {
                case CellType.String:
                    target.SetCellValue(source.StringCellValue);
                    break;
                case CellType.Numeric:
                    target.SetCellValue(source.NumericCellValue);
                    break;
                case CellType.Boolean:
                    target.SetCellValue(source.BooleanCellValue);
                    break;
                case CellType.Formula:
                    target.SetCellFormula(source.CellFormula);
                    break;
                case CellType.Error:
                    target.SetCellErrorValue(source.ErrorCellValue);
                    break;
                default:
                    target.SetBlank();
                    break;
            }
        }

        private static void MarkConflictCell(
            IWorkbook wb,
            ISheet sheet,
            int rowIndex,
            int colIndex,
            string? baseVal,
            string? oursVal,
            string? theirsVal,
            WorkbookMergeOptions options,
            Dictionary<short, ICellStyle> conflictStyleCache)
        {
            var row = sheet.GetRow(rowIndex) ?? sheet.CreateRow(rowIndex);
            var cell = row.GetCell(colIndex) ?? row.CreateCell(colIndex);

            short origStyleIdx = cell.CellStyle?.Index ?? 0;
            if (!conflictStyleCache.TryGetValue(origStyleIdx, out var conflictStyle))
            {
                conflictStyle = wb.CreateCellStyle();
                if (cell.CellStyle != null) conflictStyle.CloneStyleFrom(cell.CellStyle);
                conflictStyle.FillForegroundColor = IndexedColors.LightOrange.Index;
                conflictStyle.FillPattern = FillPattern.SolidForeground;
                conflictStyleCache[origStyleIdx] = conflictStyle;
            }
            cell.CellStyle = conflictStyle;

            // Attach or replace cell comment recording Base / Ours / Theirs
            if (cell.CellComment != null)
            {
                cell.RemoveCellComment();
            }

            var factory = wb.GetCreationHelper();
            var drawing = sheet.CreateDrawingPatriarch();
            var anchor = factory.CreateClientAnchor();
            anchor.Col1 = colIndex;
            anchor.Col2 = colIndex + 3;
            anchor.Row1 = rowIndex;
            anchor.Row2 = rowIndex + 4;

            var comment = drawing.CreateCellComment(anchor);
            comment.Author = options.ConflictAuthor;
            comment.String = factory.CreateRichTextString(
                $"[MERGE CONFLICT]\nBase: {baseVal ?? "<empty>"}\nOurs: {oursVal ?? "<empty>"}\nTheirs: {theirsVal ?? "<empty>"}");
            cell.CellComment = comment;
        }

        private static void WriteAuditSheet(IWorkbook wb, string auditSheetName, WorkbookMergeReport report)
        {
            int existingIdx = wb.GetSheetIndex(auditSheetName);
            if (existingIdx >= 0) wb.RemoveSheetAt(existingIdx);

            var sheet = wb.CreateSheet(auditSheetName);
            var headerStyle = wb.CreateCellStyle();
            var headerFont = wb.CreateFont();
            headerFont.IsBold = true;
            headerStyle.SetFont(headerFont);
            headerStyle.FillForegroundColor = IndexedColors.Grey25Percent.Index;
            headerStyle.FillPattern = FillPattern.SolidForeground;

            string[] headers = { "Sheet", "Cell", "Status", "Base", "Ours", "Theirs", "Final" };
            var headerRow = sheet.CreateRow(0);
            for (int c = 0; c < headers.Length; c++)
            {
                var cell = headerRow.CreateCell(c);
                cell.SetCellValue(headers[c]);
                cell.CellStyle = headerStyle;
            }

            for (int i = 0; i < report.Changes.Count; i++)
            {
                var entry = report.Changes[i];
                var row = sheet.CreateRow(i + 1);
                row.CreateCell(0).SetCellValue(entry.SheetName);
                row.CreateCell(1).SetCellValue(entry.CellAddress);
                row.CreateCell(2).SetCellValue(entry.Status);
                row.CreateCell(3).SetCellValue(entry.BaseValue ?? string.Empty);
                row.CreateCell(4).SetCellValue(entry.OursValue ?? string.Empty);
                row.CreateCell(5).SetCellValue(entry.TheirsValue ?? string.Empty);
                row.CreateCell(6).SetCellValue(entry.FinalValue ?? string.Empty);
            }
        }

        private readonly struct CellSnapshot
        {
            public readonly CellType Kind;
            public readonly string? Text;
            public readonly double Number;
            public readonly bool Bool;
            public readonly string? Display;

            public CellSnapshot(CellType kind, string? text, double number, bool b, string? display)
            {
                Kind = kind;
                Text = text;
                Number = number;
                Bool = b;
                Display = display;
            }
        }

        private static CellSnapshot Snapshot(ICell? cell)
        {
            if (cell == null || cell.CellType == CellType.Blank)
                return new CellSnapshot(CellType.Blank, null, 0, false, null);

            switch (cell.CellType)
            {
                case CellType.String:
                    string s = cell.StringCellValue ?? string.Empty;
                    return string.IsNullOrEmpty(s)
                        ? new CellSnapshot(CellType.Blank, null, 0, false, null)
                        : new CellSnapshot(CellType.String, s, 0, false, s);
                case CellType.Numeric:
                    double d = cell.NumericCellValue;
                    return new CellSnapshot(CellType.Numeric, null, d, false, d.ToString("G15", CultureInfo.InvariantCulture));
                case CellType.Boolean:
                    bool b = cell.BooleanCellValue;
                    return new CellSnapshot(CellType.Boolean, null, 0, b, b ? "TRUE" : "FALSE");
                case CellType.Formula:
                    string f = cell.CellFormula ?? string.Empty;
                    return new CellSnapshot(CellType.Formula, f, 0, false, "=" + f);
                case CellType.Error:
                    string e = FormulaError.ForInt(cell.ErrorCellValue).String;
                    return new CellSnapshot(CellType.Error, e, 0, false, e);
                default:
                    return new CellSnapshot(CellType.Blank, null, 0, false, null);
            }
        }

        private static bool SnapshotsEqual(CellSnapshot a, CellSnapshot b, double numericTolerance)
        {
            if (a.Kind != b.Kind) return false;
            return a.Kind switch
            {
                CellType.Blank => true,
                CellType.Numeric => Math.Abs(a.Number - b.Number) <= numericTolerance,
                CellType.Boolean => a.Bool == b.Bool,
                CellType.Formula => string.Equals(a.Text, b.Text, StringComparison.OrdinalIgnoreCase),
                _ => string.Equals(a.Text, b.Text, StringComparison.Ordinal)
            };
        }

        private static IWorkbook OpenWorkbook(byte[] bytes)
        {
            using var ms = new MemoryStream(bytes, writable: false);
            return WorkbookFactory.Create(ms);
        }

        private static byte[] ReadAllBytes(Stream stream)
        {
            if (stream.CanSeek) stream.Position = 0;
            using var ms = new MemoryStream();
            stream.CopyTo(ms);
            return ms.ToArray();
        }
    }
}
