using System;
using System.Collections.Generic;
using System.IO;
using System.Reflection;
using System.Security.Cryptography.X509Certificates;
using Jxls.Area;
using Jxls.Builder;
using Jxls.Command;
using Jxls.Common;
using Jxls.Logging;
using Jxls.Npoi.Optimization;
using Jxls.Npoi.Security;
using NPOI.OpenXmlFormats.Spreadsheet;
using NPOI.SS.UserModel;
using NPOI.SS.Util;
using NPOI.XSSF.Streaming;
using NPOI.XSSF.UserModel;

namespace Jxls.Transform.Npoi
{
    /// <summary>
    /// NPOI implementation of <see cref="ITransformer"/>.
    /// </summary>
    public class NpoiTransformer : AbstractTransformer, IDisposable
    {
        private readonly bool _isSxsff;
        private IJxlsLogger _logger = new PoiExceptionLogger();
        private ISheetCreator? _sheetCreator;
        private bool _disposed;

        // Index for fast lookup of merged regions on destination sheets.
        // Key: "sheetName!row,col" of the first cell of the merged region.
        private readonly Dictionary<string, CellRangeAddress> _mergedRegionIndex = new(StringComparer.Ordinal);

        public IWorkbook Workbook { get; protected set; }
        public Stream? OutputStream { get; protected set; }
        public Stream? InputStream { get; set; }
        public string? OutputPassword { get; set; }
        public bool UseAgileEncryption { get; set; } = true;
        public X509Certificate2? SigningCertificate { get; set; }
        public WorkbookThemeOptions? ThemeOptions { get; set; }
        public PrivacyScrubOptions? PrivacyScrubOptions { get; set; }
        public SensitivityLabelOptions? SensitivityLabel { get; set; }
        public WorkbookOptimizationOptions? OptimizationOptions { get; set; }

        public Jxls.Npoi.Template.ISubTemplateResolver? SubTemplateResolver { get; set; }
        public override bool IsForwardOnly => IsStreaming;
        protected bool IsStreaming => _isSxsff;

        public override IJxlsLogger Logger
        {
            get => _logger ?? throw new JxlsException("Transformer has no logger");
            set => _logger = value ?? throw new ArgumentNullException(nameof(value));
        }

        public NpoiTransformer(IWorkbook workbook, bool streaming)
            : this(workbook, streaming, SXSSFWorkbook.DEFAULT_WINDOW_SIZE, false, false)
        {
        }

        public NpoiTransformer(
            IWorkbook workbook,
            bool streaming,
            int rowAccessWindowSize,
            bool compressTmpFiles,
            bool useSharedStringsTable)
        {
            Workbook = workbook ?? throw new ArgumentNullException(nameof(workbook));
            _isSxsff = streaming;
            ReadCellData();
            if (_isSxsff)
            {
                if (Workbook is XSSFWorkbook xwb)
                {
                    Workbook = new SXSSFWorkbook(xwb, rowAccessWindowSize, compressTmpFiles, useSharedStringsTable);
                }
                else
                {
                    throw new ArgumentException("Failed to create NPOI Transformer using SXSSF API as the input workbook is not XSSFWorkbook");
                }
            }
        }

        protected virtual void ReadCellData()
        {
            int numberOfSheets = Workbook.NumberOfSheets;
            for (int i = 0; i < numberOfSheets; i++)
            {
                ISheet sheet = Workbook.GetSheetAt(i);
                SheetData sheetData = NpoiSheetData.CreateSheetData(sheet, this);
                if (sheetData.SheetName != null)
                {
                    SheetMap[sheetData.SheetName] = sheetData;
                }
            }
        }

        public override void Transform(CellRef srcCellRef, CellRef targetCellRef, IContext context, bool updateRowHeightFlag)
        {
            CellData? cellData = IsTransformable(srcCellRef, targetCellRef);
            if (cellData == null)
            {
                return;
            }
            ISheet destSheet = GetSheet(srcCellRef, targetCellRef);
            IRow destRow = GetRow(srcCellRef, targetCellRef, destSheet);
            TransformCell(srcCellRef, targetCellRef, context, updateRowHeightFlag, cellData, destSheet, destRow);
        }

        protected virtual CellData? IsTransformable(CellRef srcCellRef, CellRef? targetCellRef)
        {
            CellData? cellData = GetCellData(srcCellRef);
            if (cellData != null)
            {
                if (targetCellRef == null || targetCellRef.SheetName == null)
                {
                    Logger.Info($"targetCellRef is null or has empty sheet name, cellRef={targetCellRef}");
                    return null;
                }
            }
            return cellData;
        }

        protected virtual ISheet GetSheet(CellRef srcCellRef, CellRef targetCellRef)
        {
            string targetSheetName = targetCellRef.SheetName!;
            ISheet? sheet = Workbook.GetSheet(targetSheetName);
            if (sheet == null)
            {
                if (_sheetCreator == null)
                {
                    throw new JxlsException("Can not create sheet!");
                }
                sheet = (ISheet)_sheetCreator.CreateSheet(Workbook, srcCellRef.SheetName!, targetSheetName);
            }
            return sheet;
        }

        protected virtual IRow GetRow(CellRef srcCellRef, CellRef targetCellRef, ISheet sheet)
        {
            IRow? row = sheet.GetRow(targetCellRef.Row);
            return row ?? sheet.CreateRow(targetCellRef.Row);
        }

        protected virtual void TransformCell(
            CellRef srcCellRef,
            CellRef targetCellRef,
            IContext context,
            bool updateRowHeightFlag,
            CellData cellData,
            ISheet destSheet,
            IRow destRow)
        {
            SheetData sheetData = SheetMap[srcCellRef.SheetName!];
            if (!IgnoreColumnProps)
            {
                destSheet.SetColumnWidth(targetCellRef.Col, sheetData.GetColumnWidth(srcCellRef.Col));
            }
            if (updateRowHeightFlag && !IgnoreRowProps)
            {
                RowData? srcRowData = sheetData.GetRowData(srcCellRef.Row);
                if (srcRowData != null)
                {
                    destRow.Height = (short)srcRowData.Height;
                }
            }
            ICell destCell = destRow.GetCell(targetCellRef.Col) ?? destRow.CreateCell(targetCellRef.Col);
            try
            {
                destCell.SetBlank();
                ((NpoiCellData)cellData).WriteToCell(destCell, context, this);
                CopyMergedRegions(cellData, targetCellRef);
            }
            catch (Exception e)
            {
                Logger.HandleCellException(e, cellData.ToString(), context);
            }
        }

        public override void ResetArea(AreaRef areaRef)
        {
            RemoveMergedRegions(areaRef);
            RemoveConditionalFormatting(areaRef);
        }

        private void RemoveMergedRegions(AreaRef areaRef)
        {
            if (areaRef.SheetName == null) return;
            ISheet? destSheet = Workbook.GetSheet(areaRef.SheetName);
            if (destSheet == null) return;
            CellRangeAddress areaRange = CellRangeAddress.ValueOf(areaRef.ToString());
            int numMergedRegions = destSheet.NumMergedRegions;
            for (int i = numMergedRegions; i > 0; i--)
            {
                CellRangeAddress mergedRegion = destSheet.GetMergedRegion(i - 1);
                if (areaRange.IsInRange(mergedRegion.FirstRow, mergedRegion.FirstColumn)
                    && areaRange.IsInRange(mergedRegion.LastRow, mergedRegion.LastColumn))
                {
                    destSheet.RemoveMergedRegion(i - 1);
                    _mergedRegionIndex.Remove(MergedRegionKey(areaRef.SheetName, mergedRegion.FirstRow, mergedRegion.FirstColumn));
                }
            }
        }

        private void RemoveConditionalFormatting(AreaRef areaRef)
        {
            if (areaRef.SheetName == null) return;
            ISheet? destSheet = Workbook.GetSheet(areaRef.SheetName);
            if (destSheet == null) return;
            CellRangeAddress areaRange = CellRangeAddress.ValueOf(areaRef.ToString());
            ISheetConditionalFormatting sheetCf = destSheet.SheetConditionalFormatting;
            int numCf = sheetCf.NumConditionalFormattings;
            for (int index = numCf - 1; index >= 0; index--)
            {
                IConditionalFormatting cf = sheetCf.GetConditionalFormattingAt(index);
                CellRangeAddress[] ranges = cf.GetFormattingRanges();
                var newRanges = new List<CellRangeAddress>();
                foreach (var range in ranges)
                {
                    if (!areaRange.IsInRange(range.FirstRow, range.FirstColumn)
                        || !areaRange.IsInRange(range.LastRow, range.LastColumn))
                    {
                        newRanges.Add(range);
                    }
                }
                if (newRanges.Count == 0)
                {
                    sheetCf.RemoveConditionalFormatting(index);
                }
                else
                {
                    cf.SetFormattingRanges(newRanges.ToArray());
                }
            }
        }

        private static string MergedRegionKey(string sheetName, int row, int col)
            => $"{sheetName}!{row},{col}";

        protected void CopyMergedRegions(CellData sourceCellData, CellRef destCell)
        {
            if (sourceCellData.SheetName == null)
            {
                throw new ArgumentException("Sheet name is null in CopyMergedRegions");
            }
            var sheetData = (NpoiSheetData)SheetMap[sourceCellData.SheetName];
            CellRangeAddress? cellMergedRegion = null;
            foreach (var mergedRegion in sheetData.MergedRegions)
            {
                if (mergedRegion.FirstRow == sourceCellData.Row && mergedRegion.FirstColumn == sourceCellData.Col)
                {
                    cellMergedRegion = mergedRegion;
                    break;
                }
            }
            if (cellMergedRegion != null && destCell.SheetName != null)
            {
                string destKey = MergedRegionKey(destCell.SheetName, destCell.Row, destCell.Col);
                if (_mergedRegionIndex.TryGetValue(destKey, out var existing))
                {
                    _mergedRegionIndex.Remove(destKey);
                    ISheet? existingSheet = Workbook.GetSheet(destCell.SheetName);
                    if (existingSheet != null)
                    {
                        RemoveMergedRegionFromSheet(existingSheet, existing);
                    }
                }
                var newMergedRegion = new CellRangeAddress(
                    destCell.Row,
                    destCell.Row + cellMergedRegion.LastRow - cellMergedRegion.FirstRow,
                    destCell.Col,
                    destCell.Col + cellMergedRegion.LastColumn - cellMergedRegion.FirstColumn);
                ISheet destSheet = Workbook.GetSheet(destCell.SheetName);
                destSheet.AddMergedRegion(newMergedRegion);
                _mergedRegionIndex[destKey] = newMergedRegion;
            }
        }

        protected void FindAndRemoveExistingCellRegion(CellRef cellRef)
        {
            if (cellRef.SheetName == null) return;
            ISheet? destSheet = Workbook.GetSheet(cellRef.SheetName);
            if (destSheet == null) return;

            string firstCellKey = MergedRegionKey(cellRef.SheetName, cellRef.Row, cellRef.Col);
            if (_mergedRegionIndex.TryGetValue(firstCellKey, out var indexed))
            {
                _mergedRegionIndex.Remove(firstCellKey);
                RemoveMergedRegionFromSheet(destSheet, indexed);
                return;
            }

            int numMergedRegions = destSheet.NumMergedRegions;
            for (int i = 0; i < numMergedRegions; i++)
            {
                CellRangeAddress mergedRegion = destSheet.GetMergedRegion(i);
                if (mergedRegion.FirstRow <= cellRef.Row && mergedRegion.LastRow >= cellRef.Row
                    && mergedRegion.FirstColumn <= cellRef.Col && mergedRegion.LastColumn >= cellRef.Col)
                {
                    destSheet.RemoveMergedRegion(i);
                    return;
                }
            }
        }

        private static void RemoveMergedRegionFromSheet(ISheet destSheet, CellRangeAddress target)
        {
            int numMergedRegions = destSheet.NumMergedRegions;
            for (int i = 0; i < numMergedRegions; i++)
            {
                CellRangeAddress mergedRegion = destSheet.GetMergedRegion(i);
                if (mergedRegion.FirstRow == target.FirstRow && mergedRegion.LastRow == target.LastRow
                    && mergedRegion.FirstColumn == target.FirstColumn && mergedRegion.LastColumn == target.LastColumn)
                {
                    destSheet.RemoveMergedRegion(i);
                    return;
                }
            }
        }

        public override void SetFormula(CellRef cellRef, string formulaString)
        {
            if (cellRef == null || cellRef.SheetName == null) return;
            ISheet sheet = Workbook.GetSheet(cellRef.SheetName) ?? Workbook.CreateSheet(cellRef.SheetName);
            IRow row = sheet.GetRow(cellRef.Row) ?? sheet.CreateRow(cellRef.Row);
            ICell poiCell = row.GetCell(cellRef.Col) ?? row.CreateCell(cellRef.Col);
            try
            {
                poiCell.SetCellFormula(formulaString);
                ClearCellValue(poiCell);
            }
            catch (Exception e)
            {
                Logger.HandleFormulaException(e, cellRef.CellName, formulaString);
            }
        }

        private static readonly MethodInfo? GetCtCellMethod =
            typeof(XSSFCell).GetMethod("GetCTCell", BindingFlags.Instance | BindingFlags.NonPublic | BindingFlags.Public);

        protected virtual void ClearCellValue(ICell poiCell)
        {
            if (poiCell is XSSFCell xcell && GetCtCellMethod?.Invoke(xcell, null) is CT_Cell cell && cell.IsSetV())
            {
                cell.unsetV();
            }
        }

        public override void ClearCell(CellRef cellRef)
        {
            if (cellRef == null || cellRef.SheetName == null) return;
            ISheet? sheet = Workbook.GetSheet(cellRef.SheetName);
            if (sheet == null) return;
            RemoveCellComment(sheet, cellRef.Row, cellRef.Col);
            IRow? row = GetRowForClearCell(sheet, cellRef);
            if (row == null) return;
            ICell? cell = row.GetCell(cellRef.Col);
            if (cell == null)
            {
                var cellAddress = new CellAddress(cellRef.Row, cellRef.Col);
                if (sheet.GetCellComment(cellAddress) != null)
                {
                    cell = row.CreateCell(cellRef.Col);
                    cell.RemoveCellComment();
                }
                return;
            }
            cell.SetBlank();
            cell.CellStyle = Workbook.GetCellStyleAt(0);
            if (cell.CellComment != null)
            {
                cell.RemoveCellComment();
            }
            FindAndRemoveExistingCellRegion(cellRef);
        }

        protected virtual IRow? GetRowForClearCell(ISheet sheet, CellRef cellRef)
            => sheet.GetRow(cellRef.Row);

        protected static void RemoveCellComment(ISheet sheet, int rowNum, int colNum)
        {
            IRow? row = sheet.GetRow(rowNum);
            if (row == null) return;
            ICell? cell = row.GetCell(colNum);
            if (cell == null) return;
            cell.RemoveCellComment();
        }

        public override List<CellData> GetCommentedCells()
        {
            var commentedCells = new List<CellData>();
            foreach (SheetData sheetData in SheetMap.Values)
            {
                foreach (RowData? rowData in sheetData)
                {
                    if (rowData == null) continue;
                    int row = ((NpoiRowData)rowData).Row!.RowNum;
                    List<CellData> cellDataList = ReadCommentsFromSheet(((NpoiSheetData)sheetData).Sheet!, row);
                    commentedCells.AddRange(cellDataList);
                }
            }
            return commentedCells;
        }

        public override void Write()
        {
            WriteButNotCloseStream();
            OutputStream?.Flush();
            Dispose();
        }

        public override void WriteButNotCloseStream()
        {
            if (OutputStream == null)
            {
                throw new InvalidOperationException("Cannot write a workbook with an uninitialized output stream. Was ITransformer.SetOutputStream() called?");
            }
            if (Workbook == null)
            {
                throw new InvalidOperationException("Cannot write an uninitialized workbook");
            }
            foreach (SheetData sheetData in SheetMap.Values)
            {
                if (sheetData is NpoiSheetData npoiSheetData)
                {
                    npoiSheetData.FlushConditionalFormatting();
                }
            }
            if (!IsStreaming && IsEvaluateFormulas)
            {
                Workbook.GetCreationHelper().CreateFormulaEvaluator().EvaluateAll();
            }
            if (IsFullFormulaRecalculationOnOpening)
            {
                Workbook.ForceFormulaRecalculation = true;
            }
            bool hasThreadedComments = Command.Npoi.ThreadedCommentCommand.HasPendingComments(Workbook);
            if (ThemeOptions != null || hasThreadedComments || PrivacyScrubOptions != null || SensitivityLabel != null || OptimizationOptions != null || SigningCertificate != null)
            {
                using var stage1Buffer = new MemoryStream();
                Workbook.Write(stage1Buffer, leaveOpen: true);
                stage1Buffer.Position = 0;

                Stream current = stage1Buffer;
                MemoryStream? themeBuffer = null;
                MemoryStream? tcBuffer = null;
                MemoryStream? scrubBuffer = null;
                MemoryStream? optBuffer = null;
                MemoryStream? signedBuffer = null;
                try
                {
                    if (ThemeOptions != null)
                    {
                        themeBuffer = new MemoryStream();
                        WorkbookThemeHelper.ApplyTheme(current, themeBuffer, ThemeOptions);
                        themeBuffer.Position = 0;
                        current = themeBuffer;
                    }

                    if (hasThreadedComments)
                    {
                        var pendingComments = Command.Npoi.ThreadedCommentCommand.TakePendingComments(Workbook);
                        if (pendingComments.Count > 0)
                        {
                            tcBuffer = new MemoryStream();
                            Command.Npoi.ThreadedCommentInjector.Inject(current, tcBuffer, pendingComments);
                            tcBuffer.Position = 0;
                            current = tcBuffer;
                        }
                    }

                    if (PrivacyScrubOptions != null || SensitivityLabel != null)
                    {
                        scrubBuffer = new MemoryStream();
                        var effectiveScrub = PrivacyScrubOptions ?? new PrivacyScrubOptions { ScrubMetadata = false, RemoveCustomXml = false };
                        DocumentPrivacyScrubber.Scrub(current, scrubBuffer, effectiveScrub, SensitivityLabel);
                        scrubBuffer.Position = 0;
                        current = scrubBuffer;
                    }

                    if (OptimizationOptions != null)
                    {
                        optBuffer = new MemoryStream();
                        JxlsWorkbookOptimizer.Optimize(current, optBuffer, OptimizationOptions);
                        optBuffer.Position = 0;
                        current = optBuffer;
                    }

                    if (SigningCertificate != null)
                    {
                        if (!string.IsNullOrEmpty(OutputPassword))
                        {
                            signedBuffer = new MemoryStream();
                            WorkbookDigitalSigner.Sign(current, signedBuffer, SigningCertificate);
                            signedBuffer.Position = 0;
                            WorkbookEncryptionHelper.WriteEncryptedStream(signedBuffer, OutputStream, OutputPassword!, UseAgileEncryption);
                        }
                        else
                        {
                            WorkbookDigitalSigner.Sign(current, OutputStream, SigningCertificate);
                        }
                    }
                    else if (!string.IsNullOrEmpty(OutputPassword))
                    {
                        WorkbookEncryptionHelper.WriteEncryptedStream(current, OutputStream, OutputPassword!, UseAgileEncryption);
                    }
                    else
                    {
                        current.CopyTo(OutputStream);
                    }
                }
                finally
                {
                    themeBuffer?.Dispose();
                    tcBuffer?.Dispose();
                    scrubBuffer?.Dispose();
                    optBuffer?.Dispose();
                    signedBuffer?.Dispose();
                }
            }
            else if (!string.IsNullOrEmpty(OutputPassword))
            {
                WorkbookEncryptionHelper.WriteEncrypted(Workbook, OutputStream, OutputPassword!, UseAgileEncryption);
            }
            else
            {
                Workbook.Write(OutputStream, leaveOpen: true);
            }
        }

        public override void Dispose()
        {
            Dispose(true);
            GC.SuppressFinalize(this);
        }

        protected virtual void Dispose(bool disposing)
        {
            if (_disposed) return;
            _disposed = true;
            if (disposing)
            {
                try
                {
                    // In NPOI 2.8.1+, Workbook.Close() also disposes SXSSFWorkbook temporary files.
                    Workbook?.Close();
                }
                catch (Exception e)
                {
                    Logger.Warn(e, "Error disposing workbook");
                }
            }
        }

        private static List<CellData> ReadCommentsFromSheet(ISheet sheet, int rowNum)
        {
            var commentDataCells = new List<CellData>();
            foreach (var entry in sheet.GetCellComments())
            {
                if (entry.Key.Row == rowNum)
                {
                    IComment comment = entry.Value;
                    if (comment.String != null)
                    {
                        var cellData = new CellData(new CellRef(sheet.SheetName, entry.Key.Row, entry.Key.Column))
                        {
                            CellComment = comment.String.String
                        };
                        commentDataCells.Add(cellData);
                    }
                }
            }
            commentDataCells.Sort((a, b) => a.Col.CompareTo(b.Col));
            return commentDataCells;
        }

        public override void SetOutputStream(Stream outputStream)
        {
            OutputStream = outputStream;
        }

        public ICellStyle? GetCellStyle(CellRef cellRef)
        {
            if (cellRef.SheetName == null || !SheetMap.TryGetValue(cellRef.SheetName, out var sheetData))
            {
                return null;
            }
            var cellData = sheetData.GetRowData(cellRef.Row)?.GetCellData(cellRef.Col) as NpoiCellData;
            return cellData?.CellStyle;
        }

        public override bool DeleteSheet(string sheetName)
        {
            if (base.DeleteSheet(sheetName))
            {
                int sheetIndex = Workbook.GetSheetIndex(sheetName);
                if (sheetIndex >= 0)
                {
                    Workbook.RemoveSheetAt(sheetIndex);
                }
                return true;
            }
            Logger.Warn($"Failed to find sheet '{sheetName}' in sheet map. Skipping the deletion.");
            return false;
        }

        public override void SetHidden(string sheetName, bool hidden)
        {
            int sheetIndex = Workbook.GetSheetIndex(sheetName);
            if (sheetIndex >= 0)
            {
                Workbook.SetSheetHidden(sheetIndex, hidden ? SheetVisibility.Hidden : SheetVisibility.Visible);
            }
        }

        public override void UpdateRowHeight(string? srcSheetName, int srcRowNum, string? targetSheetName, int targetRowNum)
        {
            if (_isSxsff || srcSheetName == null || targetSheetName == null) return;
            if (!SheetMap.TryGetValue(srcSheetName, out var sheetData)) return;
            RowData? rowData = sheetData.GetRowData(srcRowNum);
            ISheet sheet = Workbook.GetSheet(targetSheetName) ?? Workbook.CreateSheet(targetSheetName);
            IRow targetRow = sheet.GetRow(targetRowNum) ?? sheet.CreateRow(targetRowNum);
            short srcHeight = rowData != null ? (short)rowData.Height : sheet.DefaultRowHeight;
            targetRow.Height = srcHeight;
        }

        /// <summary>
        /// Returns null for HSSF (.xls), XSSFWorkbook for .xlsx, or the inner XSSFWorkbook when streaming.
        /// </summary>
        public XSSFWorkbook? GetXSSFWorkbook()
        {
            if (Workbook is SXSSFWorkbook sxssf)
            {
                return sxssf.XssfWorkbook;
            }
            return Workbook as XSSFWorkbook;
        }

        public override void AdjustTableSize(CellRef refCell, Size size)
        {
            XSSFWorkbook? xwb = GetXSSFWorkbook();
            if (xwb != null && refCell.SheetName != null)
            {
                ISheet? sheet = xwb.GetSheet(refCell.SheetName);
                if (sheet is XSSFSheet xssfSheet)
                {
                    // Adjust Excel Tables (ListObject / XSSFTable) including AutoFilter & empty-each safety
                    TableRangeAdjuster.AdjustTables(xssfSheet, refCell, size, Logger);

                    if (size.Height > 0)
                    {
                        // Adjust Pivot Table source range when expanding rows (jxlsteam/jxls#419)
                        try
                        {
                            foreach (var pivotTable in xssfSheet.GetPivotTables())
                            {
                                var wsSource = pivotTable.GetPivotCacheDefinition()?.GetCTPivotCacheDefinition()?.cacheSource?.worksheetSource;
                                if (wsSource == null || string.IsNullOrEmpty(wsSource.@ref))
                                {
                                    continue;
                                }
                                string pivotSheet = string.IsNullOrEmpty(wsSource.sheet) ? refCell.SheetName : wsSource.sheet;
                                var sourceArea = new AreaRef($"{pivotSheet}!{wsSource.@ref}");
                                if (sourceArea.Contains(refCell))
                                {
                                    sourceArea.LastCellRef.Row = refCell.Row + size.Height - 1;
                                    wsSource.@ref = $"{sourceArea.FirstCellRef.ToString(true)}:{sourceArea.LastCellRef.ToString(true)}";
                                }
                            }
                        }
                        catch (Exception ex)
                        {
                            Logger.Warn(ex, $"Unable to adjust pivot table source range on sheet '{refCell.SheetName}'");
                        }

                        // Adjust chart series ranges (<c:f>) when rows expand inside a chart source
                        ChartAndNameRangeAdjuster.AdjustChartRanges(xssfSheet, refCell, size, Logger);

                        // Adjust existing AutoFilter range when rows expand inside or directly below the filter header
                        AdjustAutoFilterRange(xssfSheet, refCell, size);
                    }
                }
                else
                {
                    Logger.Error($"Can not access sheet '{refCell.SheetName}'");
                }

                if (size.Height > 0)
                {
                    // Adjust workbook named ranges (IName) when rows expand inside a named range
                    ChartAndNameRangeAdjuster.AdjustNamedRanges(xwb, refCell, size, Logger);
                }
            }
        }

        private void AdjustAutoFilterRange(XSSFSheet xssfSheet, CellRef refCell, Size size)
        {
            try
            {
                CT_AutoFilter? autoFilter = xssfSheet.GetCTWorksheet()?.autoFilter;
                if (autoFilter == null || string.IsNullOrWhiteSpace(autoFilter.@ref))
                {
                    return;
                }

                CellRangeAddress afRange = CellRangeAddress.ValueOf(autoFilter.@ref);
                bool colMatches = refCell.Col >= afRange.FirstColumn && refCell.Col <= afRange.LastColumn;
                bool rowMatches = (refCell.Row >= afRange.FirstRow && refCell.Row <= afRange.LastRow)
                                  || (afRange.FirstRow == refCell.Row - 1);

                if (colMatches && rowMatches)
                {
                    int newLastRow = Math.Max(afRange.LastRow, refCell.Row + size.Height - 1);
                    if (newLastRow > afRange.LastRow)
                    {
                        var updated = new CellRangeAddress(afRange.FirstRow, newLastRow, afRange.FirstColumn, afRange.LastColumn);
                        autoFilter.@ref = updated.FormatAsString();
                    }
                }
            }
            catch (Exception ex)
            {
                Logger.Warn(ex, $"Unable to adjust AutoFilter range on sheet '{refCell.SheetName}'");
            }
        }

        public override void GroupRows(string sheetName, int fromRow, int toRow, bool collapse = false)
        {
            if (string.IsNullOrEmpty(sheetName) || fromRow < 0 || toRow < fromRow)
            {
                return;
            }
            ISheet? sheet = Workbook.GetSheet(sheetName);
            if (sheet == null)
            {
                return;
            }
            sheet.RowSumsBelow = false;
            sheet.GroupRow(fromRow, toRow);
            if (collapse)
            {
                sheet.SetRowGroupCollapsed(fromRow, true);
            }
        }

        public override void DataValidation(IArea area, Size size, EachCommand.Direction direction)
        {
            if (!NpoiDataValidations.FeatureToggle)
            {
                return;
            }
            IWorkbook? w = GetXSSFWorkbook();
            if (w != null && area.StartCellRef.SheetName != null)
            {
                ISheet? sheet = Workbook.GetSheet(area.StartCellRef.SheetName);
                if (sheet == null)
                {
                    Logger.Error($"Can not access sheet '{area.StartCellRef.SheetName}'");
                }
                else
                {
                    new NpoiDataValidations().DataValidation(area, size, direction, sheet, Logger);
                }
            }
        }

        public override void SetSheetCreator(ISheetCreator sheetCreator)
        {
            _sheetCreator = sheetCreator;
        }
    }
}
