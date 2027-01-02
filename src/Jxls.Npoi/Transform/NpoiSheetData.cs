using System.Collections.Generic;
using Jxls.Common;
using NPOI.SS.UserModel;
using NPOI.SS.Util;

namespace Jxls.Transform.Npoi
{
    /// <summary>
    /// Sheet data wrapper for NPOI sheet.
    /// </summary>
    public class NpoiSheetData : SheetData
    {
        public List<CellRangeAddress> MergedRegions { get; } = new();
        public ISheet? Sheet { get; private set; }
        private readonly List<NpoiConditionalFormatting> _conditionalFormattings = new();
        private readonly Dictionary<(ISheet TargetSheet, NpoiConditionalFormatting Cf), HashSet<(int Row, int Col)>> _pendingConditionalFormattingCells = new();

        public static NpoiSheetData CreateSheetData(ISheet sheet, NpoiTransformer transformer)
        {
            var sheetData = new NpoiSheetData
            {
                Transformer = transformer,
                Sheet = sheet,
                SheetName = sheet.SheetName
            };
            int numberOfRows = sheet.LastRowNum + 1;
            int numberOfColumns = -1;
            for (int i = 0; i < numberOfRows; i++)
            {
                RowData? rowData = NpoiRowData.CreateRowData(sheetData, sheet.GetRow(i), transformer);
                sheetData.RowDataList.Add(rowData);
                if (rowData != null && rowData.NumberOfCells > numberOfColumns)
                {
                    numberOfColumns = rowData.NumberOfCells;
                }
            }
            for (int i = 0; i < sheet.NumMergedRegions; i++)
            {
                CellRangeAddress region = sheet.GetMergedRegion(i);
                sheetData.MergedRegions.Add(region);
            }
            if (numberOfColumns > 0)
            {
                sheetData.ColumnWidth = new int[numberOfColumns];
                for (int i = 0; i < numberOfColumns; i++)
                {
                    sheetData.ColumnWidth[i] = (int)sheet.GetColumnWidth(i);
                }
            }
            ISheetConditionalFormatting sheetConditionalFormatting = sheet.SheetConditionalFormatting;
            for (int i = 0; i < sheetConditionalFormatting.NumConditionalFormattings; i++)
            {
                IConditionalFormatting conditionalFormatting = sheetConditionalFormatting.GetConditionalFormattingAt(i);
                sheetData._conditionalFormattings.Add(new NpoiConditionalFormatting(conditionalFormatting));
            }
            return sheetData;
        }

        public void UpdateConditionalFormatting(NpoiCellData srcCellData, ICell targetCell)
        {
            if (_conditionalFormattings.Count == 0)
            {
                return;
            }
            ISheet targetSheet = targetCell.Sheet;
            foreach (var conditionalFormatting in _conditionalFormattings)
            {
                foreach (var range in conditionalFormatting.Ranges)
                {
                    if (range.IsInRange(srcCellData.Row, srcCellData.Col))
                    {
                        var key = (targetSheet, conditionalFormatting);
                        if (!_pendingConditionalFormattingCells.TryGetValue(key, out var cells))
                        {
                            cells = new HashSet<(int Row, int Col)>();
                            _pendingConditionalFormattingCells[key] = cells;
                        }
                        cells.Add((targetCell.RowIndex, targetCell.ColumnIndex));
                        break;
                    }
                }
            }
        }

        /// <summary>
        /// Consolidates collected target cells into contiguous rectangular <see cref="CellRangeAddress"/> regions
        /// and applies each conditional formatting rule once across the full expanded range
        /// (preserving DataBars, ColorScales, IconSets, and formula-based rules).
        /// </summary>
        public void FlushConditionalFormatting()
        {
            if (_pendingConditionalFormattingCells.Count == 0)
            {
                return;
            }

            foreach (var entry in _pendingConditionalFormattingCells)
            {
                ISheet targetSheet = entry.Key.TargetSheet;
                NpoiConditionalFormatting cf = entry.Key.Cf;
                HashSet<(int Row, int Col)> cells = entry.Value;
                if (cells.Count == 0 || cf.Rules.Count == 0)
                {
                    continue;
                }

                List<CellRangeAddress> mergedRanges = CoalesceCellRanges(cells);
                if (mergedRanges.Count == 0)
                {
                    continue;
                }

                cf.Rules.Sort((o1, o2) => o1.Priority.CompareTo(o2.Priority));
                ISheetConditionalFormatting targetSheetCf = targetSheet.SheetConditionalFormatting;
                targetSheetCf.AddConditionalFormatting(mergedRanges.ToArray(), cf.Rules.ToArray());
            }

            _pendingConditionalFormattingCells.Clear();
        }

        internal static List<CellRangeAddress> CoalesceCellRanges(IEnumerable<(int Row, int Col)> cells)
        {
            var rowsMap = new SortedDictionary<int, List<int>>();
            foreach (var (row, col) in cells)
            {
                if (!rowsMap.TryGetValue(row, out var cols))
                {
                    cols = new List<int>();
                    rowsMap[row] = cols;
                }
                cols.Add(col);
            }

            // Step 1: Merge contiguous horizontal spans per row.
            var activeRects = new Dictionary<(int FirstCol, int LastCol), (int FirstRow, int LastRow)>();
            var completed = new List<CellRangeAddress>();

            foreach (var kvp in rowsMap)
            {
                int row = kvp.Key;
                List<int> cols = kvp.Value;
                cols.Sort();

                var currentSpans = new HashSet<(int FirstCol, int LastCol)>();
                int startCol = cols[0];
                int prevCol = cols[0];
                for (int i = 1; i < cols.Count; i++)
                {
                    int col = cols[i];
                    if (col == prevCol)
                    {
                        continue;
                    }
                    if (col == prevCol + 1)
                    {
                        prevCol = col;
                    }
                    else
                    {
                        currentSpans.Add((startCol, prevCol));
                        startCol = col;
                        prevCol = col;
                    }
                }
                currentSpans.Add((startCol, prevCol));

                // Finalize active rectangles that do not continue into this row.
                var toClose = new List<(int FirstCol, int LastCol)>();
                foreach (var active in activeRects)
                {
                    if (!currentSpans.Contains(active.Key) || active.Value.LastRow + 1 != row)
                    {
                        completed.Add(new CellRangeAddress(active.Value.FirstRow, active.Value.LastRow, active.Key.FirstCol, active.Key.LastCol));
                        toClose.Add(active.Key);
                    }
                }
                foreach (var key in toClose)
                {
                    activeRects.Remove(key);
                }

                // Extend or start rectangles for current row spans.
                foreach (var span in currentSpans)
                {
                    if (activeRects.TryGetValue(span, out var rect))
                    {
                        activeRects[span] = (rect.FirstRow, row);
                    }
                    else
                    {
                        activeRects[span] = (row, row);
                    }
                }
            }

            foreach (var active in activeRects)
            {
                completed.Add(new CellRangeAddress(active.Value.FirstRow, active.Value.LastRow, active.Key.FirstCol, active.Key.LastCol));
            }

            return completed;
        }
    }
}
