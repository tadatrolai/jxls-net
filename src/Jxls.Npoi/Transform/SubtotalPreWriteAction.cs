using System;
using System.Collections.Generic;
using System.Linq;
using Jxls.Command.Npoi;
using Jxls.Common;
using NPOI.SS.UserModel;
using NPOI.SS.Util;
using NPOI.XSSF.Streaming;

namespace Jxls.Transform.Npoi
{
    /// <summary>
    /// Pre-write action that materializes <c>jx:subtotal</c> definitions into Excel native
    /// <c>SUBTOTAL(funcNum, range)</c> formulas and collapsible row outline groups after
    /// all <c>jx:each</c> areas have finished expanding.
    /// Automatically registered by <see cref="JxlsNpoiTemplateFillerBuilder"/>.
    /// </summary>
    public sealed class SubtotalPreWriteAction : IPreWriteAction
    {
        public void PreWrite(ITransformer transformer, IPublicContext context)
        {
            if (transformer is not NpoiTransformer npoiTransformer)
            {
                return;
            }

            var workbook = npoiTransformer.Workbook;
            var targetWb = workbook is SXSSFWorkbook sxssf ? (IWorkbook)sxssf.XssfWorkbook : workbook;

            if (!SubtotalCommand.WorkbookSubtotals.TryGetValue(targetWb, out var subtotals) || subtotals.Count == 0)
            {
                return;
            }

            List<SubtotalDefinition> snapshot;
            lock (subtotals)
            {
                snapshot = subtotals.ToList();
                subtotals.Clear();
            }

            // Sort top-to-bottom per sheet so multi-group subtotals partition contiguous detail blocks cleanly
            var bySheet = snapshot
                .GroupBy(d => d.SheetName, StringComparer.OrdinalIgnoreCase);

            foreach (var group in bySheet)
            {
                var sheet = workbook.GetSheet(group.Key);
                if (sheet == null) continue;

                var ordered = group.OrderBy(d => d.TargetRow).ToList();
                // Track previous subtotal row per source range so consecutive group subtotals don't overlap
                var lastSubtotalRowByRange = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);

                foreach (var def in ordered)
                {
                    int funcNum = MapSubtotalFunctionNumber(def.FunctionName, def.IgnoreHidden);
                    var targetRow = sheet.GetRow(def.TargetRow) ?? sheet.CreateRow(def.TargetRow);

                    if (!string.IsNullOrEmpty(def.Label))
                    {
                        var labelCell = targetRow.GetCell(def.TargetCol) ?? targetRow.CreateCell(def.TargetCol);
                        if (labelCell.CellType == CellType.Blank ||
                            (labelCell.CellType == CellType.String && string.IsNullOrWhiteSpace(labelCell.StringCellValue)))
                        {
                            labelCell.SetCellValue(def.Label);
                        }
                    }

                    int? outlineMinRow = null;
                    int? outlineMaxRow = null;

                    foreach (var rawRange in def.Ranges)
                    {
                        lastSubtotalRowByRange.TryGetValue(rawRange, out int prevSubRow);
                        bool hasPrev = lastSubtotalRowByRange.ContainsKey(rawRange);

                        var resolved = ResolveBlockAboveRow(
                            npoiTransformer, rawRange, def.SourceSheetName, def.SheetName,
                            minExclusiveRow: hasPrev ? prevSubRow : -1,
                            maxExclusiveRow: def.TargetRow);

                        if (resolved == null) continue;

                        string colStart = CellReference.ConvertNumToColString(resolved.FirstColumn);
                        string colEnd = CellReference.ConvertNumToColString(resolved.LastColumn);
                        string rangeFormulaRef = $"{colStart}{resolved.FirstRow + 1}:{colEnd}{resolved.LastRow + 1}";

                        // Place the SUBTOTAL formula in the matching column on the subtotal row
                        int formulaCol = resolved.FirstColumn;
                        var formulaCell = targetRow.GetCell(formulaCol) ?? targetRow.CreateCell(formulaCol);
                        formulaCell.SetCellFormula($"SUBTOTAL({funcNum},{rangeFormulaRef})");

                        if (!outlineMinRow.HasValue || resolved.FirstRow < outlineMinRow.Value)
                            outlineMinRow = resolved.FirstRow;
                        if (!outlineMaxRow.HasValue || resolved.LastRow > outlineMaxRow.Value)
                            outlineMaxRow = resolved.LastRow;

                        lastSubtotalRowByRange[rawRange] = def.TargetRow;
                    }

                    if (def.GroupOutline && outlineMinRow.HasValue && outlineMaxRow.HasValue && outlineMaxRow.Value >= outlineMinRow.Value)
                    {
                        sheet.RowSumsBelow = true;
                        sheet.GroupRow(outlineMinRow.Value, outlineMaxRow.Value);
                        if (def.Collapse)
                        {
                            sheet.SetRowGroupCollapsed(outlineMinRow.Value, true);
                        }
                    }
                }
            }
        }

        private static int MapSubtotalFunctionNumber(string funcName, bool ignoreHidden)
        {
            int baseCode = funcName.Trim().ToUpperInvariant() switch
            {
                "AVERAGE" or "AVG" => 1,
                "COUNT" => 2,
                "COUNTA" => 3,
                "MAX" => 4,
                "MIN" => 5,
                "PRODUCT" => 6,
                "STDEV" => 7,
                "STDEVP" => 8,
                "VAR" => 10,
                "VARP" => 11,
                _ => 9 // SUM
            };
            return ignoreHidden ? baseCode + 100 : baseCode;
        }

        private static CellRangeAddress? ResolveBlockAboveRow(
            NpoiTransformer transformer,
            string rawRange,
            string sourceSheetName,
            string targetSheetName,
            int minExclusiveRow,
            int maxExclusiveRow)
        {
            string trimmed = rawRange.Trim();
            string srcSheet = sourceSheetName;
            string addrPart = trimmed;

            int bangIdx = trimmed.LastIndexOf('!');
            if (bangIdx > 0)
            {
                srcSheet = trimmed.Substring(0, bangIdx).Trim('\'').Replace("''", "'");
                addrPart = trimmed.Substring(bangIdx + 1).Trim();
            }

            CellRangeAddress parsed;
            try
            {
                parsed = CellRangeAddress.ValueOf(addrPart);
            }
            catch
            {
                return null;
            }

            var targetCells = new List<CellRef>();
            for (int r = parsed.FirstRow; r <= parsed.LastRow; r++)
            {
                for (int c = parsed.FirstColumn; c <= parsed.LastColumn; c++)
                {
                    var mapped = transformer.GetTargetCellRef(new CellRef(srcSheet, r, c));
                    if (mapped != null && mapped.Count > 0)
                    {
                        targetCells.AddRange(mapped);
                    }
                }
            }

            var candidates = targetCells
                .Where(t => string.Equals(t.SheetName ?? targetSheetName, targetSheetName, StringComparison.OrdinalIgnoreCase)
                         && t.Row > minExclusiveRow
                         && t.Row < maxExclusiveRow)
                .ToList();

            if (candidates.Count > 0)
            {
                int minR = candidates.Min(t => t.Row);
                int maxR = candidates.Max(t => t.Row);
                int minC = candidates.Min(t => t.Col);
                int maxC = candidates.Max(t => t.Col);
                return new CellRangeAddress(minR, maxR, minC, maxC);
            }

            // Fallback when range wasn't expanded by jx:each (static range)
            if (parsed.FirstRow > minExclusiveRow && parsed.LastRow < maxExclusiveRow)
            {
                return parsed;
            }

            return null;
        }
    }
}
