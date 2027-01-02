using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using Jxls.Command.Npoi;
using Jxls.Common;
using NPOI.SS;
using NPOI.SS.UserModel;
using NPOI.SS.Util;
using NPOI.XSSF.Streaming;
using NPOI.XSSF.UserModel;

namespace Jxls.Transform.Npoi
{
    /// <summary>
    /// Pre-write action that materializes all <c>jx:pivot</c> definitions into native OOXML
    /// <see cref="XSSFPivotTable"/> objects after <c>jx:each</c> row/column expansion completes.
    /// Automatically registered by <see cref="JxlsNpoiTemplateFillerBuilder"/>.
    /// </summary>
    public sealed class PivotPreWriteAction : IPreWriteAction
    {
        public void PreWrite(ITransformer transformer, IPublicContext context)
        {
            if (transformer is not NpoiTransformer npoiTransformer)
            {
                return;
            }

            var workbook = npoiTransformer.Workbook;
            var targetWb = workbook is SXSSFWorkbook sxssf ? (IWorkbook)sxssf.XssfWorkbook : workbook;

            if (!PivotCommand.WorkbookPivots.TryGetValue(targetWb, out var pivots) || pivots.Count == 0)
            {
                return;
            }

            if (targetWb is not XSSFWorkbook xssfWorkbook)
            {
                return; // PivotTable creation requires OOXML (.xlsx)
            }

            List<PivotDefinition> snapshot;
            lock (pivots)
            {
                snapshot = pivots.ToList();
                pivots.Clear();
            }

            foreach (var def in snapshot)
            {
                try
                {
                    CreatePivotTable(xssfWorkbook, npoiTransformer, def);
                }
                catch
                {
                    // Best-effort: skip malformed pivot definitions without aborting workbook save
                }
            }
        }

        private static void CreatePivotTable(XSSFWorkbook workbook, NpoiTransformer transformer, PivotDefinition def)
        {
            var targetSheet = workbook.GetSheet(def.SheetName) as XSSFSheet;
            if (targetSheet == null) return;

            var (sourceSheet, expandedRange) = ResolveExpandedRange(workbook, transformer, def.SourceRange, def.SheetName);
            if (sourceSheet == null || expandedRange == null) return;

            // Build header name -> 0-based column offset within source range
            var headerMap = ReadHeaderMap(sourceSheet, expandedRange);
            int colCount = expandedRange.LastColumn - expandedRange.FirstColumn + 1;

            string areaStr = $"{new CellReference(expandedRange.FirstRow, expandedRange.FirstColumn).FormatAsString()}:{new CellReference(expandedRange.LastRow, expandedRange.LastColumn).FormatAsString()}";
            var areaRef = new AreaReference(areaStr, SpreadsheetVersion.EXCEL2007);
            var anchor = new CellReference(def.AnchorRow, def.AnchorCol);

            XSSFPivotTable pivotTable = ReferenceEquals(sourceSheet, targetSheet)
                ? targetSheet.CreatePivotTable(areaRef, anchor)
                : targetSheet.CreatePivotTable(areaRef, anchor, sourceSheet);

            if (!string.IsNullOrWhiteSpace(def.StyleName))
            {
                pivotTable.StyleName = def.StyleName;
            }

            // 1. Row labels
            foreach (string token in SplitTokens(def.Rows))
            {
                int colIdx = ResolveColumnIndex(token, headerMap, colCount);
                if (colIdx >= 0)
                {
                    pivotTable.AddRowLabel(colIdx);
                }
            }

            // 2. Column labels
            foreach (string token in SplitTokens(def.Columns))
            {
                int colIdx = ResolveColumnIndex(token, headerMap, colCount);
                if (colIdx >= 0)
                {
                    pivotTable.AddColLabel(colIdx);
                }
            }

            // 3. Value aggregations ("Amount:sum,Qty:count" or "Amount")
            foreach (string token in SplitTokens(def.Values))
            {
                string fieldToken = token;
                string aggToken = def.DefaultAggregation;
                int colon = token.IndexOf(':');
                if (colon > 0)
                {
                    fieldToken = token.Substring(0, colon).Trim();
                    aggToken = token.Substring(colon + 1).Trim().ToLowerInvariant();
                }

                int colIdx = ResolveColumnIndex(fieldToken, headerMap, colCount);
                if (colIdx >= 0)
                {
                    var func = ParseAggregation(aggToken);
                    string label = $"{FormatAggPrefix(aggToken)} of {fieldToken}";
                    pivotTable.AddColumnLabel(func, colIdx, label);
                }
            }

            // 4. Report filters
            foreach (string token in SplitTokens(def.Filters))
            {
                int colIdx = ResolveColumnIndex(token, headerMap, colCount);
                if (colIdx >= 0)
                {
                    pivotTable.AddReportFilter(colIdx);
                }
            }
        }

        private static (XSSFSheet? Sheet, CellRangeAddress? Range) ResolveExpandedRange(
            XSSFWorkbook workbook,
            NpoiTransformer transformer,
            string rawRange,
            string defaultSheetName)
        {
            if (string.IsNullOrWhiteSpace(rawRange)) return (null, null);

            string sheetName = defaultSheetName;
            string addrPart = rawRange.Trim();
            int bang = addrPart.LastIndexOf('!');
            if (bang > 0)
            {
                sheetName = addrPart.Substring(0, bang).Trim().Trim('\'');
                addrPart = addrPart.Substring(bang + 1).Trim();
            }

            var sheet = workbook.GetSheet(sheetName) as XSSFSheet;
            if (sheet == null) return (null, null);

            CellRangeAddress parsed;
            try
            {
                parsed = CellRangeAddress.ValueOf(addrPart);
            }
            catch
            {
                return (null, null);
            }

            int minRow = parsed.FirstRow;
            int maxRow = parsed.LastRow;
            int minCol = parsed.FirstColumn;
            int maxCol = parsed.LastColumn;

            // Expand using JXLS transformer target cell mappings (after jx:each)
            var startTargets = transformer.GetTargetCellRef(new CellRef(sheetName, parsed.FirstRow, parsed.FirstColumn));
            var endTargets = transformer.GetTargetCellRef(new CellRef(sheetName, parsed.LastRow, parsed.LastColumn));

            if (startTargets != null && startTargets.Count > 0)
            {
                minRow = startTargets.Min(c => c.Row);
                minCol = startTargets.Min(c => c.Col);
            }

            if (endTargets != null && endTargets.Count > 0)
            {
                maxRow = Math.Max(maxRow, endTargets.Max(c => c.Row));
                maxCol = Math.Max(maxCol, endTargets.Max(c => c.Col));
            }

            return (sheet, new CellRangeAddress(minRow, maxRow, minCol, maxCol));
        }

        private static Dictionary<string, int> ReadHeaderMap(XSSFSheet sheet, CellRangeAddress range)
        {
            var map = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
            var headerRow = sheet.GetRow(range.FirstRow);
            if (headerRow == null) return map;

            var formatter = new DataFormatter(CultureInfo.InvariantCulture);
            for (int c = range.FirstColumn; c <= range.LastColumn; c++)
            {
                var cell = headerRow.GetCell(c);
                if (cell == null) continue;
                string text = (formatter.FormatCellValue(cell) ?? string.Empty).Trim();
                if (!string.IsNullOrEmpty(text) && !map.ContainsKey(text))
                {
                    map[text] = c - range.FirstColumn;
                }
            }
            return map;
        }

        private static int ResolveColumnIndex(string token, Dictionary<string, int> headerMap, int colCount)
        {
            if (headerMap.TryGetValue(token, out int mapped))
            {
                return mapped;
            }
            if (int.TryParse(token, NumberStyles.Integer, CultureInfo.InvariantCulture, out int idx)
                && idx >= 0 && idx < colCount)
            {
                return idx;
            }
            return -1;
        }

        private static IEnumerable<string> SplitTokens(string? csv)
        {
            if (string.IsNullOrWhiteSpace(csv)) yield break;
            foreach (string part in csv!.Split(','))
            {
                string trimmed = part.Trim();
                if (trimmed.Length > 0) yield return trimmed;
            }
        }

        private static DataConsolidateFunction ParseAggregation(string agg) => agg switch
        {
            "count" => DataConsolidateFunction.COUNT,
            "avg" or "average" => DataConsolidateFunction.AVERAGE,
            "min" => DataConsolidateFunction.MIN,
            "max" => DataConsolidateFunction.MAX,
            "product" => DataConsolidateFunction.PRODUCT,
            _ => DataConsolidateFunction.SUM
        };

        private static string FormatAggPrefix(string agg) => agg switch
        {
            "count" => "Count",
            "avg" or "average" => "Average",
            "min" => "Min",
            "max" => "Max",
            "product" => "Product",
            _ => "Sum"
        };
    }
}
