using System;
using System.Collections.Generic;
using System.Linq;
using System.Text.RegularExpressions;
using Jxls.Command.Npoi;
using Jxls.Common;
using NPOI.OpenXmlFormats.Spreadsheet;
using NPOI.SS;
using NPOI.SS.UserModel;
using NPOI.SS.Util;
using NPOI.XSSF.Streaming;
using NPOI.XSSF.UserModel;

namespace Jxls.Transform.Npoi
{
    /// <summary>
    /// Pre-write action that materializes <c>jx:table</c> definitions into native OOXML
    /// <see cref="XSSFTable"/> objects with styles, banded rows/columns, AutoFilter, and optional Total Row.
    /// Automatically registered by <see cref="JxlsNpoiTemplateFillerBuilder"/>.
    /// </summary>
    public sealed class TablePreWriteAction : IPreWriteAction
    {
        private static readonly Regex InvalidTableNameChars = new(@"[^A-Za-z0-9_\\.]", RegexOptions.Compiled);

        public void PreWrite(ITransformer transformer, IPublicContext context)
        {
            if (transformer is not NpoiTransformer npoiTransformer)
            {
                return;
            }

            var workbook = npoiTransformer.Workbook;
            var targetWb = workbook is SXSSFWorkbook sxssf ? (IWorkbook)sxssf.XssfWorkbook : workbook;

            if (!TableCommand.WorkbookTables.TryGetValue(targetWb, out var tables) || tables.Count == 0)
            {
                return;
            }

            if (targetWb is not XSSFWorkbook xssfWorkbook)
            {
                return; // Native Excel Tables require .xlsx
            }

            List<TableDefinition> snapshot;
            lock (tables)
            {
                snapshot = tables.ToList();
                tables.Clear();
            }

            var usedNames = CollectExistingTableNames(xssfWorkbook);
            uint nextId = CollectMaxTableId(xssfWorkbook) + 1;

            foreach (var def in snapshot)
            {
                var sheet = xssfWorkbook.GetSheet(def.SheetName) as XSSFSheet;
                if (sheet == null) continue;

                int firstRow = Math.Max(0, def.FirstRow);
                int lastDataRow = Math.Max(firstRow, def.LastRow);
                int firstCol = Math.Max(0, def.FirstCol);
                int lastCol = Math.Max(firstCol, def.LastCol);

                int finalLastRow = def.ShowTotalRow ? lastDataRow + 1 : lastDataRow;
                if (finalLastRow <= firstRow)
                {
                    // Excel tables require at least header + 1 data row
                    finalLastRow = firstRow + 1;
                }

                // Ensure unique column headers in header row
                var headerRow = sheet.GetRow(firstRow) ?? sheet.CreateRow(firstRow);
                var colNames = new List<string>();
                var seenColNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

                for (int c = firstCol; c <= lastCol; c++)
                {
                    var cell = headerRow.GetCell(c) ?? headerRow.CreateCell(c);
                    string raw = cell.ToString()?.Trim() ?? string.Empty;
                    if (string.IsNullOrEmpty(raw))
                    {
                        raw = $"Column{c - firstCol + 1}";
                        cell.SetCellValue(raw);
                    }
                    string uniqueCol = raw;
                    int suffix = 2;
                    while (!seenColNames.Add(uniqueCol))
                    {
                        uniqueCol = $"{raw}{suffix++}";
                    }
                    if (!string.Equals(uniqueCol, raw, StringComparison.Ordinal))
                    {
                        cell.SetCellValue(uniqueCol);
                    }
                    colNames.Add(uniqueCol);
                }

                // Populate Total Row if requested
                var totalsMap = ParseTotalsSpec(def.TotalsSpec);
                if (def.ShowTotalRow)
                {
                    var totalRowObj = sheet.GetRow(finalLastRow) ?? sheet.CreateRow(finalLastRow);
                    for (int i = 0; i < colNames.Count; i++)
                    {
                        int c = firstCol + i;
                        string colName = colNames[i];
                        var cell = totalRowObj.GetCell(c) ?? totalRowObj.CreateCell(c);
                        if (totalsMap.TryGetValue(colName, out var fnName))
                        {
                            int subtotalCode = GetSubtotalCode(fnName);
                            string colLetter = CellReference.ConvertNumToColString(c);
                            cell.SetCellFormula($"SUBTOTAL({subtotalCode},{colLetter}{firstRow + 2}:{colLetter}{lastDataRow + 1})");
                        }
                        else if (i == 0)
                        {
                            cell.SetCellValue(def.TotalLabel);
                        }
                    }
                }

                var startRef = new CellReference(firstRow, firstCol);
                var endRef = new CellReference(finalLastRow, lastCol);
                var areaRef = new AreaReference(startRef, endRef, SpreadsheetVersion.EXCEL2007);

                var table = sheet.CreateTable();
                string tableName = SanitizeTableName(def.TableName, usedNames, nextId);
                usedNames.Add(tableName);

                var ctTable = table.GetCTTable();
                ctTable.id = nextId++;
                ctTable.name = tableName;
                ctTable.displayName = tableName;
                ctTable.@ref = areaRef.FormatAsString();
                ctTable.headerRowCount = 1;

                if (def.ShowTotalRow)
                {
                    ctTable.totalsRowShown = true;
                    ctTable.totalsRowCount = 1;
                }
                else
                {
                    ctTable.totalsRowShown = false;
                }

                if (def.ShowAutoFilter)
                {
                    var filterRange = new CellRangeAddress(firstRow, lastDataRow, firstCol, lastCol);
                    ctTable.autoFilter = new CT_AutoFilter { @ref = filterRange.FormatAsString() };
                }

                // Configure columns
                if (ctTable.tableColumns == null)
                {
                    ctTable.tableColumns = new CT_TableColumns();
                }
                ctTable.tableColumns.tableColumn.Clear();
                for (int i = 0; i < colNames.Count; i++)
                {
                    var col = new CT_TableColumn
                    {
                        id = (uint)(i + 1),
                        name = colNames[i]
                    };

                    if (def.ShowTotalRow)
                    {
                        if (totalsMap.TryGetValue(colNames[i], out var fnName))
                        {
                            col.totalsRowFunction = MapTotalsRowFunction(fnName);
                        }
                        else if (i == 0)
                        {
                            col.totalsRowLabel = def.TotalLabel;
                        }
                    }

                    ctTable.tableColumns.tableColumn.Add(col);
                }
                ctTable.tableColumns.count = (uint)colNames.Count;
                ctTable.tableColumns.countSpecified = true;

                // Configure style
                ctTable.tableStyleInfo = new CT_TableStyleInfo
                {
                    name = def.StyleName,
                    showFirstColumn = false,
                    showLastColumn = false,
                    showRowStripes = def.ShowRowStripes,
                    showColumnStripes = def.ShowColumnStripes
                };
            }
        }

        private static HashSet<string> CollectExistingTableNames(XSSFWorkbook wb)
        {
            var names = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            for (int i = 0; i < wb.NumberOfSheets; i++)
            {
                if (wb.GetSheetAt(i) is not XSSFSheet s) continue;
                var tables = s.GetTables();
                if (tables == null) continue;
                foreach (var t in tables)
                {
                    if (!string.IsNullOrWhiteSpace(t.Name)) names.Add(t.Name);
                }
            }
            return names;
        }

        private static uint CollectMaxTableId(XSSFWorkbook wb)
        {
            uint maxId = 0;
            for (int i = 0; i < wb.NumberOfSheets; i++)
            {
                if (wb.GetSheetAt(i) is not XSSFSheet s) continue;
                var tables = s.GetTables();
                if (tables == null) continue;
                foreach (var t in tables)
                {
                    uint id = t.GetCTTable()?.id ?? 0;
                    if (id > maxId) maxId = id;
                }
            }
            return maxId;
        }

        private static string SanitizeTableName(string? raw, HashSet<string> usedNames, uint fallbackId)
        {
            string candidate = string.IsNullOrWhiteSpace(raw) ? $"Table{fallbackId}" : raw!.Trim();
            candidate = InvalidTableNameChars.Replace(candidate, "_");
            if (candidate.Length == 0 || (!char.IsLetter(candidate[0]) && candidate[0] != '_'))
            {
                candidate = "_" + candidate;
            }
            string unique = candidate;
            int n = 2;
            while (usedNames.Contains(unique))
            {
                unique = $"{candidate}_{n++}";
            }
            return unique;
        }

        private static Dictionary<string, string> ParseTotalsSpec(string? spec)
        {
            var map = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            if (string.IsNullOrWhiteSpace(spec)) return map;
            foreach (var part in spec!.Split(','))
            {
                int colon = part.IndexOf(':');
                if (colon <= 0) continue;
                string col = part.Substring(0, colon).Trim();
                string fn = part.Substring(colon + 1).Trim().ToUpperInvariant();
                if (col.Length > 0 && fn.Length > 0)
                {
                    map[col] = fn;
                }
            }
            return map;
        }

        private static int GetSubtotalCode(string fn) => fn switch
        {
            "AVERAGE" or "AVG" => 101,
            "COUNT" => 102,
            "COUNTA" => 103,
            "MAX" => 104,
            "MIN" => 105,
            "STDDEV" or "STDEV" => 107,
            "VAR" => 110,
            _ => 109 // SUM
        };

        private static ST_TotalsRowFunction MapTotalsRowFunction(string fn) => fn switch
        {
            "AVERAGE" or "AVG" => ST_TotalsRowFunction.average,
            "COUNT" => ST_TotalsRowFunction.countNums,
            "COUNTA" => ST_TotalsRowFunction.count,
            "MAX" => ST_TotalsRowFunction.max,
            "MIN" => ST_TotalsRowFunction.min,
            "STDDEV" or "STDEV" => ST_TotalsRowFunction.stdDev,
            "VAR" => ST_TotalsRowFunction.var,
            _ => ST_TotalsRowFunction.sum
        };
    }
}
