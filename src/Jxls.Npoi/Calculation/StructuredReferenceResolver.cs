using System;
using System.Collections.Generic;
using System.Linq;
using System.Text.RegularExpressions;
using NPOI.SS.UserModel;
using NPOI.SS.Util;
using NPOI.XSSF.UserModel;

namespace Jxls.Npoi.Calculation
{
    /// <summary>
    /// Resolves Excel Table Structured References (e.g. <c>SalesTable[Amount]</c>,
    /// <c>SalesTable[[#Totals],[Amount]]</c>, <c>SalesTable[[#Headers],[Amount]]</c>,
    /// <c>SalesTable[[#All],[Amount]]</c>, and current-row <c>[@Qty]</c> / <c>SalesTable[@Qty]</c>)
    /// into standard A1 range references so NPOI's formula evaluator and <see cref="DynamicArrayEvaluator"/>
    /// can compute them accurately in-process.
    /// </summary>
    public static class StructuredReferenceResolver
    {
        // Matches: TableName[[#Section],[Col]] or TableName[[Col1]:[Col2]] or TableName[Col] or [@Col]
        private static readonly Regex StructuredRefRegex = new(
            @"(?<tableName>[A-Za-z_][A-Za-z0-9_\.]*)?\[(?<inner>(?:\[[^\]]*\]|[^\[\]])+)\]",
            RegexOptions.Compiled);

        private sealed class TableMetadata
        {
            public string Name { get; set; } = string.Empty;
            public string SheetName { get; set; } = string.Empty;
            public int FirstRow { get; set; }
            public int LastRow { get; set; }
            public int FirstCol { get; set; }
            public int LastCol { get; set; }
            public int HeaderRowCount { get; set; } = 1;
            public int TotalsRowCount { get; set; }
            public Dictionary<string, int> ColumnIndexByName { get; } = new(StringComparer.OrdinalIgnoreCase);

            public int DataFirstRow => FirstRow + HeaderRowCount;
            public int DataLastRow => LastRow - TotalsRowCount;
        }

        /// <summary>
        /// Scans all formula cells in <paramref name="workbook"/> and rewrites any structured references
        /// into equivalent A1 cell/range references. Returns the number of cells rewritten.
        /// </summary>
        public static int ResolveWorkbook(IWorkbook workbook)
        {
            if (workbook is not XSSFWorkbook xssfWorkbook)
            {
                return 0;
            }

            var tables = CollectTables(xssfWorkbook);
            if (tables.Count == 0)
            {
                return 0;
            }

            int rewritten = 0;
            for (int s = 0; s < xssfWorkbook.NumberOfSheets; s++)
            {
                var sheet = xssfWorkbook.GetSheetAt(s);
                int firstRow = Math.Max(0, sheet.FirstRowNum);
                int lastRow = sheet.LastRowNum;
                for (int r = firstRow; r <= lastRow; r++)
                {
                    var row = sheet.GetRow(r);
                    if (row == null) continue;
                    int firstCol = Math.Max(0, (int)row.FirstCellNum);
                    int lastCol = row.LastCellNum;
                    for (int c = firstCol; c < lastCol; c++)
                    {
                        var cell = row.GetCell(c);
                        if (cell == null) continue;

                        string? rawFormula = null;
                        bool isStringFallback = false;
                        if (cell.CellType == CellType.Formula)
                        {
                            rawFormula = cell.CellFormula;
                        }
                        else if (cell.CellType == CellType.String)
                        {
                            string str = cell.StringCellValue ?? string.Empty;
                            if (str.StartsWith("=", StringComparison.Ordinal) && str.Contains("["))
                            {
                                rawFormula = str.Substring(1);
                                isStringFallback = true;
                            }
                        }

                        if (string.IsNullOrEmpty(rawFormula) || !rawFormula!.Contains("["))
                        {
                            continue;
                        }

                        string resolved = ResolveFormula(rawFormula, sheet.SheetName, r, c, tables);
                        if (!string.Equals(resolved, rawFormula, StringComparison.Ordinal))
                        {
                            try
                            {
                                cell.SetCellFormula(resolved);
                            }
                            catch (NPOI.SS.Formula.FormulaParseException)
                            {
                                if (isStringFallback)
                                {
                                    cell.SetCellValue("=" + resolved);
                                }
                            }
                            rewritten++;
                        }
                    }
                }
            }

            return rewritten;
        }

        /// <summary>
        /// Resolves structured references inside a single formula string against the tables in <paramref name="workbook"/>.
        /// </summary>
        public static string ResolveFormula(IWorkbook workbook, string sheetName, int rowIndex, int colIndex, string formula)
        {
            if (workbook is not XSSFWorkbook xssfWorkbook || string.IsNullOrEmpty(formula) || !formula.Contains("["))
            {
                return formula;
            }
            var tables = CollectTables(xssfWorkbook);
            return tables.Count == 0 ? formula : ResolveFormula(formula, sheetName, rowIndex, colIndex, tables);
        }

        private static string ResolveFormula(
            string formula,
            string currentSheetName,
            int currentRow,
            int currentCol,
            List<TableMetadata> tables)
        {
            // Skip content inside string literals
            var sb = new System.Text.StringBuilder(formula.Length);
            bool inQuotes = false;
            int segmentStart = 0;

            for (int i = 0; i < formula.Length; i++)
            {
                if (formula[i] == '"')
                {
                    if (!inQuotes)
                    {
                        if (i > segmentStart)
                        {
                            sb.Append(ReplaceOutsideQuotes(formula.Substring(segmentStart, i - segmentStart), currentSheetName, currentRow, currentCol, tables));
                        }
                        inQuotes = true;
                        segmentStart = i;
                    }
                    else
                    {
                        if (i + 1 < formula.Length && formula[i + 1] == '"')
                        {
                            i++;
                        }
                        else
                        {
                            sb.Append(formula.Substring(segmentStart, i - segmentStart + 1));
                            inQuotes = false;
                            segmentStart = i + 1;
                        }
                    }
                }
            }

            if (segmentStart < formula.Length)
            {
                string tail = formula.Substring(segmentStart);
                sb.Append(inQuotes ? tail : ReplaceOutsideQuotes(tail, currentSheetName, currentRow, currentCol, tables));
            }

            return sb.ToString();
        }

        private static string ReplaceOutsideQuotes(
            string segment,
            string currentSheetName,
            int currentRow,
            int currentCol,
            List<TableMetadata> tables)
        {
            return StructuredRefRegex.Replace(segment, match =>
            {
                string tableName = match.Groups["tableName"].Value;
                string inner = match.Groups["inner"].Value.Trim();

                TableMetadata? table = null;
                if (!string.IsNullOrEmpty(tableName))
                {
                    table = tables.FirstOrDefault(t => string.Equals(t.Name, tableName, StringComparison.OrdinalIgnoreCase));
                }
                else
                {
                    // Implicit table reference such as [@Qty] or [#This Row]
                    table = tables.FirstOrDefault(t =>
                        string.Equals(t.SheetName, currentSheetName, StringComparison.OrdinalIgnoreCase) &&
                        currentRow >= t.FirstRow && currentRow <= t.LastRow &&
                        currentCol >= t.FirstCol && currentCol <= t.LastCol);
                }

                if (table == null)
                {
                    return match.Value;
                }

                string? a1 = TryTranslateStructuredRef(table, inner, currentSheetName, currentRow);
                return a1 ?? match.Value;
            });
        }

        private static string? TryTranslateStructuredRef(TableMetadata table, string inner, string currentSheetName, int currentRow)
        {
            string sheetPrefix = string.Equals(table.SheetName, currentSheetName, StringComparison.OrdinalIgnoreCase)
                ? string.Empty
                : FormatSheetPrefix(table.SheetName);

            // Case 1: [@ColumnName] or [#This Row],[ColumnName]
            if (inner.StartsWith("@", StringComparison.Ordinal))
            {
                string colName = UnescapeBrackets(inner.Substring(1).Trim());
                if (!table.ColumnIndexByName.TryGetValue(colName, out int colIdx))
                {
                    return null;
                }
                return $"{sheetPrefix}{CellReference.ConvertNumToColString(colIdx)}{currentRow + 1}";
            }

            // Case 2: Nested parts e.g. [#Totals],[Amount] or [#Headers],[Amount] or [#Data],[Qty]:[Price]
            if (inner.StartsWith("[", StringComparison.Ordinal))
            {
                var parts = SplitBracketTokens(inner);
                string section = "#Data";
                string? colStart = null;
                string? colEnd = null;

                foreach (var token in parts)
                {
                    string t = token.Trim();
                    if (t.StartsWith("#", StringComparison.Ordinal))
                    {
                        section = t;
                    }
                    else if (t.StartsWith("@", StringComparison.Ordinal))
                    {
                        section = "#This Row";
                        colStart = t.Substring(1).Trim();
                    }
                    else if (t.Contains(":"))
                    {
                        var rangeParts = t.Split(':');
                        colStart = UnescapeBrackets(rangeParts[0]);
                        colEnd = UnescapeBrackets(rangeParts[1]);
                    }
                    else if (colStart == null)
                    {
                        colStart = t;
                    }
                    else
                    {
                        colEnd = t;
                    }
                }

                int r1, r2;
                if (!TryResolveSectionRows(table, section, currentRow, out r1, out r2))
                {
                    return null;
                }

                int c1 = table.FirstCol;
                int c2 = table.LastCol;
                if (colStart != null)
                {
                    if (!table.ColumnIndexByName.TryGetValue(colStart, out c1)) return null;
                    c2 = c1;
                }
                if (colEnd != null)
                {
                    if (!table.ColumnIndexByName.TryGetValue(colEnd, out c2)) return null;
                }

                return FormatA1(sheetPrefix, r1, c1, r2, c2);
            }

            // Case 3: Simple section only: [#All], [#Data], [#Headers], [#Totals]
            if (inner.StartsWith("#", StringComparison.Ordinal))
            {
                if (!TryResolveSectionRows(table, inner, currentRow, out int r1, out int r2))
                {
                    return null;
                }
                return FormatA1(sheetPrefix, r1, table.FirstCol, r2, table.LastCol);
            }

            // Case 4: Simple column name: TableName[Amount]
            string simpleCol = UnescapeBrackets(inner);
            if (table.ColumnIndexByName.TryGetValue(simpleCol, out int singleCol))
            {
                int r1 = table.DataFirstRow;
                int r2 = Math.Max(r1, table.DataLastRow);
                return FormatA1(sheetPrefix, r1, singleCol, r2, singleCol);
            }

            return null;
        }

        private static bool TryResolveSectionRows(TableMetadata table, string section, int currentRow, out int r1, out int r2)
        {
            switch (section.Trim().ToUpperInvariant())
            {
                case "#ALL":
                    r1 = table.FirstRow;
                    r2 = table.LastRow;
                    return true;
                case "#HEADERS":
                    r1 = table.FirstRow;
                    r2 = table.FirstRow + Math.Max(0, table.HeaderRowCount - 1);
                    return true;
                case "#TOTALS":
                    if (table.TotalsRowCount <= 0)
                    {
                        r1 = r2 = 0;
                        return false;
                    }
                    r1 = table.LastRow;
                    r2 = table.LastRow;
                    return true;
                case "#THIS ROW":
                    r1 = currentRow;
                    r2 = currentRow;
                    return true;
                case "#DATA":
                default:
                    r1 = table.DataFirstRow;
                    r2 = Math.Max(r1, table.DataLastRow);
                    return true;
            }
        }

        private static string FormatA1(string sheetPrefix, int r1, int c1, int r2, int c2)
        {
            string start = $"{CellReference.ConvertNumToColString(c1)}{r1 + 1}";
            if (r1 == r2 && c1 == c2)
            {
                return $"{sheetPrefix}{start}";
            }
            string end = $"{CellReference.ConvertNumToColString(c2)}{r2 + 1}";
            return $"{sheetPrefix}{start}:{end}";
        }

        private static string FormatSheetPrefix(string sheetName)
        {
            bool needsQuotes = sheetName.Any(ch => !char.IsLetterOrDigit(ch) && ch != '_');
            return needsQuotes ? $"'{sheetName.Replace("'", "''")}'!" : $"{sheetName}!";
        }

        private static List<string> SplitBracketTokens(string inner)
        {
            var tokens = new List<string>();
            int i = 0;
            while (i < inner.Length)
            {
                if (inner[i] == '[')
                {
                    int close = inner.IndexOf(']', i + 1);
                    if (close < 0) break;
                    tokens.Add(inner.Substring(i + 1, close - i - 1).Trim());
                    i = close + 1;
                }
                else
                {
                    i++;
                }
            }
            return tokens;
        }

        private static string UnescapeBrackets(string s)
            => s.Trim().TrimStart('[').TrimEnd(']').Replace("'[", "[").Replace("']", "]").Trim();

        private static List<TableMetadata> CollectTables(XSSFWorkbook workbook)
        {
            var result = new List<TableMetadata>();
            for (int s = 0; s < workbook.NumberOfSheets; s++)
            {
                if (workbook.GetSheetAt(s) is not XSSFSheet sheet) continue;
                var sheetTables = sheet.GetTables();
                if (sheetTables == null || sheetTables.Count == 0) continue;

                foreach (var xssfTable in sheetTables)
                {
                    var ct = xssfTable.GetCTTable();
                    if (ct == null || string.IsNullOrWhiteSpace(ct.@ref)) continue;

                    CellRangeAddress range;
                    try
                    {
                        range = CellRangeAddress.ValueOf(ct.@ref);
                    }
                    catch
                    {
                        continue;
                    }

                    var meta = new TableMetadata
                    {
                        Name = !string.IsNullOrWhiteSpace(ct.name) ? ct.name : xssfTable.Name,
                        SheetName = sheet.SheetName,
                        FirstRow = range.FirstRow,
                        LastRow = range.LastRow,
                        FirstCol = range.FirstColumn,
                        LastCol = range.LastColumn,
                        HeaderRowCount = (int)(ct.headerRowCount > 0 ? ct.headerRowCount : 1),
                        TotalsRowCount = (int)ct.totalsRowCount
                    };

                    if (ct.tableColumns?.tableColumn != null)
                    {
                        for (int i = 0; i < ct.tableColumns.tableColumn.Count; i++)
                        {
                            string colName = ct.tableColumns.tableColumn[i].name ?? $"Column{i + 1}";
                            meta.ColumnIndexByName[colName] = range.FirstColumn + i;
                        }
                    }

                    // Fallback: read header row cells if tableColumns is empty
                    if (meta.ColumnIndexByName.Count == 0)
                    {
                        var headerRow = sheet.GetRow(range.FirstRow);
                        for (int c = range.FirstColumn; c <= range.LastColumn; c++)
                        {
                            string colName = headerRow?.GetCell(c)?.ToString()?.Trim() ?? $"Column{c - range.FirstColumn + 1}";
                            meta.ColumnIndexByName[colName] = c;
                        }
                    }

                    result.Add(meta);
                }
            }

            return result;
        }
    }
}
