using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text.RegularExpressions;
using NPOI.SS.UserModel;
using NPOI.SS.Util;

namespace Jxls.Npoi.Calculation
{
    /// <summary>
    /// Details about an Excel formula or cached cell error discovered during workbook auditing.
    /// </summary>
    public sealed class FormulaErrorInfo
    {
        public string SheetName { get; set; } = string.Empty;
        public string CellAddress { get; set; } = string.Empty;
        public string? Formula { get; set; }
        public string ErrorCode { get; set; } = string.Empty;
        public string Message { get; set; } = string.Empty;
    }

    /// <summary>
    /// Structured dependency graph and health report returned by <see cref="JxlsFormulaAuditor.Audit"/>.
    /// </summary>
    public sealed class FormulaAuditReport
    {
        /// <summary>Total number of formula cells inspected across the workbook.</summary>
        public int TotalFormulaCells { get; internal set; }

        /// <summary>Map from canonical cell key (<c>Sheet!A1</c>) to all cells it directly references.</summary>
        public Dictionary<string, HashSet<string>> Precedents { get; } = new(StringComparer.OrdinalIgnoreCase);

        /// <summary>Reverse map from canonical cell key (<c>Sheet!B1</c>) to all formula cells depending on it.</summary>
        public Dictionary<string, HashSet<string>> Dependents { get; } = new(StringComparer.OrdinalIgnoreCase);

        /// <summary>Detected circular reference chains (each list starts and ends at the cycle entry cell).</summary>
        public List<List<string>> CircularReferences { get; } = new();

        /// <summary>Formula evaluation errors (<c>#DIV/0!</c>, <c>#REF!</c>, <c>#NAME?</c>, <c>#VALUE!</c>, <c>#SPILL!</c>, etc.).</summary>
        public List<FormulaErrorInfo> Errors { get; } = new();

        /// <summary>Returns <c>true</c> when any circular reference or formula error was detected.</summary>
        public bool HasIssues => CircularReferences.Count > 0 || Errors.Count > 0;

        /// <summary>Gets all direct precedent cells for <paramref name="canonicalCellAddress"/> (e.g. <c>"Sheet1!C2"</c>).</summary>
        public IReadOnlyCollection<string> GetPrecedents(string canonicalCellAddress)
            => Precedents.TryGetValue(canonicalCellAddress, out var set) ? set : Array.Empty<string>();

        /// <summary>Gets all direct dependent cells for <paramref name="canonicalCellAddress"/> (e.g. <c>"Sheet1!A1"</c>).</summary>
        public IReadOnlyCollection<string> GetDependents(string canonicalCellAddress)
            => Dependents.TryGetValue(canonicalCellAddress, out var set) ? set : Array.Empty<string>();
    }

    /// <summary>
    /// Pure-managed workbook formula dependency auditor that builds Precedents/Dependents graphs,
    /// detects Circular References via DFS cycle detection, and reports formula errors.
    /// </summary>
    public static class JxlsFormulaAuditor
    {
        private const int MaxRangeExpansionCells = 10_000;

        private static readonly Regex StringLiteralRegex = new(@"""(?:""""|[^""])*""", RegexOptions.Compiled);

        private static readonly Regex CellOrRangeRefRegex = new(
            @"(?<![A-Za-z0-9_])(?:(?:'((?:[^']|'')+)'|([A-Za-z0-9_\.\-]+))!)?\$?([A-Za-z]{1,3})\$?([0-9]{1,7})(?::\$?([A-Za-z]{1,3})\$?([0-9]{1,7}))?(?![A-Za-z0-9_\(])",
            RegexOptions.Compiled);

        private static readonly HashSet<string> KnownErrorStrings = new(StringComparer.OrdinalIgnoreCase)
        {
            "#DIV/0!", "#N/A", "#NAME?", "#NULL!", "#NUM!", "#REF!", "#VALUE!", "#SPILL!", "#CALC!"
        };

        /// <summary>
        /// Audits all formulas in <paramref name="workbook"/>, constructing Precedents/Dependents graphs,
        /// detecting circular reference chains, and optionally evaluating formulas to surface runtime errors.
        /// </summary>
        public static FormulaAuditReport Audit(IWorkbook workbook, bool evaluateFormulas = true)
        {
            if (workbook == null) throw new ArgumentNullException(nameof(workbook));

            var report = new FormulaAuditReport();
            var formulaCells = new Dictionary<string, (ISheet Sheet, ICell Cell)>(StringComparer.OrdinalIgnoreCase);

            // 1. Collect formulas, build Precedents & Dependents, and capture literal error cells (e.g. #SPILL!)
            for (int s = 0; s < workbook.NumberOfSheets; s++)
            {
                var sheet = workbook.GetSheetAt(s);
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

                        string cellKey = CanonicalKey(sheet.SheetName, r, c);

                        if (cell.CellType == CellType.Error)
                        {
                            string errCode = FormulaError.ForInt(cell.ErrorCellValue).String;
                            report.Errors.Add(new FormulaErrorInfo
                            {
                                SheetName = sheet.SheetName,
                                CellAddress = cellKey,
                                ErrorCode = errCode,
                                Message = $"Cell contains error value {errCode}."
                            });
                            continue;
                        }

                        if (cell.CellType == CellType.String && KnownErrorStrings.Contains(cell.StringCellValue))
                        {
                            report.Errors.Add(new FormulaErrorInfo
                            {
                                SheetName = sheet.SheetName,
                                CellAddress = cellKey,
                                ErrorCode = cell.StringCellValue,
                                Message = $"Cell contains dynamic array or formula error {cell.StringCellValue}."
                            });
                            continue;
                        }

                        if (cell.CellType != CellType.Formula) continue;

                        report.TotalFormulaCells++;
                        formulaCells[cellKey] = (sheet, cell);

                        var refs = ExtractReferencedCells(cell.CellFormula, sheet.SheetName, workbook);
                        if (!report.Precedents.TryGetValue(cellKey, out var precSet))
                        {
                            precSet = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                            report.Precedents[cellKey] = precSet;
                        }

                        foreach (var target in refs)
                        {
                            precSet.Add(target);
                            if (!report.Dependents.TryGetValue(target, out var depSet))
                            {
                                depSet = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                                report.Dependents[target] = depSet;
                            }
                            depSet.Add(cellKey);
                        }
                    }
                }
            }

            // 2. Detect Circular References using 3-color DFS
            var circularNodes = DetectCircularReferences(report);

            // 3. Evaluate non-circular formula cells (optional) to detect #DIV/0!, #REF!, #VALUE!, #NAME?, etc.
            if (evaluateFormulas && formulaCells.Count > 0)
            {
                var evaluator = workbook.GetCreationHelper().CreateFormulaEvaluator();
                foreach (var kv in formulaCells)
                {
                    if (circularNodes.Contains(kv.Key)) continue;

                    var (sheet, cell) = kv.Value;
                    try
                    {
                        var evaluated = evaluator.Evaluate(cell);
                        if (evaluated != null && evaluated.CellType == CellType.Error)
                        {
                            string errCode = FormulaError.ForInt(evaluated.ErrorValue).String;
                            report.Errors.Add(new FormulaErrorInfo
                            {
                                SheetName = sheet.SheetName,
                                CellAddress = kv.Key,
                                Formula = cell.CellFormula,
                                ErrorCode = errCode,
                                Message = $"Formula '={cell.CellFormula}' evaluated to {errCode}."
                            });
                        }
                    }
                    catch (Exception ex)
                    {
                        // Check if cached result is an error
                        if (cell.CachedFormulaResultType == CellType.Error)
                        {
                            string errCode = FormulaError.ForInt(cell.ErrorCellValue).String;
                            report.Errors.Add(new FormulaErrorInfo
                            {
                                SheetName = sheet.SheetName,
                                CellAddress = kv.Key,
                                Formula = cell.CellFormula,
                                ErrorCode = errCode,
                                Message = $"Formula '={cell.CellFormula}' has cached error {errCode}."
                            });
                        }
                        else if (ex.Message.IndexOf("NotImplemented", StringComparison.OrdinalIgnoreCase) < 0)
                        {
                            report.Errors.Add(new FormulaErrorInfo
                            {
                                SheetName = sheet.SheetName,
                                CellAddress = kv.Key,
                                Formula = cell.CellFormula,
                                ErrorCode = "#VALUE!",
                                Message = $"Formula evaluation failed: {ex.Message}"
                            });
                        }
                    }
                }
            }

            return report;
        }

        private static HashSet<string> DetectCircularReferences(FormulaAuditReport report)
        {
            // 0 = unvisited, 1 = visiting (on stack), 2 = visited
            var state = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
            var stack = new List<string>();
            var seenCycleKeys = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var allCycleNodes = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            foreach (var node in report.Precedents.Keys)
            {
                if (!state.ContainsKey(node))
                {
                    Dfs(node, report.Precedents, state, stack, report.CircularReferences, seenCycleKeys, allCycleNodes);
                }
            }

            return allCycleNodes;
        }

        private static void Dfs(
            string node,
            Dictionary<string, HashSet<string>> graph,
            Dictionary<string, int> state,
            List<string> stack,
            List<List<string>> cycles,
            HashSet<string> seenCycleKeys,
            HashSet<string> allCycleNodes)
        {
            state[node] = 1;
            stack.Add(node);

            if (graph.TryGetValue(node, out var neighbors))
            {
                foreach (var next in neighbors)
                {
                    state.TryGetValue(next, out int nextState);
                    if (nextState == 1)
                    {
                        int idx = stack.FindIndex(s => string.Equals(s, next, StringComparison.OrdinalIgnoreCase));
                        if (idx >= 0)
                        {
                            var cycle = stack.Skip(idx).ToList();
                            cycle.Add(next);

                            // Canonicalize cycle key to avoid duplicates
                            var sortedKey = string.Join("|", cycle.Take(cycle.Count - 1).OrderBy(x => x, StringComparer.OrdinalIgnoreCase));
                            if (seenCycleKeys.Add(sortedKey))
                            {
                                cycles.Add(cycle);
                            }
                            foreach (var n in cycle) allCycleNodes.Add(n);
                        }
                    }
                    else if (nextState == 0 && graph.ContainsKey(next))
                    {
                        Dfs(next, graph, state, stack, cycles, seenCycleKeys, allCycleNodes);
                    }
                }
            }

            stack.RemoveAt(stack.Count - 1);
            state[node] = 2;
        }

        private static List<string> ExtractReferencedCells(string? formula, string defaultSheetName, IWorkbook workbook)
        {
            var result = new List<string>();
            if (string.IsNullOrWhiteSpace(formula)) return result;

            // Strip string literals so "A1" inside text is never treated as a cell reference
            string cleaned = StringLiteralRegex.Replace(formula, "\"\"");

            foreach (Match m in CellOrRangeRefRegex.Matches(cleaned))
            {
                string? quotedSheet = m.Groups[1].Success ? m.Groups[1].Value.Replace("''", "'") : null;
                string? plainSheet = m.Groups[2].Success ? m.Groups[2].Value : null;
                string sheetName = quotedSheet ?? plainSheet ?? defaultSheetName;

                int c1 = CellReference.ConvertColStringToIndex(m.Groups[3].Value);
                if (!int.TryParse(m.Groups[4].Value, NumberStyles.Integer, CultureInfo.InvariantCulture, out int r1OneBased)) continue;
                int r1 = r1OneBased - 1;
                if (r1 < 0 || c1 < 0 || c1 > 16383) continue;

                int c2 = m.Groups[5].Success ? CellReference.ConvertColStringToIndex(m.Groups[5].Value) : c1;
                int r2 = m.Groups[6].Success && int.TryParse(m.Groups[6].Value, NumberStyles.Integer, CultureInfo.InvariantCulture, out int r2OneBased)
                    ? r2OneBased - 1
                    : r1;

                int minR = Math.Min(r1, r2), maxR = Math.Max(r1, r2);
                int minC = Math.Min(c1, c2), maxC = Math.Max(c1, c2);

                // Clamp huge ranges (e.g. A1:A1048576) to sheet bounds + safety cap
                var targetSheet = workbook.GetSheet(sheetName);
                if (targetSheet != null && maxR > targetSheet.LastRowNum && (maxR - minR + 1) > 1000)
                {
                    maxR = Math.Max(minR, targetSheet.LastRowNum);
                }

                int added = 0;
                for (int r = minR; r <= maxR && added < MaxRangeExpansionCells; r++)
                {
                    for (int c = minC; c <= maxC && added < MaxRangeExpansionCells; c++)
                    {
                        result.Add(CanonicalKey(sheetName, r, c));
                        added++;
                    }
                }
            }

            return result;
        }

        internal static string CanonicalKey(string sheetName, int rowIndex, int colIndex)
        {
            string colStr = CellReference.ConvertNumToColString(colIndex);
            return $"{sheetName}!{colStr}{rowIndex + 1}";
        }
    }
}
