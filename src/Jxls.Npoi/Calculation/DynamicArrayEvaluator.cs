using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using NPOI.SS.UserModel;
using NPOI.SS.Util;

namespace Jxls.Npoi.Calculation
{
    /// <summary>
    /// Result of evaluating an Excel 365 dynamic array formula cell.
    /// </summary>
    public sealed class DynamicArrayResult
    {
        public bool IsDynamicArray { get; set; }
        public bool IsSpillBlocked { get; set; }
        public string? Error { get; set; }
        public object?[,] Values { get; set; } = new object?[0, 0];
        public int Rows => Values.GetLength(0);
        public int Cols => Values.GetLength(1);
    }

    /// <summary>
    /// Pure-managed Excel 365 Dynamic Array formula evaluator supporting
    /// <c>UNIQUE</c>, <c>SORT</c>, <c>FILTER</c>, <c>SEQUENCE</c>, <c>TEXTSPLIT</c>,
    /// <c>VSTACK</c>, <c>HSTACK</c>, <c>LET</c>, and <c>XMATCH</c> with automatic 2D spill
    /// and <c>#SPILL!</c> collision detection.
    /// </summary>
    public static class DynamicArrayEvaluator
    {
        private static readonly HashSet<string> DynamicArrayFunctions = new(StringComparer.OrdinalIgnoreCase)
        {
            "UNIQUE", "SORT", "FILTER", "SEQUENCE", "TEXTSPLIT", "VSTACK", "HSTACK", "LET", "XMATCH",
            "LAMBDA", "MAP", "REDUCE", "SCAN", "BYROW", "BYCOL", "MAKEARRAY"
        };

        private static readonly Regex RangeRefRegex = new(
            @"^(?:(?:'((?:[^']|'')+)'|([A-Za-z0-9_\.\-]+))!)?\$?([A-Za-z]{1,3})\$?([0-9]+)(?::\$?([A-Za-z]{1,3})\$?([0-9]+))?$",
            RegexOptions.Compiled);

        private static readonly Regex FunctionCallRegex = new(
            @"^(?:_xlfn\.)?([A-Za-z_][A-Za-z0-9_\.]*)\s*\((.*)\)$",
            RegexOptions.Compiled | RegexOptions.Singleline);

        /// <summary>
        /// Scans all worksheets (or those specified in <paramref name="options"/>) and evaluates
        /// Excel 365 dynamic array formulas, spilling results into adjacent cells or writing <c>#SPILL!</c>
        /// if any target spill cell is already occupied.
        /// </summary>
        public static int EvaluateWorkbook(IWorkbook workbook, FormulaEvaluationOptions? options = null)
        {
            if (workbook == null) throw new ArgumentNullException(nameof(workbook));
            options ??= new FormulaEvaluationOptions();

            var evaluator = workbook.GetCreationHelper().CreateFormulaEvaluator();
            int evaluatedCount = 0;

            for (int s = 0; s < workbook.NumberOfSheets; s++)
            {
                var sheet = workbook.GetSheetAt(s);
                if (options.SheetNames.Count > 0 && !options.SheetNames.Contains(sheet.SheetName))
                {
                    continue;
                }

                // Collect dynamic array cells first so spilling doesn't interfere with iteration
                var targets = new List<ICell>();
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
                        string? formulaText = TryGetDynamicFormulaText(cell);
                        if (formulaText != null)
                        {
                            targets.Add(cell);
                        }
                    }
                }

                foreach (var cell in targets)
                {
                    var res = EvaluateCell(workbook, sheet, cell, evaluator);
                    if (res.IsDynamicArray)
                    {
                        evaluatedCount++;
                    }
                }
            }

            return evaluatedCount;
        }

        /// <summary>
        /// Sets an Excel 365 dynamic array formula (including <c>LET(...)</c> with local variable names)
        /// on <paramref name="cell"/>, falling back cleanly if NPOI's legacy formula parser rejects
        /// modern syntax such as <c>LET</c> variable bindings.
        /// </summary>
        public static void SetDynamicArrayFormula(ICell cell, string formula)
        {
            if (cell == null) throw new ArgumentNullException(nameof(cell));
            if (string.IsNullOrWhiteSpace(formula)) throw new ArgumentException("Formula must not be empty.", nameof(formula));

            string clean = formula.Trim().TrimStart('=').Trim();
            try
            {
                cell.SetCellFormula(clean);
            }
            catch (NPOI.SS.Formula.FormulaParseException)
            {
                // NPOI's legacy FormulaParser rejects Excel 365 LET local identifiers; store as '=...' for DynamicArrayEvaluator.
                cell.SetCellValue("=" + clean);
            }
        }

        private static string? TryGetDynamicFormulaText(ICell cell)
        {
            if (cell.CellType == CellType.Formula && IsDynamicArrayFormula(cell.CellFormula))
            {
                return cell.CellFormula;
            }
            if (cell.CellType == CellType.String)
            {
                string s = cell.StringCellValue;
                if (!string.IsNullOrWhiteSpace(s) && s.TrimStart().StartsWith("=", StringComparison.Ordinal) && IsDynamicArrayFormula(s))
                {
                    return s;
                }
            }
            return null;
        }

        /// <summary>
        /// Returns <c>true</c> if <paramref name="formula"/> invokes a supported Excel 365 dynamic array function.
        /// </summary>
        public static bool IsDynamicArrayFormula(string? formula)
        {
            if (string.IsNullOrWhiteSpace(formula)) return false;
            string expr = formula!.Trim().TrimStart('=').Trim();
            var match = FunctionCallRegex.Match(expr);
            if (!match.Success) return false;
            string fn = match.Groups[1].Value;
            return DynamicArrayFunctions.Contains(fn);
        }

        /// <summary>
        /// Evaluates a single dynamic array formula cell and spills its 2D result into the sheet.
        /// </summary>
        public static DynamicArrayResult EvaluateCell(
            IWorkbook workbook,
            ISheet sheet,
            ICell cell,
            IFormulaEvaluator? evaluator = null)
        {
            if (workbook == null) throw new ArgumentNullException(nameof(workbook));
            if (sheet == null) throw new ArgumentNullException(nameof(sheet));
            if (cell == null) throw new ArgumentNullException(nameof(cell));

            string? rawFormula = TryGetDynamicFormulaText(cell);
            if (rawFormula == null)
            {
                return new DynamicArrayResult { IsDynamicArray = false };
            }

            evaluator ??= workbook.GetCreationHelper().CreateFormulaEvaluator();
            string expr = rawFormula.Trim().TrimStart('=').Trim();
            var env = new Dictionary<string, object?[,]>(StringComparer.OrdinalIgnoreCase);

            object?[,] matrix;
            try
            {
                matrix = EvalExpression(expr, workbook, sheet, evaluator, env);
            }
            catch (LambdaAndFunctionalEvaluator.RecursionLimitException)
            {
                cell.SetCellValue("#CALC!");
                return new DynamicArrayResult
                {
                    IsDynamicArray = true,
                    Error = "#CALC!",
                    Values = new object?[,] { { "#CALC!" } }
                };
            }
            catch (DynamicArrayErrorException ex)
            {
                cell.SetCellValue(ex.ErrorCode);
                return new DynamicArrayResult
                {
                    IsDynamicArray = true,
                    Error = ex.ErrorCode,
                    Values = new object?[,] { { ex.ErrorCode } }
                };
            }
            catch
            {
                cell.SetCellValue("#VALUE!");
                return new DynamicArrayResult
                {
                    IsDynamicArray = true,
                    Error = "#VALUE!",
                    Values = new object?[,] { { "#VALUE!" } }
                };
            }

            int rows = matrix.GetLength(0);
            int cols = matrix.GetLength(1);
            if (rows == 0 || cols == 0)
            {
                cell.SetCellValue("#CALC!");
                return new DynamicArrayResult
                {
                    IsDynamicArray = true,
                    Error = "#CALC!",
                    Values = new object?[,] { { "#CALC!" } }
                };
            }

            int originRow = cell.RowIndex;
            int originCol = cell.ColumnIndex;

            // Check spill collisions for every cell except (0, 0)
            for (int r = 0; r < rows; r++)
            {
                for (int c = 0; c < cols; c++)
                {
                    if (r == 0 && c == 0) continue;
                    var targetCell = sheet.GetRow(originRow + r)?.GetCell(originCol + c);
                    if (IsCellOccupied(targetCell))
                    {
                        cell.SetCellValue("#SPILL!");
                        return new DynamicArrayResult
                        {
                            IsDynamicArray = true,
                            IsSpillBlocked = true,
                            Error = "#SPILL!",
                            Values = matrix
                        };
                    }
                }
            }

            // Write spilled matrix values
            for (int r = 0; r < rows; r++)
            {
                var targetRow = sheet.GetRow(originRow + r) ?? sheet.CreateRow(originRow + r);
                for (int c = 0; c < cols; c++)
                {
                    var targetCell = targetRow.GetCell(originCol + c) ?? targetRow.CreateCell(originCol + c);
                    WriteCellValue(targetCell, matrix[r, c]);
                }
            }

            return new DynamicArrayResult
            {
                IsDynamicArray = true,
                IsSpillBlocked = false,
                Values = matrix
            };
        }

        private static bool IsCellOccupied(ICell? cell)
        {
            if (cell == null) return false;
            return cell.CellType switch
            {
                CellType.Blank => false,
                CellType.String => !string.IsNullOrEmpty(cell.StringCellValue),
                _ => true
            };
        }

        private static void WriteCellValue(ICell cell, object? value)
        {
            if (value == null)
            {
                cell.SetBlank();
                return;
            }
            switch (value)
            {
                case bool b:
                    cell.SetCellValue(b);
                    break;
                case double d:
                    cell.SetCellValue(d);
                    break;
                case int i:
                    cell.SetCellValue(i);
                    break;
                case long l:
                    cell.SetCellValue(l);
                    break;
                case decimal dec:
                    cell.SetCellValue((double)dec);
                    break;
                case DateTime dt:
                    cell.SetCellValue(dt);
                    break;
                default:
                    cell.SetCellValue(Convert.ToString(value, CultureInfo.InvariantCulture) ?? string.Empty);
                    break;
            }
        }

        private static object?[,] EvalExpression(
            string expr,
            IWorkbook workbook,
            ISheet currentSheet,
            IFormulaEvaluator evaluator,
            Dictionary<string, object?[,]> env,
            int depth = 0)
        {
            if (depth > LambdaAndFunctionalEvaluator.MaxRecursionDepth)
            {
                throw new LambdaAndFunctionalEvaluator.RecursionLimitException();
            }

            expr = StripOuterParens(expr.Trim());
            if (string.IsNullOrEmpty(expr))
            {
                return Scalar(null);
            }

            // 0. Direct LAMBDA(...) (args) immediate invocation
            if (TrySplitImmediateLambdaCall(expr, out string lambdaExpr, out string callArgsStr))
            {
                var closureMat = EvalExpression(lambdaExpr, workbook, currentSheet, evaluator, env, depth + 1);
                if (closureMat.GetLength(0) == 1 && closureMat.GetLength(1) == 1 && closureMat[0, 0] is LambdaClosure closure)
                {
                    var callRawArgs = SplitTopLevelArgs(callArgsStr);
                    var callVals = new List<object?[,]>(callRawArgs.Count);
                    foreach (var a in callRawArgs)
                    {
                        callVals.Add(EvalExpression(a, workbook, currentSheet, evaluator, env, depth + 1));
                    }
                    return LambdaAndFunctionalEvaluator.InvokeLambda(
                        closure,
                        callVals,
                        env,
                        (sub, subEnv, d) => EvalExpression(sub, workbook, currentSheet, evaluator, subEnv, d),
                        depth + 1);
                }
            }

            // 1. Check LET-bound variables
            if (env.TryGetValue(expr, out var boundVal))
            {
                return boundVal;
            }

            // 2. String literal
            if (expr.Length >= 2 && expr[0] == '"' && expr[expr.Length - 1] == '"' && IsSingleQuotedLiteral(expr))
            {
                return Scalar(expr.Substring(1, expr.Length - 2).Replace("\"\"", "\""));
            }

            // 3. Boolean literal
            if (string.Equals(expr, "TRUE", StringComparison.OrdinalIgnoreCase)) return Scalar(true);
            if (string.Equals(expr, "FALSE", StringComparison.OrdinalIgnoreCase)) return Scalar(false);

            // 4. Numeric literal
            if (double.TryParse(expr, NumberStyles.Any, CultureInfo.InvariantCulture, out double numLit))
            {
                return Scalar(numLit);
            }

            // 5. Binary comparison / arithmetic operators at top level (for FILTER criteria & LET expressions)
            if (TrySplitTopLevelBinary(expr, out string leftExpr, out string op, out string rightExpr))
            {
                var left = EvalExpression(leftExpr, workbook, currentSheet, evaluator, env);
                var right = EvalExpression(rightExpr, workbook, currentSheet, evaluator, env);
                return ApplyBinaryOperator(left, op, right);
            }

            // 6. Function call
            var fnMatch = FunctionCallRegex.Match(expr);
            if (fnMatch.Success)
            {
                string fnName = fnMatch.Groups[1].Value.ToUpperInvariant();
                var rawArgs = SplitTopLevelArgs(fnMatch.Groups[2].Value);

                // Check if calling a LET-bound LAMBDA closure (e.g. fn(10))
                if (env.TryGetValue(fnName, out var boundFn) &&
                    boundFn.GetLength(0) == 1 && boundFn.GetLength(1) == 1 &&
                    boundFn[0, 0] is LambdaClosure boundClosure)
                {
                    var callVals = new List<object?[,]>(rawArgs.Count);
                    foreach (var a in rawArgs)
                    {
                        callVals.Add(EvalExpression(a, workbook, currentSheet, evaluator, env, depth + 1));
                    }
                    return LambdaAndFunctionalEvaluator.InvokeLambda(
                        boundClosure,
                        callVals,
                        env,
                        (sub, subEnv, d) => EvalExpression(sub, workbook, currentSheet, evaluator, subEnv, d),
                        depth + 1);
                }

                LambdaAndFunctionalEvaluator.EvalCallback cb = (sub, subEnv, d) =>
                    EvalExpression(sub, workbook, currentSheet, evaluator, subEnv, d);

                return fnName switch
                {
                    "UNIQUE" => EvalUnique(rawArgs, workbook, currentSheet, evaluator, env),
                    "SORT" => EvalSort(rawArgs, workbook, currentSheet, evaluator, env),
                    "FILTER" => EvalFilter(rawArgs, workbook, currentSheet, evaluator, env),
                    "SEQUENCE" => EvalSequence(rawArgs, workbook, currentSheet, evaluator, env),
                    "TEXTSPLIT" => EvalTextSplit(rawArgs, workbook, currentSheet, evaluator, env),
                    "VSTACK" => EvalVStack(rawArgs, workbook, currentSheet, evaluator, env),
                    "HSTACK" => EvalHStack(rawArgs, workbook, currentSheet, evaluator, env),
                    "LET" => EvalLet(rawArgs, workbook, currentSheet, evaluator, env),
                    "XMATCH" => EvalXMatch(rawArgs, workbook, currentSheet, evaluator, env),
                    "LAMBDA" => Scalar(LambdaAndFunctionalEvaluator.ParseLambda(rawArgs, env)),
                    "MAP" => LambdaAndFunctionalEvaluator.EvalMap(rawArgs, env, cb, depth),
                    "REDUCE" => LambdaAndFunctionalEvaluator.EvalReduce(rawArgs, env, cb, depth),
                    "SCAN" => LambdaAndFunctionalEvaluator.EvalScan(rawArgs, env, cb, depth),
                    "BYROW" => LambdaAndFunctionalEvaluator.EvalByRow(rawArgs, env, cb, depth),
                    "BYCOL" => LambdaAndFunctionalEvaluator.EvalByCol(rawArgs, env, cb, depth),
                    "MAKEARRAY" => LambdaAndFunctionalEvaluator.EvalMakeArray(rawArgs, env, cb, depth),
                    "IF" => EvalIf(rawArgs, workbook, currentSheet, evaluator, env, depth),
                    "SUM" => EvalAggregate(rawArgs, workbook, currentSheet, evaluator, env, "SUM"),
                    "AVERAGE" => EvalAggregate(rawArgs, workbook, currentSheet, evaluator, env, "AVERAGE"),
                    "COUNT" => EvalAggregate(rawArgs, workbook, currentSheet, evaluator, env, "COUNT"),
                    "COUNTA" => EvalAggregate(rawArgs, workbook, currentSheet, evaluator, env, "COUNTA"),
                    "MAX" => EvalAggregate(rawArgs, workbook, currentSheet, evaluator, env, "MAX"),
                    "MIN" => EvalAggregate(rawArgs, workbook, currentSheet, evaluator, env, "MIN"),
                    _ => throw new DynamicArrayErrorException("#NAME?")
                };
            }

            // 7. Range or cell reference
            var rangeMatch = RangeRefRegex.Match(expr);
            if (rangeMatch.Success)
            {
                return ReadRange(rangeMatch, workbook, currentSheet, evaluator);
            }

            throw new DynamicArrayErrorException("#NAME?");
        }

        private static bool TrySplitImmediateLambdaCall(string expr, out string lambdaExpr, out string callArgsStr)
        {
            lambdaExpr = string.Empty;
            callArgsStr = string.Empty;
            if (!expr.StartsWith("LAMBDA", StringComparison.OrdinalIgnoreCase) &&
                !expr.StartsWith("_xlfn.LAMBDA", StringComparison.OrdinalIgnoreCase))
            {
                return false;
            }
            int open1 = expr.IndexOf('(');
            if (open1 < 0 || !expr.EndsWith(")", StringComparison.Ordinal)) return false;

            int depth = 0;
            bool inStr = false;
            int close1 = -1;
            for (int i = open1; i < expr.Length; i++)
            {
                char ch = expr[i];
                if (ch == '"') inStr = !inStr;
                if (inStr) continue;
                if (ch == '(') depth++;
                else if (ch == ')')
                {
                    depth--;
                    if (depth == 0) { close1 = i; break; }
                }
            }

            if (close1 <= open1 || close1 >= expr.Length - 1) return false;
            string rest = expr.Substring(close1 + 1).Trim();
            if (!rest.StartsWith("(", StringComparison.Ordinal) || !rest.EndsWith(")", StringComparison.Ordinal))
            {
                return false;
            }

            lambdaExpr = expr.Substring(0, close1 + 1);
            callArgsStr = rest.Substring(1, rest.Length - 2);
            return true;
        }

        private static object?[,] EvalIf(
            List<string> args, IWorkbook wb, ISheet sheet, IFormulaEvaluator eval, Dictionary<string, object?[,]> env, int depth)
        {
            if (args.Count < 2) throw new DynamicArrayErrorException("#VALUE!");
            bool cond = ToBool(FirstScalar(EvalExpression(args[0], wb, sheet, eval, env, depth + 1)));
            if (cond) return EvalExpression(args[1], wb, sheet, eval, env, depth + 1);
            return args.Count >= 3 ? EvalExpression(args[2], wb, sheet, eval, env, depth + 1) : Scalar(false);
        }

        private static object?[,] EvalUnique(
            List<string> args, IWorkbook wb, ISheet sheet, IFormulaEvaluator eval, Dictionary<string, object?[,]> env)
        {
            if (args.Count < 1) throw new DynamicArrayErrorException("#VALUE!");
            var src = EvalExpression(args[0], wb, sheet, eval, env);
            bool byCol = args.Count >= 2 && !string.IsNullOrWhiteSpace(args[1]) && ToBool(FirstScalar(EvalExpression(args[1], wb, sheet, eval, env)));
            bool exactlyOnce = args.Count >= 3 && !string.IsNullOrWhiteSpace(args[2]) && ToBool(FirstScalar(EvalExpression(args[2], wb, sheet, eval, env)));

            int rows = src.GetLength(0);
            int cols = src.GetLength(1);

            if (!byCol)
            {
                var keys = new List<string>(rows);
                var counts = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
                for (int r = 0; r < rows; r++)
                {
                    var key = BuildRowKey(src, r, cols);
                    keys.Add(key);
                    counts[key] = counts.TryGetValue(key, out int cnt) ? cnt + 1 : 1;
                }

                var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                var keptRows = new List<int>();
                for (int r = 0; r < rows; r++)
                {
                    if (exactlyOnce && counts[keys[r]] != 1) continue;
                    if (seen.Add(keys[r])) keptRows.Add(r);
                }

                if (keptRows.Count == 0) throw new DynamicArrayErrorException("#CALC!");
                var result = new object?[keptRows.Count, cols];
                for (int i = 0; i < keptRows.Count; i++)
                    for (int c = 0; c < cols; c++)
                        result[i, c] = src[keptRows[i], c];
                return result;
            }
            else
            {
                var keys = new List<string>(cols);
                var counts = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
                for (int c = 0; c < cols; c++)
                {
                    var key = BuildColKey(src, c, rows);
                    keys.Add(key);
                    counts[key] = counts.TryGetValue(key, out int cnt) ? cnt + 1 : 1;
                }

                var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                var keptCols = new List<int>();
                for (int c = 0; c < cols; c++)
                {
                    if (exactlyOnce && counts[keys[c]] != 1) continue;
                    if (seen.Add(keys[c])) keptCols.Add(c);
                }

                if (keptCols.Count == 0) throw new DynamicArrayErrorException("#CALC!");
                var result = new object?[rows, keptCols.Count];
                for (int r = 0; r < rows; r++)
                    for (int j = 0; j < keptCols.Count; j++)
                        result[r, j] = src[r, keptCols[j]];
                return result;
            }
        }

        private static object?[,] EvalSort(
            List<string> args, IWorkbook wb, ISheet sheet, IFormulaEvaluator eval, Dictionary<string, object?[,]> env)
        {
            if (args.Count < 1) throw new DynamicArrayErrorException("#VALUE!");
            var src = EvalExpression(args[0], wb, sheet, eval, env);
            int sortIndex = args.Count >= 2 && !string.IsNullOrWhiteSpace(args[1])
                ? (int)ToDouble(FirstScalar(EvalExpression(args[1], wb, sheet, eval, env)))
                : 1;
            int sortOrder = args.Count >= 3 && !string.IsNullOrWhiteSpace(args[2])
                ? (int)ToDouble(FirstScalar(EvalExpression(args[2], wb, sheet, eval, env)))
                : 1;
            bool byCol = args.Count >= 4 && !string.IsNullOrWhiteSpace(args[3])
                && ToBool(FirstScalar(EvalExpression(args[3], wb, sheet, eval, env)));

            int rows = src.GetLength(0);
            int cols = src.GetLength(1);
            int dir = sortOrder < 0 ? -1 : 1;

            if (!byCol)
            {
                int colIdx = sortIndex - 1;
                if (colIdx < 0 || colIdx >= cols) throw new DynamicArrayErrorException("#VALUE!");

                var indices = Enumerable.Range(0, rows).ToList();
                indices.Sort((a, b) => dir * CompareValues(src[a, colIdx], src[b, colIdx]));

                var result = new object?[rows, cols];
                for (int i = 0; i < rows; i++)
                    for (int c = 0; c < cols; c++)
                        result[i, c] = src[indices[i], c];
                return result;
            }
            else
            {
                int rowIdx = sortIndex - 1;
                if (rowIdx < 0 || rowIdx >= rows) throw new DynamicArrayErrorException("#VALUE!");

                var indices = Enumerable.Range(0, cols).ToList();
                indices.Sort((a, b) => dir * CompareValues(src[rowIdx, a], src[rowIdx, b]));

                var result = new object?[rows, cols];
                for (int r = 0; r < rows; r++)
                    for (int j = 0; j < cols; j++)
                        result[r, j] = src[r, indices[j]];
                return result;
            }
        }

        private static object?[,] EvalFilter(
            List<string> args, IWorkbook wb, ISheet sheet, IFormulaEvaluator eval, Dictionary<string, object?[,]> env)
        {
            if (args.Count < 2) throw new DynamicArrayErrorException("#VALUE!");
            var src = EvalExpression(args[0], wb, sheet, eval, env);
            var include = EvalExpression(args[1], wb, sheet, eval, env);

            int rows = src.GetLength(0);
            int cols = src.GetLength(1);
            int incRows = include.GetLength(0);
            int incCols = include.GetLength(1);

            if (incRows == rows && incCols == 1)
            {
                var kept = new List<int>();
                for (int r = 0; r < rows; r++)
                {
                    if (ToBool(include[r, 0])) kept.Add(r);
                }

                if (kept.Count == 0)
                {
                    if (args.Count >= 3 && !string.IsNullOrWhiteSpace(args[2]))
                    {
                        return EvalExpression(args[2], wb, sheet, eval, env);
                    }
                    throw new DynamicArrayErrorException("#CALC!");
                }

                var result = new object?[kept.Count, cols];
                for (int i = 0; i < kept.Count; i++)
                    for (int c = 0; c < cols; c++)
                        result[i, c] = src[kept[i], c];
                return result;
            }
            else if (incCols == cols && incRows == 1)
            {
                var kept = new List<int>();
                for (int c = 0; c < cols; c++)
                {
                    if (ToBool(include[0, c])) kept.Add(c);
                }

                if (kept.Count == 0)
                {
                    if (args.Count >= 3 && !string.IsNullOrWhiteSpace(args[2]))
                    {
                        return EvalExpression(args[2], wb, sheet, eval, env);
                    }
                    throw new DynamicArrayErrorException("#CALC!");
                }

                var result = new object?[rows, kept.Count];
                for (int r = 0; r < rows; r++)
                    for (int j = 0; j < kept.Count; j++)
                        result[r, j] = src[r, kept[j]];
                return result;
            }

            throw new DynamicArrayErrorException("#VALUE!");
        }

        private static object?[,] EvalSequence(
            List<string> args, IWorkbook wb, ISheet sheet, IFormulaEvaluator eval, Dictionary<string, object?[,]> env)
        {
            if (args.Count < 1) throw new DynamicArrayErrorException("#VALUE!");
            int rows = (int)ToDouble(FirstScalar(EvalExpression(args[0], wb, sheet, eval, env)));
            int cols = args.Count >= 2 && !string.IsNullOrWhiteSpace(args[1])
                ? (int)ToDouble(FirstScalar(EvalExpression(args[1], wb, sheet, eval, env)))
                : 1;
            double start = args.Count >= 3 && !string.IsNullOrWhiteSpace(args[2])
                ? ToDouble(FirstScalar(EvalExpression(args[2], wb, sheet, eval, env)))
                : 1.0;
            double step = args.Count >= 4 && !string.IsNullOrWhiteSpace(args[3])
                ? ToDouble(FirstScalar(EvalExpression(args[3], wb, sheet, eval, env)))
                : 1.0;

            if (rows <= 0 || cols <= 0 || rows * cols > 100_000)
            {
                throw new DynamicArrayErrorException("#CALC!");
            }

            var result = new object?[rows, cols];
            double cur = start;
            for (int r = 0; r < rows; r++)
            {
                for (int c = 0; c < cols; c++)
                {
                    result[r, c] = cur;
                    cur += step;
                }
            }
            return result;
        }

        private static object?[,] EvalTextSplit(
            List<string> args, IWorkbook wb, ISheet sheet, IFormulaEvaluator eval, Dictionary<string, object?[,]> env)
        {
            if (args.Count < 2) throw new DynamicArrayErrorException("#VALUE!");
            string text = Convert.ToString(FirstScalar(EvalExpression(args[0], wb, sheet, eval, env)), CultureInfo.InvariantCulture) ?? string.Empty;
            string colDelim = string.IsNullOrWhiteSpace(args[1])
                ? string.Empty
                : Convert.ToString(FirstScalar(EvalExpression(args[1], wb, sheet, eval, env)), CultureInfo.InvariantCulture) ?? string.Empty;
            string rowDelim = args.Count >= 3 && !string.IsNullOrWhiteSpace(args[2])
                ? Convert.ToString(FirstScalar(EvalExpression(args[2], wb, sheet, eval, env)), CultureInfo.InvariantCulture) ?? string.Empty
                : string.Empty;
            bool ignoreEmpty = args.Count >= 4 && !string.IsNullOrWhiteSpace(args[3])
                && ToBool(FirstScalar(EvalExpression(args[3], wb, sheet, eval, env)));

            var splitOpts = ignoreEmpty ? StringSplitOptions.RemoveEmptyEntries : StringSplitOptions.None;
            string[] rowParts = string.IsNullOrEmpty(rowDelim)
                ? new[] { text }
                : text.Split(new[] { rowDelim }, splitOpts);

            var grid = new List<string[]>();
            int maxCols = 1;
            foreach (var rp in rowParts)
            {
                string[] cols = string.IsNullOrEmpty(colDelim)
                    ? new[] { rp }
                    : rp.Split(new[] { colDelim }, splitOpts);
                grid.Add(cols);
                if (cols.Length > maxCols) maxCols = cols.Length;
            }

            var result = new object?[grid.Count, maxCols];
            for (int r = 0; r < grid.Count; r++)
            {
                for (int c = 0; c < maxCols; c++)
                {
                    result[r, c] = c < grid[r].Length ? grid[r][c] : "#N/A";
                }
            }
            return result;
        }

        private static object?[,] EvalVStack(
            List<string> args, IWorkbook wb, ISheet sheet, IFormulaEvaluator eval, Dictionary<string, object?[,]> env)
        {
            if (args.Count < 1) throw new DynamicArrayErrorException("#VALUE!");
            var matrices = args.Select(a => EvalExpression(a, wb, sheet, eval, env)).ToList();
            int totalRows = matrices.Sum(m => m.GetLength(0));
            int maxCols = matrices.Max(m => m.GetLength(1));

            var result = new object?[totalRows, maxCols];
            int rowOffset = 0;
            foreach (var m in matrices)
            {
                int rCount = m.GetLength(0);
                int cCount = m.GetLength(1);
                for (int r = 0; r < rCount; r++)
                {
                    for (int c = 0; c < maxCols; c++)
                    {
                        result[rowOffset + r, c] = c < cCount ? m[r, c] : "#N/A";
                    }
                }
                rowOffset += rCount;
            }
            return result;
        }

        private static object?[,] EvalHStack(
            List<string> args, IWorkbook wb, ISheet sheet, IFormulaEvaluator eval, Dictionary<string, object?[,]> env)
        {
            if (args.Count < 1) throw new DynamicArrayErrorException("#VALUE!");
            var matrices = args.Select(a => EvalExpression(a, wb, sheet, eval, env)).ToList();
            int maxRows = matrices.Max(m => m.GetLength(0));
            int totalCols = matrices.Sum(m => m.GetLength(1));

            var result = new object?[maxRows, totalCols];
            int colOffset = 0;
            foreach (var m in matrices)
            {
                int rCount = m.GetLength(0);
                int cCount = m.GetLength(1);
                for (int r = 0; r < maxRows; r++)
                {
                    for (int c = 0; c < cCount; c++)
                    {
                        result[r, colOffset + c] = r < rCount ? m[r, c] : "#N/A";
                    }
                }
                colOffset += cCount;
            }
            return result;
        }

        private static object?[,] EvalLet(
            List<string> args, IWorkbook wb, ISheet sheet, IFormulaEvaluator eval, Dictionary<string, object?[,]> env)
        {
            if (args.Count < 3 || args.Count % 2 == 0)
            {
                throw new DynamicArrayErrorException("#VALUE!");
            }

            var childEnv = new Dictionary<string, object?[,]>(env, StringComparer.OrdinalIgnoreCase);
            for (int i = 0; i < args.Count - 1; i += 2)
            {
                string varName = args[i].Trim();
                var val = EvalExpression(args[i + 1], wb, sheet, eval, childEnv);
                childEnv[varName] = val;
            }

            return EvalExpression(args[args.Count - 1], wb, sheet, eval, childEnv);
        }

        private static object?[,] EvalXMatch(
            List<string> args, IWorkbook wb, ISheet sheet, IFormulaEvaluator eval, Dictionary<string, object?[,]> env)
        {
            if (args.Count < 2) throw new DynamicArrayErrorException("#VALUE!");
            var lookupVal = FirstScalar(EvalExpression(args[0], wb, sheet, eval, env));
            var arr = EvalExpression(args[1], wb, sheet, eval, env);
            int matchMode = args.Count >= 3 && !string.IsNullOrWhiteSpace(args[2])
                ? (int)ToDouble(FirstScalar(EvalExpression(args[2], wb, sheet, eval, env)))
                : 0;
            int searchMode = args.Count >= 4 && !string.IsNullOrWhiteSpace(args[3])
                ? (int)ToDouble(FirstScalar(EvalExpression(args[3], wb, sheet, eval, env)))
                : 1;

            var flat = new List<object?>();
            for (int r = 0; r < arr.GetLength(0); r++)
                for (int c = 0; c < arr.GetLength(1); c++)
                    flat.Add(arr[r, c]);

            if (matchMode == 0 || matchMode == 2)
            {
                int start = searchMode == -1 ? flat.Count - 1 : 0;
                int end = searchMode == -1 ? -1 : flat.Count;
                int step = searchMode == -1 ? -1 : 1;

                string? pattern = null;
                if (matchMode == 2)
                {
                    string raw = Convert.ToString(lookupVal, CultureInfo.InvariantCulture) ?? string.Empty;
                    pattern = "^" + Regex.Escape(raw).Replace("\\*", ".*").Replace("\\?", ".") + "$";
                }

                for (int i = start; i != end; i += step)
                {
                    if (matchMode == 2 && pattern != null)
                    {
                        string cand = Convert.ToString(flat[i], CultureInfo.InvariantCulture) ?? string.Empty;
                        if (Regex.IsMatch(cand, pattern, RegexOptions.IgnoreCase)) return Scalar((double)(i + 1));
                    }
                    else if (CompareValues(flat[i], lookupVal) == 0)
                    {
                        return Scalar((double)(i + 1));
                    }
                }
                throw new DynamicArrayErrorException("#N/A");
            }

            if (!TryToDouble(lookupVal, out double target)) throw new DynamicArrayErrorException("#N/A");
            int bestIdx = -1;
            double bestVal = matchMode == -1 ? double.NegativeInfinity : double.PositiveInfinity;
            for (int i = 0; i < flat.Count; i++)
            {
                if (!TryToDouble(flat[i], out double cur)) continue;
                if (Math.Abs(cur - target) < 1e-12) return Scalar((double)(i + 1));
                if (matchMode == -1 && cur < target && cur > bestVal) { bestVal = cur; bestIdx = i; }
                else if (matchMode == 1 && cur > target && cur < bestVal) { bestVal = cur; bestIdx = i; }
            }
            if (bestIdx < 0) throw new DynamicArrayErrorException("#N/A");
            return Scalar((double)(bestIdx + 1));
        }

        private static object?[,] EvalAggregate(
            List<string> args, IWorkbook wb, ISheet sheet, IFormulaEvaluator eval, Dictionary<string, object?[,]> env, string op)
        {
            var nums = new List<double>();
            int nonEmpty = 0;
            foreach (var a in args)
            {
                var m = EvalExpression(a, wb, sheet, eval, env);
                for (int r = 0; r < m.GetLength(0); r++)
                {
                    for (int c = 0; c < m.GetLength(1); c++)
                    {
                        var v = m[r, c];
                        if (v != null && !(v is string s && string.IsNullOrEmpty(s))) nonEmpty++;
                        if (TryToDouble(v, out double d)) nums.Add(d);
                    }
                }
            }

            return op switch
            {
                "SUM" => Scalar(nums.Sum()),
                "AVERAGE" => nums.Count > 0 ? Scalar(nums.Average()) : throw new DynamicArrayErrorException("#DIV/0!"),
                "COUNT" => Scalar((double)nums.Count),
                "COUNTA" => Scalar((double)nonEmpty),
                "MAX" => Scalar(nums.Count > 0 ? nums.Max() : 0.0),
                "MIN" => Scalar(nums.Count > 0 ? nums.Min() : 0.0),
                _ => throw new DynamicArrayErrorException("#NAME?")
            };
        }

        private static object?[,] ReadRange(Match match, IWorkbook workbook, ISheet currentSheet, IFormulaEvaluator evaluator)
        {
            string? quotedSheet = match.Groups[1].Success ? match.Groups[1].Value.Replace("''", "'") : null;
            string? plainSheet = match.Groups[2].Success ? match.Groups[2].Value : null;
            string? sheetName = quotedSheet ?? plainSheet;

            var targetSheet = string.IsNullOrEmpty(sheetName) ? currentSheet : workbook.GetSheet(sheetName);
            if (targetSheet == null) throw new DynamicArrayErrorException("#REF!");

            int c1 = CellReference.ConvertColStringToIndex(match.Groups[3].Value);
            int r1 = int.Parse(match.Groups[4].Value, CultureInfo.InvariantCulture) - 1;
            int c2 = match.Groups[5].Success ? CellReference.ConvertColStringToIndex(match.Groups[5].Value) : c1;
            int r2 = match.Groups[6].Success ? int.Parse(match.Groups[6].Value, CultureInfo.InvariantCulture) - 1 : r1;

            int minR = Math.Min(r1, r2), maxR = Math.Max(r1, r2);
            int minC = Math.Min(c1, c2), maxC = Math.Max(c1, c2);

            var result = new object?[maxR - minR + 1, maxC - minC + 1];
            for (int r = minR; r <= maxR; r++)
            {
                var row = targetSheet.GetRow(r);
                for (int c = minC; c <= maxC; c++)
                {
                    var cell = row?.GetCell(c);
                    result[r - minR, c - minC] = ReadCellValue(cell, evaluator);
                }
            }
            return result;
        }

        private static object? ReadCellValue(ICell? cell, IFormulaEvaluator evaluator)
        {
            if (cell == null) return null;
            switch (cell.CellType)
            {
                case CellType.Blank: return null;
                case CellType.Numeric: return cell.NumericCellValue;
                case CellType.String: return cell.StringCellValue;
                case CellType.Boolean: return cell.BooleanCellValue;
                case CellType.Formula:
                    try
                    {
                        var cv = evaluator.Evaluate(cell);
                        if (cv == null) return null;
                        return cv.CellType switch
                        {
                            CellType.Numeric => cv.NumberValue,
                            CellType.String => cv.StringValue,
                            CellType.Boolean => cv.BooleanValue,
                            _ => null
                        };
                    }
                    catch
                    {
                        return cell.CachedFormulaResultType switch
                        {
                            CellType.Numeric => cell.NumericCellValue,
                            CellType.String => cell.StringCellValue,
                            CellType.Boolean => cell.BooleanCellValue,
                            _ => null
                        };
                    }
                default: return null;
            }
        }

        private static object?[,] ApplyBinaryOperator(object?[,] left, string op, object?[,] right)
        {
            int rows = Math.Max(left.GetLength(0), right.GetLength(0));
            int cols = Math.Max(left.GetLength(1), right.GetLength(1));
            var result = new object?[rows, cols];

            for (int r = 0; r < rows; r++)
            {
                for (int c = 0; c < cols; c++)
                {
                    var lv = left[r % left.GetLength(0), c % left.GetLength(1)];
                    var rv = right[r % right.GetLength(0), c % right.GetLength(1)];
                    result[r, c] = EvalScalarBinary(lv, op, rv);
                }
            }
            return result;
        }

        private static object? EvalScalarBinary(object? lv, string op, object? rv)
        {
            switch (op)
            {
                case "=": return CompareValues(lv, rv) == 0;
                case "<>": return CompareValues(lv, rv) != 0;
                case ">": return CompareValues(lv, rv) > 0;
                case "<": return CompareValues(lv, rv) < 0;
                case ">=": return CompareValues(lv, rv) >= 0;
                case "<=": return CompareValues(lv, rv) <= 0;
                case "&":
                    return (Convert.ToString(lv, CultureInfo.InvariantCulture) ?? string.Empty) +
                           (Convert.ToString(rv, CultureInfo.InvariantCulture) ?? string.Empty);
                case "+": return ToDoubleOrBool(lv) + ToDoubleOrBool(rv);
                case "-": return ToDoubleOrBool(lv) - ToDoubleOrBool(rv);
                case "*": return ToDoubleOrBool(lv) * ToDoubleOrBool(rv);
                case "/":
                    double denom = ToDoubleOrBool(rv);
                    if (Math.Abs(denom) < 1e-15) throw new DynamicArrayErrorException("#DIV/0!");
                    return ToDoubleOrBool(lv) / denom;
                default:
                    throw new DynamicArrayErrorException("#VALUE!");
            }
        }

        private static bool TrySplitTopLevelBinary(string expr, out string left, out string op, out string right)
        {
            // Precedence from lowest to highest: comparisons -> & -> + - -> * /
            string[][] precedenceLevels =
            {
                new[] { "<>", ">=", "<=", "=", ">", "<" },
                new[] { "&" },
                new[] { "+", "-" },
                new[] { "*", "/" }
            };

            foreach (var ops in precedenceLevels)
            {
                int depth = 0;
                bool inQuotes = false;
                for (int i = expr.Length - 1; i >= 0; i--)
                {
                    char ch = expr[i];
                    if (ch == '"') { inQuotes = !inQuotes; continue; }
                    if (inQuotes) continue;
                    if (ch == ')') { depth++; continue; }
                    if (ch == '(') { depth--; continue; }
                    if (depth != 0) continue;

                    foreach (var candidate in ops)
                    {
                        int start = i - candidate.Length + 1;
                        if (start <= 0) continue;
                        if (string.Compare(expr, start, candidate, 0, candidate.Length, StringComparison.Ordinal) == 0)
                        {
                            // Avoid splitting 2-char operator in half (e.g. >= when checking =)
                            if (candidate.Length == 1 && (candidate == "=" || candidate == ">" || candidate == "<"))
                            {
                                char prev = expr[start - 1];
                                if (prev == '<' || prev == '>') continue;
                            }
                            // Avoid unary +/- right after another operator
                            if (candidate == "+" || candidate == "-")
                            {
                                string before = expr.Substring(0, start).TrimEnd();
                                if (before.Length == 0) continue;
                                char lastChar = before[before.Length - 1];
                                if (lastChar == '(' || lastChar == ',' || lastChar == '+' || lastChar == '-' ||
                                    lastChar == '*' || lastChar == '/' || lastChar == '=' || lastChar == '<' || lastChar == '>')
                                {
                                    continue;
                                }
                            }

                            left = expr.Substring(0, start).Trim();
                            op = candidate;
                            right = expr.Substring(start + candidate.Length).Trim();
                            if (left.Length > 0 && right.Length > 0) return true;
                        }
                    }
                }
            }

            left = op = right = string.Empty;
            return false;
        }

        private static List<string> SplitTopLevelArgs(string raw)
        {
            var args = new List<string>();
            if (string.IsNullOrWhiteSpace(raw)) return args;

            int depth = 0;
            bool inQuotes = false;
            int start = 0;
            for (int i = 0; i < raw.Length; i++)
            {
                char ch = raw[i];
                if (ch == '"') inQuotes = !inQuotes;
                else if (!inQuotes)
                {
                    if (ch == '(') depth++;
                    else if (ch == ')') depth--;
                    else if (ch == ',' && depth == 0)
                    {
                        args.Add(raw.Substring(start, i - start).Trim());
                        start = i + 1;
                    }
                }
            }
            args.Add(raw.Substring(start).Trim());
            return args;
        }

        private static string StripOuterParens(string expr)
        {
            while (expr.Length >= 2 && expr[0] == '(' && expr[expr.Length - 1] == ')')
            {
                int depth = 0;
                bool inQuotes = false;
                bool matchesEnd = true;
                for (int i = 0; i < expr.Length - 1; i++)
                {
                    char ch = expr[i];
                    if (ch == '"') inQuotes = !inQuotes;
                    else if (!inQuotes)
                    {
                        if (ch == '(') depth++;
                        else if (ch == ')') depth--;
                        if (depth == 0) { matchesEnd = false; break; }
                    }
                }
                if (!matchesEnd) break;
                expr = expr.Substring(1, expr.Length - 2).Trim();
            }
            return expr;
        }

        private static bool IsSingleQuotedLiteral(string expr)
        {
            for (int i = 1; i < expr.Length - 1; i++)
            {
                if (expr[i] == '"')
                {
                    if (i + 1 < expr.Length - 1 && expr[i + 1] == '"') { i++; continue; }
                    return false;
                }
            }
            return true;
        }

        private static object?[,] Scalar(object? value) => new object?[,] { { value } };

        private static object? FirstScalar(object?[,] matrix)
            => matrix.GetLength(0) > 0 && matrix.GetLength(1) > 0 ? matrix[0, 0] : null;

        private static string BuildRowKey(object?[,] m, int row, int cols)
        {
            var sb = new StringBuilder();
            for (int c = 0; c < cols; c++)
            {
                if (c > 0) sb.Append('\u001F');
                sb.Append(NormalizeKeyPart(m[row, c]));
            }
            return sb.ToString();
        }

        private static string BuildColKey(object?[,] m, int col, int rows)
        {
            var sb = new StringBuilder();
            for (int r = 0; r < rows; r++)
            {
                if (r > 0) sb.Append('\u001F');
                sb.Append(NormalizeKeyPart(m[r, col]));
            }
            return sb.ToString();
        }

        private static string NormalizeKeyPart(object? v)
        {
            if (v == null) return string.Empty;
            if (v is double d) return d.ToString("G15", CultureInfo.InvariantCulture);
            return Convert.ToString(v, CultureInfo.InvariantCulture) ?? string.Empty;
        }

        private static int CompareValues(object? a, object? b)
        {
            if (a == null && b == null) return 0;
            if (a == null) return 1; // Blanks sort last in Excel
            if (b == null) return -1;

            bool aNum = TryToDouble(a, out double da);
            bool bNum = TryToDouble(b, out double db);
            if (aNum && bNum)
            {
                if (Math.Abs(da - db) < 1e-12) return 0;
                return da.CompareTo(db);
            }

            string sa = Convert.ToString(a, CultureInfo.InvariantCulture) ?? string.Empty;
            string sb = Convert.ToString(b, CultureInfo.InvariantCulture) ?? string.Empty;
            return string.Compare(sa, sb, StringComparison.OrdinalIgnoreCase);
        }

        private static bool ToBool(object? v)
        {
            if (v == null) return false;
            if (v is bool b) return b;
            if (TryToDouble(v, out double d)) return Math.Abs(d) > 1e-12;
            if (v is string s) return string.Equals(s, "TRUE", StringComparison.OrdinalIgnoreCase);
            return false;
        }

        private static double ToDouble(object? v)
        {
            if (TryToDouble(v, out double d)) return d;
            throw new DynamicArrayErrorException("#VALUE!");
        }

        private static double ToDoubleOrBool(object? v)
        {
            if (v is bool b) return b ? 1.0 : 0.0;
            if (v == null) return 0.0;
            return ToDouble(v);
        }

        private static bool TryToDouble(object? v, out double d)
        {
            if (v is double dbl) { d = dbl; return true; }
            if (v is int i) { d = i; return true; }
            if (v is long l) { d = l; return true; }
            if (v is decimal dec) { d = (double)dec; return true; }
            if (v is string s && double.TryParse(s, NumberStyles.Any, CultureInfo.InvariantCulture, out d)) return true;
            d = 0;
            return false;
        }

        private sealed class DynamicArrayErrorException : Exception
        {
            public string ErrorCode { get; }
            public DynamicArrayErrorException(string errorCode) : base(errorCode) => ErrorCode = errorCode;
        }
    }
}
