using System;
using System.Globalization;
using NPOI.SS.Formula.UDF;
using NPOI.SS.UserModel;
using NPOI.SS.Util;

namespace Jxls.Npoi.Calculation
{
    /// <summary>
    /// Configuration options for <see cref="JxlsGoalSeek.Solve"/>.
    /// </summary>
    public sealed class GoalSeekOptions
    {
        /// <summary>Maximum number of solver iterations (default <c>100</c>).</summary>
        public int MaxIterations { get; set; } = 100;

        /// <summary>Convergence tolerance on <c>|achieved - target|</c> (default <c>1e-7</c>).</summary>
        public double Tolerance { get; set; } = 1e-7;

        /// <summary>Optional starting value for the changing cell. If null, uses the cell's current numeric value.</summary>
        public double? InitialGuess { get; set; }

        /// <summary>Optional lower bound for the changing cell value.</summary>
        public double? MinValue { get; set; }

        /// <summary>Optional upper bound for the changing cell value.</summary>
        public double? MaxValue { get; set; }

        /// <summary>When <c>true</c> (default), registers modern Excel polyfills (<c>XLOOKUP</c>, <c>XMATCH</c>, <c>IFS</c>, etc.).</summary>
        public bool RegisterModernPolyfills { get; set; } = true;

        /// <summary>When <c>false</c> (default), restores the changing cell's original value if the solver fails to converge.</summary>
        public bool UpdateWorkbookOnFailure { get; set; } = false;
    }

    /// <summary>
    /// Result returned by <see cref="JxlsGoalSeek.Solve"/>.
    /// </summary>
    public sealed class GoalSeekResult
    {
        public bool Converged { get; set; }
        public int Iterations { get; set; }
        public double SolutionValue { get; set; }
        public double AchievedTargetValue { get; set; }
        public double ResidualError { get; set; }
        public string? Message { get; set; }
    }

    /// <summary>
    /// Pure-managed Excel Goal Seek solver using a hybrid Secant + Brent's method to find the input value
    /// for <c>changingCellRef</c> that causes <c>targetCellRef</c> to evaluate to <c>targetValue</c>.
    /// </summary>
    public static class JxlsGoalSeek
    {
        /// <summary>
        /// Solves for the value of <paramref name="changingCellRef"/> that makes <paramref name="targetCellRef"/>
        /// equal to <paramref name="targetValue"/>.
        /// </summary>
        public static GoalSeekResult Solve(
            IWorkbook workbook,
            string targetCellRef,
            double targetValue,
            string changingCellRef,
            GoalSeekOptions? options = null)
        {
            if (workbook == null) throw new ArgumentNullException(nameof(workbook));
            if (string.IsNullOrWhiteSpace(targetCellRef)) throw new ArgumentException("Target cell reference is required.", nameof(targetCellRef));
            if (string.IsNullOrWhiteSpace(changingCellRef)) throw new ArgumentException("Changing cell reference is required.", nameof(changingCellRef));

            options ??= new GoalSeekOptions();
            if (options.MaxIterations <= 0) throw new ArgumentOutOfRangeException(nameof(options), "MaxIterations must be positive.");
            if (options.Tolerance <= 0) throw new ArgumentOutOfRangeException(nameof(options), "Tolerance must be positive.");

            var targetCell = ResolveCell(workbook, targetCellRef, createIfMissing: false);
            var changingCell = ResolveCell(workbook, changingCellRef, createIfMissing: true);

            if (targetCell == null)
            {
                return new GoalSeekResult
                {
                    Converged = false,
                    Message = $"Target cell '{targetCellRef}' was not found."
                };
            }

            if (options.RegisterModernPolyfills)
            {
                workbook.AddToolPack(new AggregatingUDFFinder(ModernExcelFunctions.CreateModernPolyfillFinder()));
            }

            var evaluator = workbook.GetCreationHelper().CreateFormulaEvaluator();
            var originalSnapshot = CellSnapshot.Capture(changingCell!);

            double x0 = options.InitialGuess ?? (changingCell!.CellType == CellType.Numeric ? changingCell.NumericCellValue : 0.0);
            x0 = Clamp(x0, options);

            double EvalResidual(double x, out double achieved)
            {
                changingCell!.SetCellValue(x);
                evaluator.ClearAllCachedResultValues();
                var cv = evaluator.Evaluate(targetCell);
                if (cv == null || cv.CellType != CellType.Numeric || double.IsNaN(cv.NumberValue) || double.IsInfinity(cv.NumberValue))
                {
                    achieved = double.NaN;
                    return double.NaN;
                }
                achieved = cv.NumberValue;
                return achieved - targetValue;
            }

            double bestX = x0;
            double bestAchieved = double.NaN;
            double bestAbsErr = double.PositiveInfinity;

            void RecordBest(double x, double f, double achieved)
            {
                double err = Math.Abs(f);
                if (!double.IsNaN(err) && err < bestAbsErr)
                {
                    bestAbsErr = err;
                    bestX = x;
                    bestAchieved = achieved;
                }
            }

            double f0 = EvalResidual(x0, out double ach0);
            RecordBest(x0, f0, ach0);
            if (!double.IsNaN(f0) && Math.Abs(f0) <= options.Tolerance)
            {
                evaluator.EvaluateFormulaCell(targetCell);
                return new GoalSeekResult
                {
                    Converged = true,
                    Iterations = 0,
                    SolutionValue = x0,
                    AchievedTargetValue = ach0,
                    ResidualError = Math.Abs(f0),
                    Message = "Initial guess already satisfies target."
                };
            }

            // Pick second point for Secant / bracket search
            double delta = Math.Abs(x0) > 1e-4 ? x0 * 0.001 : 1e-4;
            double x1 = Clamp(x0 + delta, options);
            if (Math.Abs(x1 - x0) < 1e-12) x1 = Clamp(x0 - delta, options);

            double f1 = EvalResidual(x1, out double ach1);
            RecordBest(x1, f1, ach1);
            if (!double.IsNaN(f1) && Math.Abs(f1) <= options.Tolerance)
            {
                evaluator.EvaluateFormulaCell(targetCell);
                return new GoalSeekResult
                {
                    Converged = true,
                    Iterations = 1,
                    SolutionValue = x1,
                    AchievedTargetValue = ach1,
                    ResidualError = Math.Abs(f1)
                };
            }

            // Track bracket [a, b] if opposite signs are found
            bool hasBracket = !double.IsNaN(f0) && !double.IsNaN(f1) && Math.Sign(f0) != Math.Sign(f1);
            double a = x0, fa = f0, b = x1, fb = f1;
            double c = a, fc = fa, d = b - a, e = d;

            int iter = 1;
            while (iter < options.MaxIterations)
            {
                iter++;
                double xNext;

                if (hasBracket)
                {
                    // Brent's method step
                    if (Math.Sign(fb) == Math.Sign(fc))
                    {
                        c = a; fc = fa;
                        d = b - a; e = d;
                    }
                    if (Math.Abs(fc) < Math.Abs(fb))
                    {
                        a = b; b = c; c = a;
                        fa = fb; fb = fc; fc = fa;
                    }

                    double tol1 = 2.0 * 2.220446049250313e-16 * Math.Abs(b) + 1e-15;
                    double xm = 0.5 * (c - b);
                    if (Math.Abs(xm) <= tol1 || Math.Abs(fb) <= options.Tolerance)
                    {
                        double finalRes = EvalResidual(b, out double finalAch);
                        evaluator.EvaluateFormulaCell(targetCell);
                        return new GoalSeekResult
                        {
                            Converged = Math.Abs(finalRes) <= options.Tolerance,
                            Iterations = iter,
                            SolutionValue = b,
                            AchievedTargetValue = finalAch,
                            ResidualError = Math.Abs(finalRes)
                        };
                    }

                    if (Math.Abs(e) >= tol1 && Math.Abs(fa) > Math.Abs(fb))
                    {
                        double s = fb / fa;
                        double p, q;
                        if (Math.Abs(a - c) < 1e-15)
                        {
                            p = 2.0 * xm * s;
                            q = 1.0 - s;
                        }
                        else
                        {
                            double q1 = fa / fc;
                            double r1 = fb / fc;
                            p = s * (2.0 * xm * q1 * (q1 - r1) - (b - a) * (r1 - 1.0));
                            q = (q1 - 1.0) * (r1 - 1.0) * (s - 1.0);
                        }
                        if (p > 0) q = -q;
                        p = Math.Abs(p);

                        if (2.0 * p < Math.Min(3.0 * xm * q - Math.Abs(tol1 * q), Math.Abs(e * q)))
                        {
                            e = d;
                            d = p / q;
                        }
                        else
                        {
                            d = xm;
                            e = d;
                        }
                    }
                    else
                    {
                        d = xm;
                        e = d;
                    }

                    a = b; fa = fb;
                    b = Math.Abs(d) > tol1 ? b + d : b + (xm > 0 ? tol1 : -tol1);
                    b = Clamp(b, options);
                    fb = EvalResidual(b, out double achB);
                    RecordBest(b, fb, achB);

                    if (!double.IsNaN(fb) && Math.Abs(fb) <= options.Tolerance)
                    {
                        evaluator.EvaluateFormulaCell(targetCell);
                        return new GoalSeekResult
                        {
                            Converged = true,
                            Iterations = iter,
                            SolutionValue = b,
                            AchievedTargetValue = achB,
                            ResidualError = Math.Abs(fb)
                        };
                    }
                }
                else
                {
                    // Secant step with damping & fallback
                    double denom = f1 - f0;
                    if (double.IsNaN(denom) || Math.Abs(denom) < 1e-15)
                    {
                        double step = Math.Max(1.0, Math.Abs(x1)) * 0.5 * (iter % 2 == 0 ? 1 : -1);
                        xNext = Clamp(x1 + step, options);
                    }
                    else
                    {
                        double rawStep = -f1 * (x1 - x0) / denom;
                        // Damp extreme jumps to avoid overflowing financial formulas (e.g. PMT/NPV with huge rates)
                        double maxStep = Math.Max(10.0, Math.Abs(x1) * 10.0 + 10.0);
                        if (Math.Abs(rawStep) > maxStep)
                        {
                            rawStep = Math.Sign(rawStep) * maxStep;
                        }
                        xNext = Clamp(x1 + rawStep, options);
                    }

                    double fNext = EvalResidual(xNext, out double achNext);
                    RecordBest(xNext, fNext, achNext);

                    if (!double.IsNaN(fNext) && Math.Abs(fNext) <= options.Tolerance)
                    {
                        evaluator.EvaluateFormulaCell(targetCell);
                        return new GoalSeekResult
                        {
                            Converged = true,
                            Iterations = iter,
                            SolutionValue = xNext,
                            AchievedTargetValue = achNext,
                            ResidualError = Math.Abs(fNext)
                        };
                    }

                    if (!double.IsNaN(f1) && !double.IsNaN(fNext) && Math.Sign(f1) != Math.Sign(fNext))
                    {
                        hasBracket = true;
                        a = x1; fa = f1;
                        b = xNext; fb = fNext;
                        c = a; fc = fa;
                        d = b - a; e = d;
                    }
                    else
                    {
                        x0 = x1; f0 = f1;
                        x1 = xNext; f1 = fNext;
                    }
                }
            }

            if (options.UpdateWorkbookOnFailure)
            {
                changingCell!.SetCellValue(bestX);
                evaluator.ClearAllCachedResultValues();
                evaluator.EvaluateFormulaCell(targetCell);
            }
            else
            {
                originalSnapshot.Restore(changingCell!);
                evaluator.ClearAllCachedResultValues();
                evaluator.EvaluateFormulaCell(targetCell);
            }

            return new GoalSeekResult
            {
                Converged = false,
                Iterations = iter,
                SolutionValue = bestX,
                AchievedTargetValue = bestAchieved,
                ResidualError = bestAbsErr,
                Message = $"Goal Seek did not converge within {options.MaxIterations} iterations (best residual: {bestAbsErr.ToString("G6", CultureInfo.InvariantCulture)})."
            };
        }

        private static double Clamp(double val, GoalSeekOptions options)
        {
            if (options.MinValue.HasValue && val < options.MinValue.Value) return options.MinValue.Value;
            if (options.MaxValue.HasValue && val > options.MaxValue.Value) return options.MaxValue.Value;
            return val;
        }

        internal static ICell? ResolveCell(IWorkbook workbook, string cellRefStr, bool createIfMissing)
        {
            var cr = new CellReference(cellRefStr);
            ISheet? sheet = string.IsNullOrEmpty(cr.SheetName)
                ? workbook.GetSheetAt(workbook.ActiveSheetIndex >= 0 && workbook.ActiveSheetIndex < workbook.NumberOfSheets ? workbook.ActiveSheetIndex : 0)
                : workbook.GetSheet(cr.SheetName);

            if (sheet == null) return null;

            var row = sheet.GetRow(cr.Row) ?? (createIfMissing ? sheet.CreateRow(cr.Row) : null);
            if (row == null) return null;

            return row.GetCell(cr.Col) ?? (createIfMissing ? row.CreateCell(cr.Col) : null);
        }

        internal readonly struct CellSnapshot
        {
            private readonly CellType _type;
            private readonly double _num;
            private readonly string? _str;
            private readonly bool _bool;
            private readonly string? _formula;
            private readonly byte _err;

            private CellSnapshot(CellType type, double num, string? str, bool b, string? formula, byte err)
            {
                _type = type; _num = num; _str = str; _bool = b; _formula = formula; _err = err;
            }

            public static CellSnapshot Capture(ICell cell)
            {
                return cell.CellType switch
                {
                    CellType.Numeric => new CellSnapshot(CellType.Numeric, cell.NumericCellValue, null, false, null, 0),
                    CellType.String => new CellSnapshot(CellType.String, 0, cell.StringCellValue, false, null, 0),
                    CellType.Boolean => new CellSnapshot(CellType.Boolean, 0, null, cell.BooleanCellValue, null, 0),
                    CellType.Formula => new CellSnapshot(CellType.Formula, 0, null, false, cell.CellFormula, 0),
                    CellType.Error => new CellSnapshot(CellType.Error, 0, null, false, null, cell.ErrorCellValue),
                    _ => new CellSnapshot(CellType.Blank, 0, null, false, null, 0)
                };
            }

            public void Restore(ICell cell)
            {
                switch (_type)
                {
                    case CellType.Numeric: cell.SetCellValue(_num); break;
                    case CellType.String: cell.SetCellValue(_str ?? string.Empty); break;
                    case CellType.Boolean: cell.SetCellValue(_bool); break;
                    case CellType.Formula: cell.SetCellFormula(_formula); break;
                    case CellType.Error: cell.SetCellErrorValue(_err); break;
                    default: cell.SetBlank(); break;
                }
            }
        }
    }
}
