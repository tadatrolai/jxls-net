using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text.RegularExpressions;
using NPOI.SS.Formula;
using NPOI.SS.Formula.Atp;
using NPOI.SS.Formula.Eval;
using NPOI.SS.Formula.Functions;

namespace Jxls.Npoi.Calculation
{
    /// <summary>
    /// Pure-managed NPOI <see cref="FreeRefFunction"/> implementations for Excel 365 Regex
    /// (<c>REGEXMATCH</c>, <c>REGEXEXTRACT</c>, <c>REGEXREPLACE</c>) and enterprise Financial / Statistical
    /// functions (<c>XIRR</c>, <c>XNPV</c>, <c>IRR</c>, <c>MIRR</c>, <c>PMT</c>, <c>IPMT</c>, <c>PPMT</c>,
    /// <c>RATE</c>, <c>NPER</c>, <c>FORECAST.LINEAR</c>, <c>PERCENTILE.INC</c>, <c>STDEV.S</c>, <c>CORREL</c>).
    /// </summary>
    internal static class FinancialAndStatFunctions
    {
        private static bool _atpRegistered;
        private static readonly object AtpLock = new();

        public static (string[] Names, FreeRefFunction[] Implementations) GetRegistrations()
        {
            var names = new[]
            {
                "REGEXMATCH",
                "REGEXEXTRACT",
                "REGEXREPLACE",
                "XIRR",
                "XNPV",
                "IRR",
                "MIRR",
                "PMT",
                "IPMT",
                "PPMT",
                "RATE",
                "NPER",
                "FORECAST.LINEAR",
                "PERCENTILE.INC",
                "STDEV.S",
                "CORREL"
            };
            var impls = new FreeRefFunction[]
            {
                new RegexMatchFunction(),
                new RegexExtractFunction(),
                new RegexReplaceFunction(),
                new XirrFunction(),
                new XnpvFunction(),
                new IrrFunction(),
                new MirrFunction(),
                new PmtFunction(),
                new IpmtFunction(),
                new PpmtFunction(),
                new RateFunction(),
                new NperFunction(),
                new ForecastLinearFunction(),
                new PercentileIncFunction(),
                new StdevSFunction(),
                new CorrelFunction()
            };

            EnsureAnalysisToolPakRegistered(names, impls);
            return (names, impls);
        }

        private static void EnsureAnalysisToolPakRegistered(string[] names, FreeRefFunction[] impls)
        {
            if (_atpRegistered) return;
            lock (AtpLock)
            {
                if (_atpRegistered) return;
                for (int i = 0; i < names.Length; i++)
                {
                    try
                    {
                        AnalysisToolPak.RegisterFunction(names[i], impls[i]);
                    }
                    catch
                    {
                        // Already implemented in NPOI's AnalysisToolPak; try core FunctionEval if unimplemented there
                        try
                        {
                            FunctionEval.RegisterFunction(names[i], new CoreFunctionAdapter(impls[i]));
                        }
                        catch
                        {
                            // Already implemented natively in NPOI FunctionEval
                        }
                    }
                }
                _atpRegistered = true;
            }
        }

        private sealed class CoreFunctionAdapter : Function
        {
            private readonly FreeRefFunction _inner;
            public CoreFunctionAdapter(FreeRefFunction inner) => _inner = inner;
            public ValueEval Evaluate(ValueEval[] args, int srcRowIndex, int srcColumnIndex)
            {
                var ec = new OperationEvaluationContext(null, null, srcRowIndex, srcColumnIndex, 0, null);
                return _inner.Evaluate(args, ec);
            }
        }

        private static bool TryAsDouble(ValueEval arg, OperationEvaluationContext ec, out double value)
        {
            var v = ModernExcelFunctions.Deref(arg, ec);
            if (v is NumberEval ne) { value = ne.NumberValue; return true; }
            if (v is BoolEval be) { value = be.BooleanValue ? 1.0 : 0.0; return true; }
            if (v is StringEval se && double.TryParse(se.StringValue, NumberStyles.Any, CultureInfo.InvariantCulture, out value))
                return true;
            value = 0;
            return false;
        }

        private static string AsString(ValueEval arg, OperationEvaluationContext ec)
        {
            var v = ModernExcelFunctions.Deref(arg, ec);
            return v is BlankEval ? string.Empty : OperandResolver.CoerceValueToString(v);
        }

        private static List<double> ExtractNumbers(ValueEval arg, OperationEvaluationContext ec)
        {
            var list = new List<double>();
            if (arg is TwoDEval area)
            {
                for (int r = 0; r < area.Height; r++)
                {
                    for (int c = 0; c < area.Width; c++)
                    {
                        var cell = area.GetValue(r, c);
                        if (cell is NumberEval ne) list.Add(ne.NumberValue);
                    }
                }
            }
            else if (TryAsDouble(arg, ec, out double single))
            {
                list.Add(single);
            }
            return list;
        }

        private sealed class RegexMatchFunction : FreeRefFunction
        {
            public ValueEval Evaluate(ValueEval[] args, OperationEvaluationContext ec)
            {
                if (args.Length < 2) return ErrorEval.VALUE_INVALID;
                string text = AsString(args[0], ec);
                string pattern = AsString(args[1], ec);
                var opts = RegexOptions.None;
                if (args.Length >= 3 && TryAsDouble(args[2], ec, out double cs) && Math.Abs(cs - 1.0) < 1e-9)
                    opts |= RegexOptions.IgnoreCase;
                try
                {
                    return BoolEval.ValueOf(Regex.IsMatch(text, pattern, opts, TimeSpan.FromSeconds(2)));
                }
                catch
                {
                    return ErrorEval.VALUE_INVALID;
                }
            }
        }

        private sealed class RegexExtractFunction : FreeRefFunction
        {
            public ValueEval Evaluate(ValueEval[] args, OperationEvaluationContext ec)
            {
                if (args.Length < 2) return ErrorEval.VALUE_INVALID;
                string text = AsString(args[0], ec);
                string pattern = AsString(args[1], ec);
                var opts = RegexOptions.None;
                if (args.Length >= 4 && TryAsDouble(args[3], ec, out double cs) && Math.Abs(cs - 1.0) < 1e-9)
                    opts |= RegexOptions.IgnoreCase;
                try
                {
                    var match = Regex.Match(text, pattern, opts, TimeSpan.FromSeconds(2));
                    if (!match.Success) return ErrorEval.NA;
                    return new StringEval(match.Groups.Count > 1 ? match.Groups[1].Value : match.Value);
                }
                catch
                {
                    return ErrorEval.VALUE_INVALID;
                }
            }
        }

        private sealed class RegexReplaceFunction : FreeRefFunction
        {
            public ValueEval Evaluate(ValueEval[] args, OperationEvaluationContext ec)
            {
                if (args.Length < 3) return ErrorEval.VALUE_INVALID;
                string text = AsString(args[0], ec);
                string pattern = AsString(args[1], ec);
                string replacement = AsString(args[2], ec);
                var opts = RegexOptions.None;
                if (args.Length >= 5 && TryAsDouble(args[4], ec, out double cs) && Math.Abs(cs - 1.0) < 1e-9)
                    opts |= RegexOptions.IgnoreCase;
                try
                {
                    return new StringEval(Regex.Replace(text, pattern, replacement, opts, TimeSpan.FromSeconds(2)));
                }
                catch
                {
                    return ErrorEval.VALUE_INVALID;
                }
            }
        }

        private sealed class XnpvFunction : FreeRefFunction
        {
            public ValueEval Evaluate(ValueEval[] args, OperationEvaluationContext ec)
            {
                if (args.Length < 3 || !TryAsDouble(args[0], ec, out double rate)) return ErrorEval.VALUE_INVALID;
                var values = ExtractNumbers(args[1], ec);
                var dates = ExtractNumbers(args[2], ec);
                if (values.Count == 0 || values.Count != dates.Count) return ErrorEval.NUM_ERROR;
                if (rate <= -1.0) return ErrorEval.NUM_ERROR;

                double d0 = dates[0];
                double npv = 0;
                for (int i = 0; i < values.Count; i++)
                {
                    double years = (dates[i] - d0) / 365.0;
                    npv += values[i] / Math.Pow(1.0 + rate, years);
                }
                return double.IsNaN(npv) || double.IsInfinity(npv) ? ErrorEval.NUM_ERROR : new NumberEval(npv);
            }
        }

        private sealed class XirrFunction : FreeRefFunction
        {
            public ValueEval Evaluate(ValueEval[] args, OperationEvaluationContext ec)
            {
                if (args.Length < 2) return ErrorEval.VALUE_INVALID;
                var values = ExtractNumbers(args[0], ec);
                var dates = ExtractNumbers(args[1], ec);
                if (values.Count < 2 || values.Count != dates.Count) return ErrorEval.NUM_ERROR;
                if (!values.Any(v => v < 0) || !values.Any(v => v > 0)) return ErrorEval.NUM_ERROR;

                double guess = 0.1;
                if (args.Length >= 3 && TryAsDouble(args[2], ec, out double g)) guess = g;

                double d0 = dates[0];
                double r = guess;
                for (int iter = 0; iter < 200; iter++)
                {
                    double f = 0, df = 0;
                    for (int i = 0; i < values.Count; i++)
                    {
                        double t = (dates[i] - d0) / 365.0;
                        double denom = Math.Pow(1.0 + r, t);
                        if (double.IsNaN(denom) || Math.Abs(denom) < 1e-18) break;
                        f += values[i] / denom;
                        df -= t * values[i] / (denom * (1.0 + r));
                    }
                    if (Math.Abs(f) < 1e-9) return new NumberEval(r);
                    if (Math.Abs(df) < 1e-15) break;
                    double next = r - (f / df);
                    if (next <= -0.999999) next = -0.99;
                    if (Math.Abs(next - r) < 1e-10) return new NumberEval(next);
                    r = next;
                }
                return ErrorEval.NUM_ERROR;
            }
        }

        private sealed class IrrFunction : FreeRefFunction
        {
            public ValueEval Evaluate(ValueEval[] args, OperationEvaluationContext ec)
            {
                if (args.Length < 1) return ErrorEval.VALUE_INVALID;
                var values = ExtractNumbers(args[0], ec);
                if (values.Count < 2 || !values.Any(v => v < 0) || !values.Any(v => v > 0)) return ErrorEval.NUM_ERROR;

                double r = args.Length >= 2 && TryAsDouble(args[1], ec, out double g) ? g : 0.1;
                for (int iter = 0; iter < 200; iter++)
                {
                    double f = 0, df = 0;
                    for (int i = 0; i < values.Count; i++)
                    {
                        double denom = Math.Pow(1.0 + r, i);
                        f += values[i] / denom;
                        if (i > 0) df -= i * values[i] / (denom * (1.0 + r));
                    }
                    if (Math.Abs(f) < 1e-9) return new NumberEval(r);
                    if (Math.Abs(df) < 1e-15) break;
                    double next = r - (f / df);
                    if (next <= -0.999999) next = -0.99;
                    if (Math.Abs(next - r) < 1e-10) return new NumberEval(next);
                    r = next;
                }
                return ErrorEval.NUM_ERROR;
            }
        }

        private sealed class MirrFunction : FreeRefFunction
        {
            public ValueEval Evaluate(ValueEval[] args, OperationEvaluationContext ec)
            {
                if (args.Length < 3) return ErrorEval.VALUE_INVALID;
                var values = ExtractNumbers(args[0], ec);
                if (!TryAsDouble(args[1], ec, out double financeRate) || !TryAsDouble(args[2], ec, out double reinvestRate))
                    return ErrorEval.VALUE_INVALID;
                int n = values.Count;
                if (n < 2) return ErrorEval.DIV_ZERO;

                double posFv = 0, negPv = 0;
                for (int i = 0; i < n; i++)
                {
                    if (values[i] >= 0) posFv += values[i] * Math.Pow(1.0 + reinvestRate, n - 1 - i);
                    else negPv += values[i] / Math.Pow(1.0 + financeRate, i);
                }
                if (Math.Abs(negPv) < 1e-15 || posFv <= 0) return ErrorEval.DIV_ZERO;
                double mirr = Math.Pow(-posFv / negPv, 1.0 / (n - 1)) - 1.0;
                return new NumberEval(mirr);
            }
        }

        internal static double ComputePmt(double rate, double nper, double pv, double fv, int type)
        {
            if (Math.Abs(rate) < 1e-12) return -(pv + fv) / nper;
            double pvif = Math.Pow(1.0 + rate, nper);
            double pmt = rate / (pvif - 1.0) * -(pv * pvif + fv);
            if (type == 1) pmt /= (1.0 + rate);
            return pmt;
        }

        private sealed class PmtFunction : FreeRefFunction
        {
            public ValueEval Evaluate(ValueEval[] args, OperationEvaluationContext ec)
            {
                if (args.Length < 3) return ErrorEval.VALUE_INVALID;
                if (!TryAsDouble(args[0], ec, out double rate) ||
                    !TryAsDouble(args[1], ec, out double nper) ||
                    !TryAsDouble(args[2], ec, out double pv))
                    return ErrorEval.VALUE_INVALID;
                double fv = args.Length >= 4 && TryAsDouble(args[3], ec, out double f) ? f : 0.0;
                int type = args.Length >= 5 && TryAsDouble(args[4], ec, out double t) && Math.Abs(t) > 0.5 ? 1 : 0;
                return new NumberEval(ComputePmt(rate, nper, pv, fv, type));
            }
        }

        private sealed class IpmtFunction : FreeRefFunction
        {
            public ValueEval Evaluate(ValueEval[] args, OperationEvaluationContext ec)
            {
                if (args.Length < 4) return ErrorEval.VALUE_INVALID;
                if (!TryAsDouble(args[0], ec, out double rate) ||
                    !TryAsDouble(args[1], ec, out double per) ||
                    !TryAsDouble(args[2], ec, out double nper) ||
                    !TryAsDouble(args[3], ec, out double pv))
                    return ErrorEval.VALUE_INVALID;
                double fv = args.Length >= 5 && TryAsDouble(args[4], ec, out double f) ? f : 0.0;
                int type = args.Length >= 6 && TryAsDouble(args[5], ec, out double t) && Math.Abs(t) > 0.5 ? 1 : 0;
                if (per < 1 || per > nper) return ErrorEval.NUM_ERROR;
                if (type == 1 && Math.Abs(per - 1.0) < 1e-9) return new NumberEval(0.0);

                double pmt = ComputePmt(rate, nper, pv, fv, type);
                double p = type == 1 ? per - 2 : per - 1;
                double fvPrev = -(pv * Math.Pow(1.0 + rate, p) + pmt * (1.0 + rate * type) * (Math.Pow(1.0 + rate, p) - 1.0) / (Math.Abs(rate) < 1e-12 ? 1.0 : rate));
                double ipmt = Math.Abs(rate) < 1e-12 ? 0.0 : fvPrev * rate;
                return new NumberEval(type == 1 ? ipmt / (1.0 + rate) : ipmt);
            }
        }

        private sealed class PpmtFunction : FreeRefFunction
        {
            public ValueEval Evaluate(ValueEval[] args, OperationEvaluationContext ec)
            {
                if (args.Length < 4) return ErrorEval.VALUE_INVALID;
                var ipmtVal = new IpmtFunction().Evaluate(args, ec);
                if (ipmtVal is ErrorEval) return ipmtVal;
                TryAsDouble(args[0], ec, out double rate);
                TryAsDouble(args[2], ec, out double nper);
                TryAsDouble(args[3], ec, out double pv);
                double fv = args.Length >= 5 && TryAsDouble(args[4], ec, out double f) ? f : 0.0;
                int type = args.Length >= 6 && TryAsDouble(args[5], ec, out double t) && Math.Abs(t) > 0.5 ? 1 : 0;
                double pmt = ComputePmt(rate, nper, pv, fv, type);
                return new NumberEval(pmt - ((NumberEval)ipmtVal).NumberValue);
            }
        }

        private sealed class RateFunction : FreeRefFunction
        {
            public ValueEval Evaluate(ValueEval[] args, OperationEvaluationContext ec)
            {
                if (args.Length < 3) return ErrorEval.VALUE_INVALID;
                if (!TryAsDouble(args[0], ec, out double nper) ||
                    !TryAsDouble(args[1], ec, out double pmt) ||
                    !TryAsDouble(args[2], ec, out double pv))
                    return ErrorEval.VALUE_INVALID;
                double fv = args.Length >= 4 && TryAsDouble(args[3], ec, out double f) ? f : 0.0;
                int type = args.Length >= 5 && TryAsDouble(args[4], ec, out double t) && Math.Abs(t) > 0.5 ? 1 : 0;
                double r = args.Length >= 6 && TryAsDouble(args[5], ec, out double g) ? g : 0.1;

                for (int iter = 0; iter < 200; iter++)
                {
                    double y;
                    if (Math.Abs(r) < 1e-10)
                    {
                        y = pv + pmt * nper + fv;
                    }
                    else
                    {
                        double f1 = Math.Pow(1.0 + r, nper);
                        y = pv * f1 + pmt * (1.0 + r * type) * (f1 - 1.0) / r + fv;
                    }
                    if (Math.Abs(y) < 1e-9) return new NumberEval(r);
                    double eps = 1e-7;
                    double r2 = r + eps;
                    double f2 = Math.Pow(1.0 + r2, nper);
                    double y2 = pv * f2 + pmt * (1.0 + r2 * type) * (f2 - 1.0) / r2 + fv;
                    double dy = (y2 - y) / eps;
                    if (Math.Abs(dy) < 1e-15) break;
                    double next = r - (y / dy);
                    if (Math.Abs(next - r) < 1e-10) return new NumberEval(next);
                    r = next;
                }
                return ErrorEval.NUM_ERROR;
            }
        }

        private sealed class NperFunction : FreeRefFunction
        {
            public ValueEval Evaluate(ValueEval[] args, OperationEvaluationContext ec)
            {
                if (args.Length < 3) return ErrorEval.VALUE_INVALID;
                if (!TryAsDouble(args[0], ec, out double rate) ||
                    !TryAsDouble(args[1], ec, out double pmt) ||
                    !TryAsDouble(args[2], ec, out double pv))
                    return ErrorEval.VALUE_INVALID;
                double fv = args.Length >= 4 && TryAsDouble(args[3], ec, out double f) ? f : 0.0;
                int type = args.Length >= 5 && TryAsDouble(args[4], ec, out double t) && Math.Abs(t) > 0.5 ? 1 : 0;

                if (Math.Abs(rate) < 1e-12)
                {
                    if (Math.Abs(pmt) < 1e-15) return ErrorEval.DIV_ZERO;
                    return new NumberEval(-(pv + fv) / pmt);
                }
                double z = pmt * (1.0 + rate * type) / rate;
                double num = z - fv;
                double den = pv + z;
                if (num / den <= 0) return ErrorEval.NUM_ERROR;
                return new NumberEval(Math.Log(num / den) / Math.Log(1.0 + rate));
            }
        }

        private sealed class ForecastLinearFunction : FreeRefFunction
        {
            public ValueEval Evaluate(ValueEval[] args, OperationEvaluationContext ec)
            {
                if (args.Length < 3 || !TryAsDouble(args[0], ec, out double x)) return ErrorEval.VALUE_INVALID;
                var ys = ExtractNumbers(args[1], ec);
                var xs = ExtractNumbers(args[2], ec);
                int n = Math.Min(xs.Count, ys.Count);
                if (n < 2) return ErrorEval.NA;

                double meanX = xs.Take(n).Average();
                double meanY = ys.Take(n).Average();
                double num = 0, den = 0;
                for (int i = 0; i < n; i++)
                {
                    num += (xs[i] - meanX) * (ys[i] - meanY);
                    den += (xs[i] - meanX) * (xs[i] - meanX);
                }
                if (Math.Abs(den) < 1e-15) return ErrorEval.DIV_ZERO;
                double slope = num / den;
                double intercept = meanY - (slope * meanX);
                return new NumberEval(intercept + (slope * x));
            }
        }

        private sealed class PercentileIncFunction : FreeRefFunction
        {
            public ValueEval Evaluate(ValueEval[] args, OperationEvaluationContext ec)
            {
                if (args.Length < 2 || !TryAsDouble(args[1], ec, out double k)) return ErrorEval.VALUE_INVALID;
                if (k < 0.0 || k > 1.0) return ErrorEval.NUM_ERROR;
                var nums = ExtractNumbers(args[0], ec);
                if (nums.Count == 0) return ErrorEval.NUM_ERROR;
                nums.Sort();
                double idx = k * (nums.Count - 1);
                int lo = (int)Math.Floor(idx);
                int hi = (int)Math.Ceiling(idx);
                double frac = idx - lo;
                return new NumberEval(nums[lo] + frac * (nums[hi] - nums[lo]));
            }
        }

        private sealed class StdevSFunction : FreeRefFunction
        {
            public ValueEval Evaluate(ValueEval[] args, OperationEvaluationContext ec)
            {
                var nums = new List<double>();
                foreach (var a in args) nums.AddRange(ExtractNumbers(a, ec));
                if (nums.Count < 2) return ErrorEval.DIV_ZERO;
                double mean = nums.Average();
                double sumSq = nums.Sum(v => (v - mean) * (v - mean));
                return new NumberEval(Math.Sqrt(sumSq / (nums.Count - 1)));
            }
        }

        private sealed class CorrelFunction : FreeRefFunction
        {
            public ValueEval Evaluate(ValueEval[] args, OperationEvaluationContext ec)
            {
                if (args.Length < 2) return ErrorEval.VALUE_INVALID;
                var xs = ExtractNumbers(args[0], ec);
                var ys = ExtractNumbers(args[1], ec);
                int n = Math.Min(xs.Count, ys.Count);
                if (n < 2) return ErrorEval.DIV_ZERO;
                double mx = xs.Take(n).Average();
                double my = ys.Take(n).Average();
                double num = 0, dx = 0, dy = 0;
                for (int i = 0; i < n; i++)
                {
                    num += (xs[i] - mx) * (ys[i] - my);
                    dx += (xs[i] - mx) * (xs[i] - mx);
                    dy += (ys[i] - my) * (ys[i] - my);
                }
                double den = Math.Sqrt(dx * dy);
                if (den < 1e-15) return ErrorEval.DIV_ZERO;
                return new NumberEval(num / den);
            }
        }
    }
}
