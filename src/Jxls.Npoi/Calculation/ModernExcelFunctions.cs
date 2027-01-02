using System;
using System.Collections.Generic;
using System.Globalization;
using NPOI.SS.Formula;
using NPOI.SS.Formula.Eval;
using NPOI.SS.Formula.Functions;
using NPOI.SS.Formula.UDF;

namespace Jxls.Npoi.Calculation
{
    /// <summary>
    /// Pure-managed NPOI <see cref="FreeRefFunction"/> implementations for modern Excel functions
    /// (<c>IFNA</c>, <c>IFS</c>, <c>SWITCH</c>, <c>TEXTJOIN</c>, <c>XLOOKUP</c>, <c>MAXIFS</c>, <c>MINIFS</c>)
    /// plus a delegate-backed UDF adapter for custom C# functions.
    /// </summary>
    internal static class ModernExcelFunctions
    {
        public static UDFFinder CreateModernPolyfillFinder()
        {
            var names = new List<string>
            {
                "IFNA",
                "IFS",
                "SWITCH",
                "TEXTJOIN",
                "XLOOKUP",
                "XMATCH",
                "MAXIFS",
                "MINIFS"
            };
            var impls = new List<FreeRefFunction>
            {
                new IfNaFunction(),
                new IfsFunction(),
                new SwitchFunction(),
                new TextJoinFunction(),
                new XLookupFunction(),
                new XMatchFunction(),
                new MaxMinIfsFunction(isMax: true),
                new MaxMinIfsFunction(isMax: false)
            };

            var (extraNames, extraImpls) = FinancialAndStatFunctions.GetRegistrations();
            names.AddRange(extraNames);
            impls.AddRange(extraImpls);

            return new DefaultUDFFinder(names.ToArray(), impls.ToArray());
        }

        public static UDFFinder CreateCustomUdfFinder(IDictionary<string, Func<object?[], object?>> customFunctions)
        {
            var names = new List<string>(customFunctions.Count);
            var impls = new List<FreeRefFunction>(customFunctions.Count);
            foreach (var kv in customFunctions)
            {
                names.Add(kv.Key.Trim().ToUpperInvariant());
                impls.Add(new DelegateUdfFunction(kv.Value));
            }
            return new DefaultUDFFinder(names.ToArray(), impls.ToArray());
        }

        internal static ValueEval Deref(ValueEval eval, OperationEvaluationContext ec)
        {
            try
            {
                return OperandResolver.GetSingleValue(eval, ec.RowIndex, ec.ColumnIndex);
            }
            catch (EvaluationException ex)
            {
                return ex.GetErrorEval();
            }
        }

        internal static object? ToClrValue(ValueEval eval, OperationEvaluationContext ec)
        {
            var single = Deref(eval, ec);
            return single switch
            {
                NumberEval ne => ne.NumberValue,
                StringEval se => se.StringValue,
                BoolEval be => be.BooleanValue,
                BlankEval => null,
                MissingArgEval => null,
                ErrorEval => null,
                _ => OperandResolver.CoerceValueToString(single)
            };
        }

        internal static ValueEval ToValueEval(object? result)
        {
            if (result == null) return BlankEval.instance;
            return result switch
            {
                ValueEval ve => ve,
                bool b => BoolEval.ValueOf(b),
                string s => new StringEval(s),
                byte or sbyte or short or ushort or int or uint or long or ulong or float or double or decimal
                    => new NumberEval(Convert.ToDouble(result, CultureInfo.InvariantCulture)),
                DateTime dt => new NumberEval(NPOI.SS.UserModel.DateUtil.GetExcelDate(dt)),
                _ => new StringEval(Convert.ToString(result, CultureInfo.InvariantCulture) ?? string.Empty)
            };
        }

        private static bool ValuesEqual(ValueEval a, ValueEval b)
        {
            if (a is NumberEval na && b is NumberEval nb)
            {
                return Math.Abs(na.NumberValue - nb.NumberValue) < 1e-12;
            }
            if (a is BoolEval ba && b is BoolEval bb)
            {
                return ba.BooleanValue == bb.BooleanValue;
            }
            string sa = a is BlankEval ? string.Empty : OperandResolver.CoerceValueToString(a);
            string sb = b is BlankEval ? string.Empty : OperandResolver.CoerceValueToString(b);
            return string.Equals(sa, sb, StringComparison.OrdinalIgnoreCase);
        }

        private static bool MatchesCriteria(ValueEval cellVal, ValueEval criteriaVal)
        {
            string crit = criteriaVal is BlankEval ? string.Empty : OperandResolver.CoerceValueToString(criteriaVal);
            if (crit.StartsWith(">=", StringComparison.Ordinal) && TryParseDouble(crit.Substring(2), out double ge))
                return TryGetDouble(cellVal, out double v) && v >= ge;
            if (crit.StartsWith("<=", StringComparison.Ordinal) && TryParseDouble(crit.Substring(2), out double le))
                return TryGetDouble(cellVal, out double v) && v <= le;
            if (crit.StartsWith("<>", StringComparison.Ordinal))
            {
                string target = crit.Substring(2);
                string actual = cellVal is BlankEval ? string.Empty : OperandResolver.CoerceValueToString(cellVal);
                return !string.Equals(actual, target, StringComparison.OrdinalIgnoreCase);
            }
            if (crit.StartsWith(">", StringComparison.Ordinal) && TryParseDouble(crit.Substring(1), out double gt))
                return TryGetDouble(cellVal, out double v) && v > gt;
            if (crit.StartsWith("<", StringComparison.Ordinal) && TryParseDouble(crit.Substring(1), out double lt))
                return TryGetDouble(cellVal, out double v) && v < lt;
            if (crit.StartsWith("=", StringComparison.Ordinal))
            {
                string target = crit.Substring(1);
                string actual = cellVal is BlankEval ? string.Empty : OperandResolver.CoerceValueToString(cellVal);
                return string.Equals(actual, target, StringComparison.OrdinalIgnoreCase);
            }
            return ValuesEqual(cellVal, criteriaVal);
        }

        private static bool TryParseDouble(string text, out double value)
            => double.TryParse(text, NumberStyles.Any, CultureInfo.InvariantCulture, out value);

        private static bool TryGetDouble(ValueEval eval, out double value)
        {
            if (eval is NumberEval ne) { value = ne.NumberValue; return true; }
            if (eval is StringEval se && TryParseDouble(se.StringValue, out value)) return true;
            value = 0;
            return false;
        }

        private static List<ValueEval> Flatten(ValueEval arg, OperationEvaluationContext ec)
        {
            var list = new List<ValueEval>();
            if (arg is AreaEval area)
            {
                for (int r = 0; r < area.Height; r++)
                {
                    for (int c = 0; c < area.Width; c++)
                    {
                        list.Add(area.GetRelativeValue(r, c));
                    }
                }
            }
            else if (arg is RefEval rf)
            {
                list.Add(rf.GetInnerValueEval(rf.FirstSheetIndex));
            }
            else
            {
                list.Add(Deref(arg, ec));
            }
            return list;
        }

        private sealed class DelegateUdfFunction : FreeRefFunction
        {
            private readonly Func<object?[], object?> _impl;

            public DelegateUdfFunction(Func<object?[], object?> impl) => _impl = impl;

            public ValueEval Evaluate(ValueEval[] args, OperationEvaluationContext ec)
            {
                try
                {
                    var clrArgs = new object?[args.Length];
                    for (int i = 0; i < args.Length; i++)
                    {
                        if (args[i] is AreaEval area)
                        {
                            var vals = new List<object?>(area.Height * area.Width);
                            for (int r = 0; r < area.Height; r++)
                            {
                                for (int c = 0; c < area.Width; c++)
                                {
                                    vals.Add(ToClrValue(area.GetRelativeValue(r, c), ec));
                                }
                            }
                            clrArgs[i] = vals.ToArray();
                        }
                        else
                        {
                            clrArgs[i] = ToClrValue(args[i], ec);
                        }
                    }

                    return ToValueEval(_impl(clrArgs));
                }
                catch
                {
                    return ErrorEval.VALUE_INVALID;
                }
            }
        }

        private sealed class IfNaFunction : FreeRefFunction
        {
            public ValueEval Evaluate(ValueEval[] args, OperationEvaluationContext ec)
            {
                if (args.Length < 2) return ErrorEval.VALUE_INVALID;
                var val = Deref(args[0], ec);
                if (val == ErrorEval.NA)
                {
                    return Deref(args[1], ec);
                }
                return val;
            }
        }

        private sealed class IfsFunction : FreeRefFunction
        {
            public ValueEval Evaluate(ValueEval[] args, OperationEvaluationContext ec)
            {
                if (args.Length < 2 || args.Length % 2 != 0) return ErrorEval.VALUE_INVALID;
                for (int i = 0; i < args.Length; i += 2)
                {
                    var cond = Deref(args[i], ec);
                    if (cond is ErrorEval err) return err;
                    try
                    {
                        bool? b = OperandResolver.CoerceValueToBoolean(cond, false);
                        if (b == true)
                        {
                            return Deref(args[i + 1], ec);
                        }
                    }
                    catch (EvaluationException ex)
                    {
                        return ex.GetErrorEval();
                    }
                }
                return ErrorEval.NA;
            }
        }

        private sealed class SwitchFunction : FreeRefFunction
        {
            public ValueEval Evaluate(ValueEval[] args, OperationEvaluationContext ec)
            {
                if (args.Length < 3) return ErrorEval.VALUE_INVALID;
                var expr = Deref(args[0], ec);
                if (expr is ErrorEval err) return err;

                int pairsEnd = (args.Length % 2 == 0) ? args.Length - 1 : args.Length;
                for (int i = 1; i + 1 < pairsEnd; i += 2)
                {
                    var candidate = Deref(args[i], ec);
                    if (ValuesEqual(expr, candidate))
                    {
                        return Deref(args[i + 1], ec);
                    }
                }

                if (args.Length % 2 == 0)
                {
                    return Deref(args[args.Length - 1], ec);
                }
                return ErrorEval.NA;
            }
        }

        private sealed class TextJoinFunction : FreeRefFunction
        {
            public ValueEval Evaluate(ValueEval[] args, OperationEvaluationContext ec)
            {
                if (args.Length < 3) return ErrorEval.VALUE_INVALID;
                var delimEval = Deref(args[0], ec);
                if (delimEval is ErrorEval e0) return e0;
                string delimiter = delimEval is BlankEval ? string.Empty : OperandResolver.CoerceValueToString(delimEval);

                var ignoreEmptyEval = Deref(args[1], ec);
                if (ignoreEmptyEval is ErrorEval e1) return e1;
                bool ignoreEmpty;
                try
                {
                    ignoreEmpty = OperandResolver.CoerceValueToBoolean(ignoreEmptyEval, false) ?? false;
                }
                catch (EvaluationException ex)
                {
                    return ex.GetErrorEval();
                }

                var parts = new List<string>();
                for (int i = 2; i < args.Length; i++)
                {
                    foreach (var item in Flatten(args[i], ec))
                    {
                        if (item is ErrorEval err) return err;
                        string text = item is BlankEval ? string.Empty : OperandResolver.CoerceValueToString(item);
                        if (ignoreEmpty && string.IsNullOrEmpty(text)) continue;
                        parts.Add(text);
                    }
                }
                return new StringEval(string.Join(delimiter, parts));
            }
        }

        private sealed class XLookupFunction : FreeRefFunction
        {
            public ValueEval Evaluate(ValueEval[] args, OperationEvaluationContext ec)
            {
                if (args.Length < 3) return ErrorEval.VALUE_INVALID;
                var lookupVal = Deref(args[0], ec);
                if (lookupVal is ErrorEval e0) return e0;

                var lookupItems = Flatten(args[1], ec);
                var returnItems = Flatten(args[2], ec);
                int count = Math.Min(lookupItems.Count, returnItems.Count);

                int searchMode = 1;
                if (args.Length >= 6 && !(args[5] is MissingArgEval))
                {
                    if (TryGetDouble(Deref(args[5], ec), out double sm))
                    {
                        searchMode = (int)sm;
                    }
                }

                if (searchMode == -1)
                {
                    for (int i = count - 1; i >= 0; i--)
                    {
                        if (ValuesEqual(lookupItems[i], lookupVal))
                        {
                            return Deref(returnItems[i], ec);
                        }
                    }
                }
                else
                {
                    for (int i = 0; i < count; i++)
                    {
                        if (ValuesEqual(lookupItems[i], lookupVal))
                        {
                            return Deref(returnItems[i], ec);
                        }
                    }
                }

                if (args.Length >= 4 && !(args[3] is MissingArgEval))
                {
                    return Deref(args[3], ec);
                }
                return ErrorEval.NA;
            }
        }

        private sealed class XMatchFunction : FreeRefFunction
        {
            public ValueEval Evaluate(ValueEval[] args, OperationEvaluationContext ec)
            {
                if (args.Length < 2) return ErrorEval.VALUE_INVALID;
                var lookupVal = Deref(args[0], ec);
                if (lookupVal is ErrorEval e0) return e0;

                var lookupItems = Flatten(args[1], ec);
                int matchMode = 0;
                if (args.Length >= 3 && !(args[2] is MissingArgEval))
                {
                    if (TryGetDouble(Deref(args[2], ec), out double mm)) matchMode = (int)mm;
                }

                int searchMode = 1;
                if (args.Length >= 4 && !(args[3] is MissingArgEval))
                {
                    if (TryGetDouble(Deref(args[3], ec), out double sm)) searchMode = (int)sm;
                }

                if (matchMode == 0 || matchMode == 2)
                {
                    int start = searchMode == -1 ? lookupItems.Count - 1 : 0;
                    int end = searchMode == -1 ? -1 : lookupItems.Count;
                    int step = searchMode == -1 ? -1 : 1;

                    string? wildcardPattern = null;
                    if (matchMode == 2)
                    {
                        string raw = lookupVal is BlankEval ? string.Empty : OperandResolver.CoerceValueToString(lookupVal);
                        wildcardPattern = "^" + System.Text.RegularExpressions.Regex.Escape(raw)
                            .Replace("\\*", ".*")
                            .Replace("\\?", ".") + "$";
                    }

                    for (int i = start; i != end; i += step)
                    {
                        if (matchMode == 2 && wildcardPattern != null)
                        {
                            string candidate = lookupItems[i] is BlankEval ? string.Empty : OperandResolver.CoerceValueToString(lookupItems[i]);
                            if (System.Text.RegularExpressions.Regex.IsMatch(candidate, wildcardPattern, System.Text.RegularExpressions.RegexOptions.IgnoreCase))
                            {
                                return new NumberEval(i + 1);
                            }
                        }
                        else if (ValuesEqual(lookupItems[i], lookupVal))
                        {
                            return new NumberEval(i + 1);
                        }
                    }
                    return ErrorEval.NA;
                }

                // Approximate match: -1 (exact or next smaller), 1 (exact or next larger)
                if (!TryGetDouble(lookupVal, out double targetNum))
                {
                    return ErrorEval.NA;
                }

                int bestIdx = -1;
                double bestVal = matchMode == -1 ? double.NegativeInfinity : double.PositiveInfinity;
                for (int i = 0; i < lookupItems.Count; i++)
                {
                    if (!TryGetDouble(lookupItems[i], out double itemNum)) continue;
                    if (Math.Abs(itemNum - targetNum) < 1e-12)
                    {
                        return new NumberEval(i + 1);
                    }
                    if (matchMode == -1 && itemNum < targetNum && itemNum > bestVal)
                    {
                        bestVal = itemNum;
                        bestIdx = i;
                    }
                    else if (matchMode == 1 && itemNum > targetNum && itemNum < bestVal)
                    {
                        bestVal = itemNum;
                        bestIdx = i;
                    }
                }

                return bestIdx >= 0 ? new NumberEval(bestIdx + 1) : ErrorEval.NA;
            }
        }

        private sealed class MaxMinIfsFunction : FreeRefFunction
        {
            private readonly bool _isMax;

            public MaxMinIfsFunction(bool isMax) => _isMax = isMax;

            public ValueEval Evaluate(ValueEval[] args, OperationEvaluationContext ec)
            {
                if (args.Length < 3 || args.Length % 2 == 0) return ErrorEval.VALUE_INVALID;
                var targetVals = Flatten(args[0], ec);
                var criteriaPairs = new List<(List<ValueEval> range, ValueEval crit)>();
                for (int i = 1; i + 1 < args.Length; i += 2)
                {
                    criteriaPairs.Add((Flatten(args[i], ec), Deref(args[i + 1], ec)));
                }

                bool found = false;
                double best = _isMax ? double.NegativeInfinity : double.PositiveInfinity;

                for (int idx = 0; idx < targetVals.Count; idx++)
                {
                    bool match = true;
                    foreach (var pair in criteriaPairs)
                    {
                        if (idx >= pair.range.Count || !MatchesCriteria(pair.range[idx], pair.crit))
                        {
                            match = false;
                            break;
                        }
                    }
                    if (!match) continue;
                    if (!TryGetDouble(targetVals[idx], out double num)) continue;

                    if (!found || (_isMax ? num > best : num < best))
                    {
                        best = num;
                        found = true;
                    }
                }

                return new NumberEval(found ? best : 0.0);
            }
        }
    }
}
