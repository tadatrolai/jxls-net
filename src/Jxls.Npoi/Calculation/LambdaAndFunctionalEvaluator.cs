using System;
using System.Collections.Generic;
using System.Globalization;

namespace Jxls.Npoi.Calculation
{
    /// <summary>
    /// Represents an Excel 365 <c>LAMBDA(p1, p2, ..., body)</c> closure that can be stored in <c>LET</c>
    /// variables or passed into <c>MAP</c>, <c>REDUCE</c>, <c>SCAN</c>, <c>BYROW</c>, <c>BYCOL</c>, and <c>MAKEARRAY</c>.
    /// </summary>
    internal sealed class LambdaClosure
    {
        public List<string> Parameters { get; }
        public string BodyExpression { get; }
        public Dictionary<string, object?[,]> CapturedEnv { get; }

        public LambdaClosure(List<string> parameters, string bodyExpression, Dictionary<string, object?[,]> capturedEnv)
        {
            Parameters = parameters;
            BodyExpression = bodyExpression;
            CapturedEnv = new Dictionary<string, object?[,]>(capturedEnv, StringComparer.OrdinalIgnoreCase);
        }
    }

    /// <summary>
    /// Evaluator for Excel 365 <c>LAMBDA</c> and higher-order functional array functions
    /// (<c>MAP</c>, <c>REDUCE</c>, <c>SCAN</c>, <c>BYROW</c>, <c>BYCOL</c>, <c>MAKEARRAY</c>)
    /// with recursion depth protection (<see cref="MaxRecursionDepth"/>).
    /// </summary>
    internal static class LambdaAndFunctionalEvaluator
    {
        public const int MaxRecursionDepth = 64;

        public delegate object?[,] EvalCallback(string expr, Dictionary<string, object?[,]> env, int depth);

        public static LambdaClosure ParseLambda(List<string> rawArgs, Dictionary<string, object?[,]> env)
        {
            if (rawArgs.Count < 1)
            {
                throw new InvalidOperationException("#VALUE!");
            }

            var parameters = new List<string>(Math.Max(0, rawArgs.Count - 1));
            for (int i = 0; i < rawArgs.Count - 1; i++)
            {
                string p = rawArgs[i].Trim();
                if (string.IsNullOrEmpty(p))
                {
                    throw new InvalidOperationException("#VALUE!");
                }
                parameters.Add(p);
            }

            string body = rawArgs[rawArgs.Count - 1].Trim();
            return new LambdaClosure(parameters, body, env);
        }

        public static object?[,] InvokeLambda(
            LambdaClosure closure,
            List<object?[,]> argValues,
            Dictionary<string, object?[,]> callerEnv,
            EvalCallback eval,
            int depth)
        {
            if (depth > MaxRecursionDepth)
            {
                throw new RecursionLimitException();
            }

            if (argValues.Count != closure.Parameters.Count)
            {
                throw new InvalidOperationException("#VALUE!");
            }

            // Merge captured env with caller env (so recursive LET bindings remain visible) then bind params
            var localEnv = new Dictionary<string, object?[,]>(closure.CapturedEnv, StringComparer.OrdinalIgnoreCase);
            foreach (var kv in callerEnv)
            {
                if (!localEnv.ContainsKey(kv.Key))
                {
                    localEnv[kv.Key] = kv.Value;
                }
            }
            for (int i = 0; i < closure.Parameters.Count; i++)
            {
                localEnv[closure.Parameters[i]] = argValues[i];
            }

            return eval(closure.BodyExpression, localEnv, depth + 1);
        }

        public static object?[,] EvalMap(
            List<string> rawArgs,
            Dictionary<string, object?[,]> env,
            EvalCallback eval,
            int depth)
        {
            if (rawArgs.Count < 2) throw new InvalidOperationException("#VALUE!");
            var lambda = ResolveLambdaArg(rawArgs[rawArgs.Count - 1], env, eval, depth);
            int arrayCount = rawArgs.Count - 1;
            if (lambda.Parameters.Count != arrayCount) throw new InvalidOperationException("#VALUE!");

            var arrays = new List<object?[,]>(arrayCount);
            int maxRows = 0, maxCols = 0;
            for (int i = 0; i < arrayCount; i++)
            {
                var mat = eval(rawArgs[i], env, depth + 1);
                arrays.Add(mat);
                if (mat.GetLength(0) > maxRows) maxRows = mat.GetLength(0);
                if (mat.GetLength(1) > maxCols) maxCols = mat.GetLength(1);
            }

            var result = new object?[maxRows, maxCols];
            for (int r = 0; r < maxRows; r++)
            {
                for (int c = 0; c < maxCols; c++)
                {
                    var callArgs = new List<object?[,]>(arrayCount);
                    for (int i = 0; i < arrayCount; i++)
                    {
                        var mat = arrays[i];
                        int rr = Math.Min(r, mat.GetLength(0) - 1);
                        int cc = Math.Min(c, mat.GetLength(1) - 1);
                        callArgs.Add(new object?[,] { { mat[rr, cc] } });
                    }
                    var itemRes = InvokeLambda(lambda, callArgs, env, eval, depth + 1);
                    result[r, c] = itemRes.GetLength(0) > 0 && itemRes.GetLength(1) > 0 ? itemRes[0, 0] : null;
                }
            }

            return result;
        }

        public static object?[,] EvalReduce(
            List<string> rawArgs,
            Dictionary<string, object?[,]> env,
            EvalCallback eval,
            int depth)
        {
            if (rawArgs.Count != 3) throw new InvalidOperationException("#VALUE!");
            var acc = string.IsNullOrWhiteSpace(rawArgs[0]) ? new object?[,] { { null } } : eval(rawArgs[0], env, depth + 1);
            var arr = eval(rawArgs[1], env, depth + 1);
            var lambda = ResolveLambdaArg(rawArgs[2], env, eval, depth);
            if (lambda.Parameters.Count != 2) throw new InvalidOperationException("#VALUE!");

            int rows = arr.GetLength(0);
            int cols = arr.GetLength(1);
            for (int r = 0; r < rows; r++)
            {
                for (int c = 0; c < cols; c++)
                {
                    var item = new object?[,] { { arr[r, c] } };
                    acc = InvokeLambda(lambda, new List<object?[,]> { acc, item }, env, eval, depth + 1);
                }
            }
            return acc;
        }

        public static object?[,] EvalScan(
            List<string> rawArgs,
            Dictionary<string, object?[,]> env,
            EvalCallback eval,
            int depth)
        {
            if (rawArgs.Count != 3) throw new InvalidOperationException("#VALUE!");
            var acc = string.IsNullOrWhiteSpace(rawArgs[0]) ? new object?[,] { { null } } : eval(rawArgs[0], env, depth + 1);
            var arr = eval(rawArgs[1], env, depth + 1);
            var lambda = ResolveLambdaArg(rawArgs[2], env, eval, depth);
            if (lambda.Parameters.Count != 2) throw new InvalidOperationException("#VALUE!");

            int rows = arr.GetLength(0);
            int cols = arr.GetLength(1);
            var result = new object?[rows, cols];
            for (int r = 0; r < rows; r++)
            {
                for (int c = 0; c < cols; c++)
                {
                    var item = new object?[,] { { arr[r, c] } };
                    acc = InvokeLambda(lambda, new List<object?[,]> { acc, item }, env, eval, depth + 1);
                    result[r, c] = acc.GetLength(0) > 0 && acc.GetLength(1) > 0 ? acc[0, 0] : null;
                }
            }
            return result;
        }

        public static object?[,] EvalByRow(
            List<string> rawArgs,
            Dictionary<string, object?[,]> env,
            EvalCallback eval,
            int depth)
        {
            if (rawArgs.Count != 2) throw new InvalidOperationException("#VALUE!");
            var arr = eval(rawArgs[0], env, depth + 1);
            var lambda = ResolveLambdaArg(rawArgs[1], env, eval, depth);
            if (lambda.Parameters.Count != 1) throw new InvalidOperationException("#VALUE!");

            int rows = arr.GetLength(0);
            int cols = arr.GetLength(1);
            var result = new object?[rows, 1];
            for (int r = 0; r < rows; r++)
            {
                var rowMat = new object?[1, cols];
                for (int c = 0; c < cols; c++) rowMat[0, c] = arr[r, c];
                var res = InvokeLambda(lambda, new List<object?[,]> { rowMat }, env, eval, depth + 1);
                result[r, 0] = res.GetLength(0) > 0 && res.GetLength(1) > 0 ? res[0, 0] : null;
            }
            return result;
        }

        public static object?[,] EvalByCol(
            List<string> rawArgs,
            Dictionary<string, object?[,]> env,
            EvalCallback eval,
            int depth)
        {
            if (rawArgs.Count != 2) throw new InvalidOperationException("#VALUE!");
            var arr = eval(rawArgs[0], env, depth + 1);
            var lambda = ResolveLambdaArg(rawArgs[1], env, eval, depth);
            if (lambda.Parameters.Count != 1) throw new InvalidOperationException("#VALUE!");

            int rows = arr.GetLength(0);
            int cols = arr.GetLength(1);
            var result = new object?[1, cols];
            for (int c = 0; c < cols; c++)
            {
                var colMat = new object?[rows, 1];
                for (int r = 0; r < rows; r++) colMat[r, 0] = arr[r, c];
                var res = InvokeLambda(lambda, new List<object?[,]> { colMat }, env, eval, depth + 1);
                result[0, c] = res.GetLength(0) > 0 && res.GetLength(1) > 0 ? res[0, 0] : null;
            }
            return result;
        }

        public static object?[,] EvalMakeArray(
            List<string> rawArgs,
            Dictionary<string, object?[,]> env,
            EvalCallback eval,
            int depth)
        {
            if (rawArgs.Count != 3) throw new InvalidOperationException("#VALUE!");
            var rowsMat = eval(rawArgs[0], env, depth + 1);
            var colsMat = eval(rawArgs[1], env, depth + 1);
            var lambda = ResolveLambdaArg(rawArgs[2], env, eval, depth);
            if (lambda.Parameters.Count != 2) throw new InvalidOperationException("#VALUE!");

            int rows = Convert.ToInt32(rowsMat[0, 0], CultureInfo.InvariantCulture);
            int cols = Convert.ToInt32(colsMat[0, 0], CultureInfo.InvariantCulture);
            if (rows <= 0 || cols <= 0 || rows * cols > 100_000) throw new InvalidOperationException("#VALUE!");

            var result = new object?[rows, cols];
            for (int r = 0; r < rows; r++)
            {
                for (int c = 0; c < cols; c++)
                {
                    var res = InvokeLambda(
                        lambda,
                        new List<object?[,]> { new object?[,] { { (double)(r + 1) } }, new object?[,] { { (double)(c + 1) } } },
                        env,
                        eval,
                        depth + 1);
                    result[r, c] = res.GetLength(0) > 0 && res.GetLength(1) > 0 ? res[0, 0] : null;
                }
            }
            return result;
        }

        private static LambdaClosure ResolveLambdaArg(
            string rawArg,
            Dictionary<string, object?[,]> env,
            EvalCallback eval,
            int depth)
        {
            var evaluated = eval(rawArg, env, depth + 1);
            if (evaluated.GetLength(0) == 1 && evaluated.GetLength(1) == 1 && evaluated[0, 0] is LambdaClosure lc)
            {
                return lc;
            }
            throw new InvalidOperationException("#VALUE!");
        }

        internal sealed class RecursionLimitException : Exception
        {
        }
    }
}
