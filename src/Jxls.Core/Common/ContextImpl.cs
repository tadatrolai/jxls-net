using System;
using System.Collections.Generic;
using Jxls.Expression;
using Jxls.Transform;

namespace Jxls.Common
{
    public class ContextImpl : IContext
    {
        private readonly ExpressionEvaluatorContext _expressionEvaluatorContext;
        private readonly IDictionary<string, object?> _varMap;
        private readonly IRunVarAccess _runVarAccess;

        public bool IsUpdateCellDataArea { get; set; } = true;
        public bool IsIgnoreSourceCellStyle { get; set; } = false;
        public IDictionary<string, string>? CellStyleMap { get; set; }

        public ContextImpl()
            : this(null, new Dictionary<string, object?>(StringComparer.OrdinalIgnoreCase), null)
        {
        }

        public ContextImpl(
            ExpressionEvaluatorContext? expressionEvaluatorContext,
            IDictionary<string, object?> varMap,
            IRunVarAccess? runVarAccess)
        {
            _expressionEvaluatorContext = expressionEvaluatorContext
                ?? new ExpressionEvaluatorContext(new DynamicExpressoEvaluatorFactory(), null, null);
            _varMap = varMap ?? throw new ArgumentNullException(nameof(varMap));
            _runVarAccess = runVarAccess ?? new DelegateRunVarAccess((name, _) => GetVar(name));
        }

        public object? Evaluate(string expression)
            => GetExpressionEvaluator(expression).Evaluate(_varMap);

        public IExpressionEvaluator GetExpressionEvaluator(string? expression)
            => _expressionEvaluatorContext.GetExpressionEvaluator(expression);

        public EvaluationResult? EvaluateRawExpression(string rawExpression)
            => _expressionEvaluatorContext.EvaluateRawExpression(rawExpression, _varMap);

        public bool IsConditionTrue(string condition)
            => GetExpressionEvaluator(condition).IsConditionTrue(this);

        public IDictionary<string, object?> ToMap() => _varMap;

        public object? GetVar(string name)
            => _varMap.TryGetValue(name, out var value) ? value : null;

        public object? GetRunVar(string name)
            => _runVarAccess.GetRunVar(name, _varMap);

        public void PutVar(string name, object? value)
            => _varMap[name] = value;

        public void RemoveVar(string name)
            => _varMap.Remove(name);

        public bool ContainsVar(string name)
            => _varMap.ContainsKey(name);

        public override string ToString() => $"Context({_varMap.Count} vars)";
    }
}
