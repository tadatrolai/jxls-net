using System.Collections.Generic;
using Jxls.Common;

namespace Jxls.Expression
{
    public interface IExpressionEvaluator
    {
        object? Evaluate(string expression, IDictionary<string, object?> data);
        object? Evaluate(IDictionary<string, object?> data);
        string? GetExpression();
        bool IsConditionTrue(IContext context);
        bool IsConditionTrue(string condition, IDictionary<string, object?> data);
    }
}
