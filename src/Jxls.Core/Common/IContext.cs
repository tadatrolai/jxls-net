using System.Collections.Generic;
using Jxls.Expression;

namespace Jxls.Common
{
    public interface IContext : IPublicContext
    {
        IDictionary<string, object?> ToMap();
        IExpressionEvaluator GetExpressionEvaluator(string? expression);
        EvaluationResult? EvaluateRawExpression(string rawExpression);
        bool IsUpdateCellDataArea { get; set; }
        bool IsIgnoreSourceCellStyle { get; set; }
        IDictionary<string, string>? CellStyleMap { get; set; }
    }
}
