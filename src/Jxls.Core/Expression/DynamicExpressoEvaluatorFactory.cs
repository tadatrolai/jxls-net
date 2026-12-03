namespace Jxls.Expression
{
    public class DynamicExpressoEvaluatorFactory : IExpressionEvaluatorFactory
    {
        public IExpressionEvaluator CreateExpressionEvaluator(string? expression)
            => new DynamicExpressoEvaluator(expression);
    }
}
