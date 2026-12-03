namespace Jxls.Expression
{
    public interface IExpressionEvaluatorFactory
    {
        IExpressionEvaluator CreateExpressionEvaluator(string? expression);
    }
}
