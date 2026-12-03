namespace Jxls.Common
{
    public interface IPublicContext
    {
        object? GetVar(string name);
        object? GetRunVar(string name);
        void PutVar(string name, object? value);
        void RemoveVar(string name);
        bool ContainsVar(string name);
        object? Evaluate(string expression);
        bool IsConditionTrue(string condition);
    }
}
