using System.Collections.Generic;

namespace Jxls.Common
{
    public interface IRunVarAccess
    {
        object? GetRunVar(string name, IDictionary<string, object?> data);
    }

    public sealed class DelegateRunVarAccess : IRunVarAccess
    {
        private readonly System.Func<string, IDictionary<string, object?>, object?> _func;

        public DelegateRunVarAccess(System.Func<string, IDictionary<string, object?>, object?> func)
        {
            _func = func;
        }

        public object? GetRunVar(string name, IDictionary<string, object?> data) => _func(name, data);
    }
}
