using System;
using Jxls.Common;

namespace Jxls.Command
{
    public sealed class RunVar : IDisposable
    {
        private readonly string _varName1;
        private readonly string? _varName2;
        private readonly object? _oldValue1;
        private readonly object? _oldValue2;
        private readonly IPublicContext _context;

        public RunVar(string varName, IPublicContext context)
            : this(varName, null, context)
        {
        }

        public RunVar(string varName1, string? varName2, IPublicContext context)
        {
            _varName1 = varName1 ?? throw new ArgumentNullException(nameof(varName1));
            _varName2 = varName2;
            _context = context ?? throw new ArgumentNullException(nameof(context));
            _oldValue1 = GetRunVar(_varName1, context);
            _oldValue2 = _varName2 == null ? null : GetRunVar(_varName2, context);
        }

        public void Put(object? value) => _context.PutVar(_varName1, value);

        public void Put(object? value1, object? value2)
        {
            _context.PutVar(_varName1, value1);
            if (_varName2 != null)
            {
                _context.PutVar(_varName2, value2);
            }
        }

        public void Dispose()
        {
            if (_oldValue1 == null)
            {
                _context.RemoveVar(_varName1);
            }
            else
            {
                _context.PutVar(_varName1, _oldValue1);
            }
            if (_varName2 != null)
            {
                if (_oldValue2 == null)
                {
                    _context.RemoveVar(_varName2);
                }
                else
                {
                    _context.PutVar(_varName2, _oldValue2);
                }
            }
        }

        public static object? GetRunVar(string? varName, IPublicContext? context)
        {
            if (varName != null && context != null && context.ContainsVar(varName))
            {
                return context.GetRunVar(varName);
            }
            return null;
        }
    }
}
